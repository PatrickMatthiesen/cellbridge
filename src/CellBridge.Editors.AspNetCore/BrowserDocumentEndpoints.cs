using System.Buffers;
using System.Globalization;
using System.Net;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Serialization;
using CellBridge.AspNetCore;
using CellBridge.Client;
using CellBridge.Client.Word;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.Antiforgery;
using Microsoft.AspNetCore.WebUtilities;
using Microsoft.Extensions.Options;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserDocumentEndpoints
{
    private const int MaxPackageBytes = 16 * 1024 * 1024;
    private const int MaxChanges = 1_000;
    private const string EditorAntiforgeryHeader = "X-CellBridge-CSRF";
    private static readonly JsonSerializerOptions SaveJson = new(JsonSerializerOptions.Web)
    {
        AllowDuplicateProperties = false,
    };

    internal static void MapBrowserDocuments(this IEndpointRouteBuilder app, bool word, bool workbook, bool slides)
    {
        var routes = app.MapGroup("").RequireAuthorization();
        var mount = Guid.NewGuid();
        if (workbook)
        {
            const string workbookPath = "/api/workbooks/{id:guid}";
            var previewFormat = new DocumentFormat("workbook", ".xlsx", "Excel", 256 * 1024, "256 KiB",
                "Send a workbook version and 1 to 1000 valid cell changes.");
            var format = previewFormat with
            {
                InvalidEditMessage = "Send a workbook version and 1 to 1000 valid cell changes or one workbook edit."
            };
            MapWorkbookOperations(routes, workbookPath + "/operations", format);
            routes.MapPost(workbookPath + "/preview", (Guid id, HttpContext context, CellBridgeDocumentService documents,
                IAntiforgery antiforgery) => RunAsync(context, id, previewFormat,
                    actor => WithCurrentDocumentAsync<WorkbookSaveRequest>(context, id, actor, documents, antiforgery,
                        previewFormat, edit => edit.Edit is null && ValidWorkbookChanges(edit), PreviewWorkbook)));
            MapPresence(routes, workbookPath, format, mount);
            MapDocument<WorkbookSaveRequest, BrowserSheet[]>(routes, workbookPath, format, mount,
                BrowserWorkbook.Read, ValidWorkbookSave, (stream, edit, _) => edit.Edit is { } authoring
                    ? BrowserWorkbook.Author(stream, authoring)
                    : BrowserWorkbook.Apply(stream, edit.Changes!),
                (view, sheets, _) => Results.Json(new
                {
                    name = view.Name,
                    version = view.Version,
                    mergeScope = view.MergeScope,
                    presenceScope = view.PresenceScope,
                    canWrite = view.CanWrite,
                    canEdit = view.CanWrite,
                    sheets = sheets.Select(BrowserWorkbookSheetResponse.Create),
                    csrfToken = view.CsrfToken,
                }, JsonSerializerOptions.Web));
        }

        if (word)
        {
            const string wordPath = "/api/word/{id:guid}";
            var format = new DocumentFormat("document", ".docx", "Word", 2 * 1024 * 1024, "2 MiB",
                "Send a document version with paragraphs, one review action or one table or picture edit.");
            MapPresence(routes, wordPath, format, mount);
            MapDocument<WordSaveRequest, BrowserWordView>(routes, wordPath, format, mount,
                BrowserWord.ReadView, ValidWordSave, ApplyWord,
                WordResponse);
            MapDocument<WordRevisionRequest, BrowserWordView>(routes, wordPath + "/revisions",
                format with { InvalidEditMessage = "Send a document version, source, revision ID and decision to accept or reject." },
                null, BrowserWord.ReadView, ValidWordRevision, ApplyWordRevision, (view, document, _) => WordRevisions(view, document));
        }

        if (slides)
        {
            const string slidesPath = "/api/slides/{id:guid}";
            var format = new DocumentFormat("presentation", ".pptx", "PowerPoint", 2 * 1024 * 1024, "2 MiB",
                "Send a presentation version and 1 to 1000 valid paragraph changes or one presentation edit.");
            MapSlideOperations(routes, slidesPath + "/operations", format);
            MapPresence(routes, slidesPath, format, mount);
            MapDocument<SlidesSaveRequest, BrowserDeck>(routes, slidesPath, format, mount,
                BrowserSlides.Read, ValidSlidesSave, (stream, edit, _) => edit.Edit is { } authoring
                    ? BrowserSlides.Author(stream, authoring)
                    : BrowserSlides.Apply(stream, edit.Changes!),
                SlidesResponse);
        }
    }

    private static void MapDocument<TRequest, TContent>(RouteGroupBuilder routes, string pattern, DocumentFormat format, Guid? mount,
        Func<Stream, BrowserMergeScope?, TContent> read, Func<TRequest, bool> validate,
        Func<Stream, TRequest, CellBridgeActor, MemoryStream> apply, Func<DocumentView, TContent, string?, IResult> respond)
        where TRequest : class, ISaveRequest
    {
        routes.MapGet(pattern, (Guid id, HttpContext context, CellBridgeDocumentService documents,
            IAntiforgery antiforgery) => RunAsync(context, id, format,
                actor => ReadAsync(context, id, actor, documents, antiforgery, format, read, respond, mount)));
        routes.MapPost(pattern, (Guid id, HttpContext context, CellBridgeDocumentService documents,
            IAntiforgery antiforgery) => RunAsync(context, id, format,
                actor => WithCurrentDocumentAsync(context, id, actor, documents, antiforgery, format, validate,
                    (opened, edit) => SaveAsync(context, actor, antiforgery, opened, edit))));

        async Task<IResult> SaveAsync(HttpContext context, CellBridgeActor actor, IAntiforgery antiforgery,
            DocumentDownload opened, TRequest edit)
        {
            using var updated = apply(opened.Content, edit, actor);
            if (CheckPackageSize(updated.Length, format) is { } error) return error;
            updated.Position = 0;
            using var scope = mount.HasValue ? new BrowserMergeScope(opened.Package, format.Extension) : null;
            var content = read(updated, scope);
            var mergeScope = scope?.Finish();
            var saved = await CommitPackageAsync(context, actor, opened.Package, updated);
            return respond(View(context, antiforgery, opened.Current.Path, saved, actor, true, mergeScope, mount),
                content, ReadImageDigestHeader(context.Request));
        }
    }

    private static Task<IResult> ReadAsync<TContent>(HttpContext context, Guid id, CellBridgeActor actor,
        CellBridgeDocumentService documents, IAntiforgery antiforgery, DocumentFormat format,
        Func<Stream, BrowserMergeScope?, TContent> read, Func<DocumentView, TContent, string?, IResult> respond, Guid? mount)
        => WithOpenDocumentAsync(context, id, actor, documents, format, expectedVersion: null, operations: false,
            (opened, access) =>
            {
                using var scope = mount.HasValue ? new BrowserMergeScope(opened.Package, format.Extension) : null;
                var content = read(opened.Content, scope);
                return Task.FromResult(respond(View(context, antiforgery, opened.Current.Path, opened.Package, actor,
                    access.HasFlag(DocumentAccess.Write), scope?.Finish(), mount), content, null));
            });

    private static async Task<IResult> WithCurrentDocumentAsync<TRequest>(HttpContext context, Guid id, CellBridgeActor actor,
        CellBridgeDocumentService documents, IAntiforgery antiforgery, DocumentFormat format,
        Func<TRequest, bool> validate, Func<DocumentDownload, TRequest, Task<IResult>> action) where TRequest : class, ISaveRequest
    {
        var (edit, requestError) = await ReadJsonCommandAsync<TRequest>(context, antiforgery, format, SaveJson,
            $"Send {format.Kind} changes as JSON.");
        if (requestError is not null) return requestError;
        if (edit?.Version is not { Length: > 0 and <= 48 } version || !validate(edit))
            return Error(StatusCodes.Status400BadRequest, format.InvalidEditMessage);

        return await WithOpenDocumentAsync(context, id, actor, documents, format, version, operations: false,
            (opened, _) => action(opened, edit));
    }

    private static async Task<IResult> WithOpenDocumentAsync(HttpContext context, Guid id, CellBridgeActor actor,
        CellBridgeDocumentService documents, DocumentFormat format, string? expectedVersion, bool operations,
        Func<DocumentDownload, DocumentAccess, Task<IResult>> action)
    {
        var cancellationToken = context.RequestAborted;
        var required = expectedVersion is null ? DocumentAccess.Read : DocumentAccess.Read | DocumentAccess.Write;
        var head = await documents.GetDocumentMetadataAsync(id, actor, cancellationToken);
        if (expectedVersion is not null)
            await RequireAccessAsync(documents, actor, head, required, cancellationToken);

        var error = operations
            ? CheckOperationDocument(head, head.Package)
            : CheckDocument(head, format) ?? CheckVersion(head.Package);
        if (error is not null) return error;

        await using var opened = await documents.OpenDocumentAsync(new DocumentIdentity.Resource(id), null, actor,
            cancellationToken);
        // Editor routes check the opened version and package before the access recheck.
        if (!operations && (CheckVersion(opened.Package) ?? CheckDocument(opened.Current, format)) is { } changed)
            return changed;

        var access = await RequireAccessAsync(documents, actor, opened.Current, required, cancellationToken);
        if (operations && CheckOperationDocument(opened.Current, opened.Package) is { } operationError)
            return operationError;
        return await action(opened, access);

        IResult? CheckVersion(DocumentPackage package) =>
            expectedVersion is not null && Version(package) != expectedVersion ? Stale(format) : null;

        IResult? CheckOperationDocument(DocumentHead current, DocumentPackage package) =>
            CheckFormat(current, format) ?? CheckVersion(package) ?? CheckPackageSize(package.Length, format);
    }

    private static async ValueTask<DocumentAccess> RequireAccessAsync(CellBridgeDocumentService documents,
        CellBridgeActor actor, DocumentHead head, DocumentAccess required, CancellationToken cancellationToken)
    {
        var access = await documents.GetAccessAsync(actor, head, cancellationToken);
        if (!access.HasFlag(required)) throw new UnauthorizedAccessException();
        return access;
    }

    private static Task<DocumentPackage> CommitPackageAsync(HttpContext context, CellBridgeActor actor,
        DocumentPackage expected, MemoryStream updated) =>
        BrowserCoauthor.CommitAsync(context, actor, expected, BrowserPackageInput.GetCommitBytes(updated),
            context.RequestAborted);

    private static Task<IResult> PreviewWorkbook(DocumentDownload opened, WorkbookSaveRequest request)
    {
        var sheets = BrowserWorkbook.Preview(opened.Content, request.Changes!);
        return Task.FromResult(Results.Json(new
        {
            request.Version,
            sheets = sheets.Select(sheet => new
            {
                sheet.Name,
                cells = sheet.Cells.Where(cell => cell.Calculated)
                    .Select(cell => new { cell.Address, cell.Value, cell.ResultType }),
                sheet.Charts
            })
        }, JsonSerializerOptions.Web));
    }

    private static async Task<(TCommand? Command, IResult? Error)> ReadJsonCommandAsync<TCommand>(HttpContext context,
        IAntiforgery antiforgery, DocumentFormat format, JsonSerializerOptions options, string contentTypeError)
        where TCommand : class
    {
        var request = context.Request;
        if (!request.HasJsonContentType())
            return (null, Error(StatusCodes.Status415UnsupportedMediaType, contentTypeError));
        if (request.ContentLength > format.MaxRequestBytes) return (null, RequestTooLarge(format));
        await ValidateAntiforgeryAsync(context, antiforgery);

        var cancellationToken = context.RequestAborted;
        var capacity = (int)(request.ContentLength ?? format.MaxRequestBytes) + 1;
        var buffer = ArrayPool<byte>.Shared.Rent(request.ContentLength.HasValue ? capacity : Math.Min(capacity, 8192));
        try
        {
            var length = 0;
            while (true)
            {
                var available = Math.Min(buffer.Length, capacity) - length;
                var read = await request.Body.ReadAtLeastAsync(buffer.AsMemory(length, available),
                    available, throwOnEndOfStream: false, cancellationToken: cancellationToken);
                length += read;
                if (read < available || length == capacity) break;

                var expanded = ArrayPool<byte>.Shared.Rent(Math.Min(capacity, buffer.Length * 2));
                buffer.AsSpan(0, length).CopyTo(expanded);
                ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
                buffer = expanded;
            }
            if (length > format.MaxRequestBytes) return (null, RequestTooLarge(format));
            if (request.ContentLength is long expected && length != expected)
                return (null, Error(StatusCodes.Status400BadRequest, "The request length does not match the document data."));
            return (JsonSerializer.Deserialize<TCommand>(buffer.AsSpan(0, length), options), null);
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
        }
    }

    private static bool ValidWorkbookSave(WorkbookSaveRequest edit) =>
        edit.Edit is { } authoring
            ? edit.Changes is null && ValidEditKind(authoring.Kind) &&
                authoring.Sheet is { Length: > 0 and <= 31 } && authoring.Range is { Length: <= 32 }
            : ValidWorkbookChanges(edit);

    private static bool ValidWorkbookChanges(WorkbookSaveRequest edit) =>
        edit.Changes is { Length: > 0 and <= MaxChanges } changes &&
        !Array.Exists(changes, change => change is null || change.Sheet is not { Length: > 0 and <= 31 } ||
            change.Address is not { Length: > 0 and <= 16 } || change.Value is not { Length: <= 32_767 });

    private static async Task ValidateAntiforgeryAsync(HttpContext context, IAntiforgery antiforgery)
    {
        var headers = context.Request.Headers;
        var headerName = context.RequestServices.GetRequiredService<IOptions<AntiforgeryOptions>>().Value.HeaderName;
        if (headerName is null || headers.ContainsKey(headerName) ||
            !headers.TryGetValue(EditorAntiforgeryHeader, out var token))
        {
            await antiforgery.ValidateRequestAsync(context);
            return;
        }

        // The bundled editors use a fixed header. Validate it through the host's antiforgery service.
        headers[headerName] = token;
        try
        {
            await antiforgery.ValidateRequestAsync(context);
        }
        finally
        {
            headers.Remove(headerName);
        }
    }

    private static bool HasEditableObject(WordBlockLayout block) =>
        block.Picture?.CanEdit == true || block.Table?.SelfAndDescendants().Any(table =>
            table.CanEditStructure || table.Cells().Any(cell =>
                cell.Paragraphs.Any(p => p.CanEditText || p.Picture?.CanEdit == true))) == true;

    private static MemoryStream ApplyWord(Stream stream, WordSaveRequest edit, CellBridgeActor actor) => edit switch
    {
        { TableEdit: { } table } => WordEditingPackage.EditTable(stream, table),
        { PictureInsert: { } picture } => WordEditingPackage.InsertPicture(stream, picture),
        { ObjectEdit: { } change } => WordEditingPackage.EditObject(stream, change),
        { Review: { } review } => BrowserWord.Review(stream, review, actor.Identity.DisplayName),
        _ => BrowserWord.Apply(stream, edit.Paragraphs!)
    };

    private static bool ValidWordRevision(WordRevisionRequest edit) =>
        edit.Source >= 0 && edit.Id is { Length: > 0 } && edit.Decision is "accept" or "reject";

    private static MemoryStream ApplyWordRevision(Stream stream, WordRevisionRequest edit, CellBridgeActor actor) =>
        BrowserWord.Review(stream, new(edit.Decision!, edit.Source, edit.Id), actor.Identity.DisplayName);

    private static IResult WordRevisions(DocumentView view, BrowserWordView document)
    {
        var canReview = view.CanWrite && !document.ReadOnly;
        return Results.Json(new
        {
            version = view.Version,
            canReview,
            csrfToken = view.CsrfToken,
            revisions = canReview ? document.Revisions :
                Array.ConvertAll(document.Revisions, revision => revision with { CanReview = false }),
        }, JsonSerializerOptions.Web);
    }

    private static bool ValidWordSave(WordSaveRequest edit) => edit switch
    {
        { Paragraphs: { } paragraphs, Review: null, ObjectEdit: null, TableEdit: null, PictureInsert: null } =>
            !Array.Exists(paragraphs, paragraph => paragraph is null || paragraph.Style is null ||
                paragraph.Align is null || paragraph.Runs is null || Array.Exists(paragraph.Runs, run => run?.Text is null)),
        { Paragraphs: null, Review: { } review, ObjectEdit: null, TableEdit: null, PictureInsert: null } =>
            review.Source >= 0 && review.Start is not < 0 && review.Length is not < 0 &&
            review.Kind is "accept" or "reject" or "editInsertion" or "suggest" or "comment" or "reply" or
                "resolve" or "reopen" or "deleteComment",
        { Paragraphs: null, Review: null, ObjectEdit: { } change, TableEdit: null, PictureInsert: null } =>
            change.Source >= 0 && change.TableParagraph is not < 0,
        { Paragraphs: null, Review: null, ObjectEdit: null, TableEdit: { } table, PictureInsert: null } =>
            ValidEditKind(table.Kind) && (table.Kind == "insert" ? table.Source >= -1 : table.Source >= 0),
        { Paragraphs: null, Review: null, ObjectEdit: null, TableEdit: null, PictureInsert: { } picture } =>
            picture.Source >= -1 && picture.Data is { Length: > 0 } && picture.Alt is not null,
        _ => false,
    };

    private static bool ValidSlidesSave(SlidesSaveRequest edit) =>
        edit.Edit is { } authoring
            ? edit.Changes is null && ValidEditKind(authoring.Kind) && authoring.Slide >= 0
            : edit.Changes is { Length: > 0 and <= MaxChanges } changes &&
                !Array.Exists(changes, change => change is null || change.Slide < 0 ||
                    change.Shape < -2 || change.Paragraph < 0 || change.Text is null);

    private static bool ValidEditKind(string? kind) =>
        kind is { Length: > 0 and <= 32 } && !string.IsNullOrWhiteSpace(kind);

    private static async Task<IResult> RunAsync(HttpContext context, Guid id, DocumentFormat format,
        Func<CellBridgeActor, Task<IResult>> action)
    {
        try
        {
            var actor = CellBridgeActor.FromPrincipal(context.User);
            return actor is null
                ? Error(StatusCodes.Status401Unauthorized, $"Sign in to open this {format.Kind}.")
                : await action(actor);
        }
        catch (AntiforgeryValidationException)
        {
            return Error(StatusCodes.Status400BadRequest, $"The {format.Kind} request token is missing or invalid.");
        }
        catch (JsonException)
        {
            return Error(StatusCodes.Status400BadRequest, $"The {format.Kind} changes contain invalid JSON.");
        }
        catch (BadHttpRequestException exception) when (exception.StatusCode == StatusCodes.Status413PayloadTooLarge)
        {
            return RequestTooLarge(format);
        }
        catch (BadHttpRequestException)
        {
            return Error(StatusCodes.Status400BadRequest, $"The {format.Kind} request body is invalid.");
        }
        catch (InvalidDataException error) when (error.InnerException is BrowserWorkbook.FormulaEditException)
        {
            return Error(StatusCodes.Status422UnprocessableEntity, error.Message);
        }
        catch (InvalidDataException)
        {
            return Error(StatusCodes.Status422UnprocessableEntity,
                $"The browser cannot process this {format.Kind} or edit. Open it in {format.DesktopApp} to continue.");
        }
        catch (Exception exception) when (exception is UnauthorizedAccessException or
            HttpRequestException { StatusCode: HttpStatusCode.Forbidden })
        {
            return Error(StatusCodes.Status403Forbidden, $"You do not have permission for this {format.Kind} operation.");
        }
        catch (KeyNotFoundException)
        {
            return Error(StatusCodes.Status404NotFound, $"The {format.Kind} could not be found.");
        }
        catch (HttpRequestException exception) when (exception.StatusCode == HttpStatusCode.Conflict)
        {
            return Stale(format);
        }
        catch (HttpRequestException exception) when (exception.StatusCode == HttpStatusCode.Locked)
        {
            return Locked(format);
        }
        catch (HttpRequestException exception) when (exception.StatusCode == HttpStatusCode.ServiceUnavailable)
        {
            return Error(StatusCodes.Status503ServiceUnavailable,
                $"The save outcome is unknown. Reopen the {format.Kind} and check its contents before saving again.");
        }
        catch (StorageQuotaExceededException)
        {
            return Error(StatusCodes.Status507InsufficientStorage, "The save exceeds the document storage limit.");
        }
        catch (StorageUnavailableException)
        {
            var title = CultureInfo.InvariantCulture.TextInfo.ToTitleCase(format.Kind);
            return Error(StatusCodes.Status503ServiceUnavailable, $"{title} storage is temporarily unavailable.");
        }
        catch (Exception exception) when (exception is not OperationCanceledException || !context.RequestAborted.IsCancellationRequested)
        {
            Logger(context).LogError(exception, "Browser operation failed for {ResourceId}.", id);
            return Error(StatusCodes.Status500InternalServerError, $"The {format.Kind} operation failed.");
        }
        finally
        {
            // Issuing a token can change the cache headers.
            context.Response.Headers.CacheControl = "no-store";
        }
    }

    private static DocumentView View(HttpContext context, IAntiforgery antiforgery, string path,
        DocumentPackage package, CellBridgeActor actor, bool canWrite, string? mergeScope, Guid? mount)
    {
        var presenceScope = mount is { } mapping
            ? context.RequestServices.GetRequiredService<BrowserPresenceRegistry>().Scope(
                new(BrowserPresenceRegistry.Mount(context.Request, mapping, trailingSegments: 3), package.ResourceId,
                    package.LifecycleGeneration), actor.Identity.Subject)
            : null;
        return new(Path.GetFileName(path), Version(package), canWrite, antiforgery.GetAndStoreTokens(context).RequestToken!,
            mergeScope, presenceScope);
    }

    private static string Version(DocumentPackage package) =>
        WebEncoders.Base64UrlEncode(SHA256.HashData(JsonSerializer.SerializeToUtf8Bytes(package)));

    private static IResult? CheckDocument(DocumentHead head, DocumentFormat format) =>
        CheckFormat(head, format) ?? CheckPackageSize(head.Package.Length, format);

    private static IResult? CheckPackageSize(long length, DocumentFormat format) =>
        length > MaxPackageBytes ? PackageTooLarge(format) : null;

    private static IResult? CheckFormat(DocumentHead head, DocumentFormat format) =>
        string.Equals(Path.GetExtension(head.Path), format.Extension, StringComparison.OrdinalIgnoreCase) ? null :
            Error(StatusCodes.Status415UnsupportedMediaType, $"The browser editor supports {format.Extension} {format.Kind}s.");

    private static ILogger Logger(HttpContext context) =>
        context.RequestServices.GetRequiredService<ILoggerFactory>().CreateLogger(typeof(BrowserDocumentEndpoints));

    private static IResult Stale(DocumentFormat format) =>
        Error(StatusCodes.Status409Conflict, $"The {format.Kind} changed. Reload it before saving.");

    private static IResult Locked(DocumentFormat format) =>
        Error(StatusCodes.Status423Locked,
            $"Another session has the {format.Kind} locked. Close any active {format.DesktopApp} session and try saving again.");

    private static IResult RequestTooLarge(DocumentFormat format) =>
        Error(StatusCodes.Status413PayloadTooLarge, $"The {format.Kind} change request exceeds {format.RequestLimit}.");

    private static IResult PackageTooLarge(DocumentFormat format) =>
        Error(StatusCodes.Status413PayloadTooLarge, $"The {format.Kind} exceeds the 16 MiB browser limit.");

    private static IResult Error(int statusCode, string error) =>
        Results.Json(new { error }, JsonSerializerOptions.Web, statusCode: statusCode);

    private sealed record DocumentFormat(string Kind, string Extension, string DesktopApp, int MaxRequestBytes,
        string RequestLimit, string InvalidEditMessage);
    private sealed record DocumentView(string Name, string Version, bool CanWrite, string CsrfToken, string? MergeScope,
        string? PresenceScope);

    private interface ISaveRequest
    {
        string? Version { get; }
    }

    private sealed record WorkbookSaveRequest(string? Version, BrowserChange[]? Changes, BrowserWorkbookEdit? Edit) : ISaveRequest;
    private sealed record WordSaveRequest(string? Version, BrowserParagraph[]? Paragraphs, BrowserReviewAction? Review,
        WordObjectEdit? ObjectEdit, WordTableEdit? TableEdit, WordPictureInsert? PictureInsert) : ISaveRequest;
    private sealed record WordRevisionRequest(string? Version, [property: JsonRequired] int Source, string? Id,
        string? Decision) : ISaveRequest;
    private sealed record SlidesSaveRequest(string? Version, BrowserSlideChange[]? Changes, BrowserSlideEdit? Edit) : ISaveRequest;
}
