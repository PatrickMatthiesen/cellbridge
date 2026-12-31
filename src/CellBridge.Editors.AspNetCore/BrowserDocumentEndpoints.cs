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
using Microsoft.AspNetCore.Http.HttpResults;
using Microsoft.AspNetCore.WebUtilities;
using Microsoft.Extensions.DependencyInjection;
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
        var imageCache = word || slides ? app.ServiceProvider.GetRequiredService<BrowserImageCache>() : null;
        if (workbook)
        {
            var calculations = app.ServiceProvider.GetRequiredService<BrowserFormula.CalculationCache>();
            const string workbookPath = "/api/workbooks/{id:guid}";
            var previewFormat = new DocumentFormat("workbook", ".xlsx", "Excel", 256 * 1024, "256 KiB",
                "Send a workbook version and 1 to 1000 valid cell changes.");
            var format = previewFormat with
            {
                InvalidEditMessage = "Send a workbook version and either 1 to 1000 valid cell changes, one workbook edit, or one restore proof."
            };
            MapWorkbookOperations(routes, workbookPath + "/operations", format);
            MapDownload(routes, workbookPath, format);
            MapVersions<BrowserSheet[]>(routes, workbookPath, format,
                (input, scope) => BrowserWorkbook.Read(input, scope, calculations), WorkbookResponse);
            routes.MapPost(workbookPath + "/preview", (Guid id, HttpContext context, CellBridgeDocumentService documents,
                IAntiforgery antiforgery) => RunAsync(context, id, previewFormat,
                    actor => WithCurrentDocumentAsync<WorkbookSaveRequest>(context, id, actor, documents, antiforgery,
                        previewFormat, ValidWorkbookPreview, (opened, request) =>
                            PreviewWorkbook(opened, request, calculations, context.RequestAborted))));
            MapPresence(routes, workbookPath, format, mount);
            MapWorkbook(routes, workbookPath, format, mount, calculations);
        }

        if (word)
        {
            const string wordPath = "/api/word/{id:guid}";
            var format = new DocumentFormat("document", ".docx", "Word", 2 * 1024 * 1024, "2 MiB",
                "Send a document version with paragraphs, one review action, one object edit, one page setup, or one restore proof.");
            MapPresence(routes, wordPath, format, mount);
            MapDownload(routes, wordPath, format);
            MapImages(routes, wordPath, format, imageCache!, input => WordImages(BrowserWord.ReadView(input).Layout));
            MapVersions<BrowserWordView>(routes, wordPath, format, BrowserWord.ReadView, Respond);
            MapDocument<WordSaveRequest, BrowserWordView>(routes, wordPath, format, mount,
                BrowserWord.ReadView, ValidWordSave, (stream, edit, actor, _) => ApplyWord(stream, edit, actor),
                Respond);
            MapDocument<WordRevisionRequest, BrowserWordView>(routes, wordPath + "/revisions",
                format with { InvalidEditMessage = "Send a document version, source, revision ID and decision to accept or reject." },
                null, BrowserWord.ReadView, ValidWordRevision, (stream, edit, actor, _) => ApplyWordRevision(stream, edit, actor),
                (view, document, _, _) => WordRevisions(view, document));

            IResult Respond(DocumentView view, BrowserWordView content, string? digest, HistoryResponse history) =>
                WordResponse(view, content, digest, history, imageCache!);
        }

        if (slides)
        {
            const string slidesPath = "/api/slides/{id:guid}";
            var format = new DocumentFormat("presentation", ".pptx", "PowerPoint", 2 * 1024 * 1024, "2 MiB",
                "Send a presentation version and either 1 to 1000 valid paragraph changes, one presentation edit, or one restore proof.");
            MapSlideOperations(routes, slidesPath + "/operations", format);
            MapDownload(routes, slidesPath, format);
            MapImages(routes, slidesPath, format, imageCache!, input => SlideImages(BrowserSlides.Read(input)));
            MapVersions<BrowserDeck>(routes, slidesPath, format, BrowserSlides.Read, Respond);
            MapPresence(routes, slidesPath, format, mount);
            MapDocument<SlidesSaveRequest, BrowserDeck>(routes, slidesPath, format, mount,
                BrowserSlides.Read, ValidSlidesSave, (stream, edit, _, _) => (edit.Edit is { } authoring
                    ? BrowserSlides.AuthorForSave(stream, authoring)
                    : BrowserSlides.ApplyForSave(stream, edit.Changes!), null),
                Respond);

            IResult Respond(DocumentView view, BrowserDeck content, string? digest, HistoryResponse history) =>
                SlidesResponse(view, content, digest, history, imageCache!);
        }
    }

    private static void MapDownload(RouteGroupBuilder routes, string pattern, DocumentFormat format)
    {
        routes.MapGet(pattern + "/download", (Guid id, HttpContext context, CellBridgeDocumentService documents) =>
            RunAsync(context, id, format, actor => DownloadPackageAsync(context, id, null, actor, documents, format)));
    }

    private static async Task<IResult> DownloadPackageAsync(HttpContext context, Guid id, string? revision,
        CellBridgeActor actor, CellBridgeDocumentService documents, DocumentFormat format)
    {
        ulong? number = null;
        if (revision is not null)
        {
            if (!TryRevision(revision, out var selected)) throw new KeyNotFoundException();
            number = selected;
            var head = await ResolveVersionHeadAsync(documents, id, actor, context.RequestAborted);
            actor = ScopeVersionActor(actor, head, DocumentAccess.Read);
        }

        var copies = number is null && format.Extension == ".docx" && HttpMethods.IsGet(context.Request.Method)
            ? context.RequestServices.GetService<OcsWordDownload>() : null;
        try
        {
            return await WithOpenDocumentAsync(context, id, actor, documents, format,
                context.Request.Query["version"].ToString(), DocumentAccess.Read, operations: false, (opened, _) =>
                {
                    context.RequestAborted.ThrowIfCancellationRequested();
                    if (copies is not null && CheckPackageSize(opened.Content.Length, format) is { } error)
                        return Task.FromResult(error);
                    context.Response.Headers.XContentTypeOptions = "nosniff";
                    context.Response.Headers.ContentSecurityPolicy = "sandbox; default-src 'none'";
                    return Task.FromResult(Results.File(opened.Content, OfficeDocumentFormat.ForPath(opened.Current.Path)!.MediaType,
                        Path.GetFileName(opened.Current.Path)));
                }, number, copies is null ? null : OpenCopyAsync);
        }
        catch (OcsWordDownloadConflictException)
        {
            return Stale(format);
        }

        async ValueTask<(Stream? Copy, bool OpenBase)> OpenCopyAsync(DocumentHead head, CancellationToken ct)
        {
            var copy = await copies!.RefreshAsync(head, actor, ct);
            return (copy?.Content, copy is null);
        }
    }

    private static async Task<IResult> UsePackageAsync(HttpContext context, DocumentDownload opened,
        Func<DocumentDownload, Task<IResult>> action)
    {
        var streaming = false;
        try
        {
            var result = await action(opened);
            if (result is FileStreamHttpResult file && ReferenceEquals(file.FileStream, opened.Content))
            {
                // A file result writes after the handler returns. Also cover a response
                // that ends before the framework starts executing the result.
                context.Response.RegisterForDisposeAsync(opened);
                streaming = true;
            }
            return result;
        }
        finally
        {
            if (!streaming) await opened.DisposeAsync();
        }
    }

    private static void MapDocument<TRequest, TContent>(RouteGroupBuilder routes, string pattern, DocumentFormat format, Guid? mount,
        Func<Stream, BrowserMergeScope?, TContent> read, Func<TRequest, bool> validate,
        Func<Stream, TRequest, CellBridgeActor, BrowserMergeScope?,
            (MemoryStream Package, Func<BrowserMergeScope?, TContent>? Read)> apply,
        Func<DocumentView, TContent, string?, HistoryResponse, IResult> respond)
        where TRequest : class, ISaveRequest
    {
        if (mount.HasValue) MapDraftKeys(routes, pattern, format);
        routes.MapGet(pattern, (Guid id, HttpContext context, CellBridgeDocumentService documents,
            IAntiforgery antiforgery) => RunAsync(context, id, format,
                actor => ReadAsync(context, id, actor, documents, antiforgery, format, read,
                    (view, content, digest) => respond(view, content, digest, default), mount)));
        routes.MapPost(pattern, (Guid id, HttpContext context, CellBridgeDocumentService documents,
            IAntiforgery antiforgery) => RunAsync(context, id, format,
                actor => WithCurrentDocumentAsync(context, id, actor, documents, antiforgery, format, validate,
                    (opened, edit) => SaveAsync(context, documents, actor, antiforgery, opened.Current, opened.Content, edit),
                    (head, edit) => SaveAsync(context, documents, actor, antiforgery, head, null, edit))));

        async Task<IResult> SaveAsync(HttpContext context, CellBridgeDocumentService documents, CellBridgeActor actor,
            IAntiforgery antiforgery, DocumentHead current, Stream? original, TRequest edit)
        {
            var (restored, history, historyError) = edit is IHistorySaveRequest historyRequest
                ? await PrepareHistoryAsync(context, documents, actor, format, current, historyRequest, mount)
                : default;
            if (historyError is not null) return historyError;
            var ct = context.RequestAborted;
            using var scope = mount.HasValue ? new BrowserMergeScope(current.Package, format.Extension) : null;
            if (restored is null)
                await OfficePackagePrefetch.WarmAsync(original!, ct);
            var (candidate, project) = restored is null ? apply(original!, edit, actor, scope) : (restored, null);
            using var updated = candidate;
            if (CheckPackageSize(updated.Length, format) is { } error) return error;
            updated.Position = 0;
            await OfficePackagePrefetch.WarmAsync(updated, ct);
            // A prepared reader must validate the same serialized candidate that we pass to commit.
            var content = project is not null ? project(scope) : read(updated, scope);
            var mergeScope = scope?.Finish();
            if (restored is not null && format.Extension != ".xlsx")
            {
                var latest = await documents.GetDocumentMetadataAsync(current.ResourceId, actor, context.RequestAborted);
                if (latest.Package != current.Package || latest.Security.AuthorizationPolicy != current.Security.AuthorizationPolicy)
                    return Stale(format);
            }
            var saved = await CommitPackageAsync(context, actor, current.Package, updated);
            var view = View(context, antiforgery, current.Path, saved, actor, true, mergeScope, mount);
            return respond(view, content, ReadImageDigestHeader(context.Request),
                history?.Complete(saved, view.Version, current.Package.RevisionNumber, edit.Version!) ?? default);
        }
    }

    private static Task<IResult> ReadAsync<TContent>(HttpContext context, Guid id, CellBridgeActor actor,
        CellBridgeDocumentService documents, IAntiforgery antiforgery, DocumentFormat format,
        Func<Stream, BrowserMergeScope?, TContent> read, Func<DocumentView, TContent, string?, IResult> respond, Guid? mount)
        => WithOpenDocumentAsync(context, id, actor, documents, format, null, DocumentAccess.Read, operations: false,
            async (opened, access) =>
            {
                using var scope = mount.HasValue ? new BrowserMergeScope(opened.Package, format.Extension) : null;
                await OfficePackagePrefetch.WarmAsync(opened.Content, context.RequestAborted);
                var content = read(opened.Content, scope);
                return respond(View(context, antiforgery, opened.Current.Path, opened.Package, actor,
                    access.HasFlag(DocumentAccess.Write), scope?.Finish(), mount), content, ReadImageDigestHeader(context.Request));
            });

    private static async Task<IResult> WithCurrentDocumentAsync<TRequest>(HttpContext context, Guid id, CellBridgeActor actor,
        CellBridgeDocumentService documents, IAntiforgery antiforgery, DocumentFormat format,
        Func<TRequest, bool> validate, Func<DocumentDownload, TRequest, Task<IResult>> action,
        Func<DocumentHead, TRequest, Task<IResult>>? restore = null) where TRequest : class, ISaveRequest
    {
        var (edit, requestError) = await ReadJsonCommandAsync<TRequest>(context, antiforgery, format, SaveJson,
            $"Send {format.Kind} changes as JSON.");
        if (requestError is not null) return requestError;
        if (edit?.Version is not { Length: > 0 and <= 48 } version || !validate(edit))
            return Error(StatusCodes.Status400BadRequest, format.InvalidEditMessage);

        if (restore is not null && edit is IHistorySaveRequest { Restore.ValueKind: not JsonValueKind.Undefined })
        {
            var ct = context.RequestAborted;
            var head = await documents.GetDocumentMetadataAsync(id, actor, ct);
            await RequireAccessAsync(documents, actor, head, RestoreAccess, ct);
            if (CheckDocument(head, format) is { } error) return error;
            if (Version(head.Package) != version) return Stale(format);

            // The restore opens the target package. Under the save gate, the coauthor commit
            // checks the current package's storage index, length and digest before upload.
            ValidateRestoreHead(head, documents.Provider.Limits);
            return await restore(head, edit);
        }

        return await WithOpenDocumentAsync(context, id, actor, documents, format, version, DocumentAccess.Read | DocumentAccess.Write, operations: false,
            (opened, _) => action(opened, edit));
    }

    private static async Task<IResult> WithOpenDocumentAsync(HttpContext context, Guid id, CellBridgeActor actor,
        CellBridgeDocumentService documents, DocumentFormat format, string? expectedVersion, DocumentAccess required,
        bool operations, Func<DocumentDownload, DocumentAccess, Task<IResult>> action, ulong? revision = null,
        Func<DocumentHead, CancellationToken, ValueTask<(Stream? Copy, bool OpenBase)>>? openCurrentCopy = null)
    {
        var cancellationToken = context.RequestAborted;
        if (!documents.UsesStoredGrants && required.HasFlag(DocumentAccess.Write))
        {
            var head = await documents.GetDocumentMetadataAsync(id, actor, cancellationToken);
            await RequireAccessAsync(documents, actor, head, required, cancellationToken);
        }

        // Check the exact selected revision before materializing any package bytes.
        // The service rechecks grants and lifecycle even when the callback declines.
        IResult? error = null;
        var (package, access) = await documents.OpenDocumentIfAsync(new DocumentIdentity.Resource(id), revision,
            actor, ShouldOpen, cancellationToken, openCurrentCopy: openCurrentCopy);
        if (package is null) return error!;
        return await UsePackageAsync(context, package, async opened =>
        {
            if (!documents.UsesStoredGrants)
                access = await RequireAccessAsync(documents, actor, opened.Current, required, cancellationToken);
            else if (!access.HasFlag(required)) throw new UnauthorizedAccessException();
            return await action(opened, access);
        });

        bool ShouldOpen(DocumentHead head, DocumentPackage selected, DateTime _)
        {
            if (documents.UsesStoredGrants && required.HasFlag(DocumentAccess.Write) &&
                !documents.Access(actor, head).HasFlag(required)) throw new UnauthorizedAccessException();
            error = CheckFormat(head, format) ?? (operations
                ? CheckVersion() ?? CheckPackageSize(selected.Length, format)
                : CheckPackageSize(selected.Length, format) ?? CheckVersion());
            return error is null;

            IResult? CheckVersion() =>
                expectedVersion is not null && Version(selected) != expectedVersion ? Stale(format) : null;
        }
    }

    private static async ValueTask<DocumentAccess> RequireAccessAsync(CellBridgeDocumentService documents,
        CellBridgeActor actor, DocumentHead head, DocumentAccess required, CancellationToken cancellationToken)
    {
        var access = await documents.GetAccessAsync(actor, head, cancellationToken);
        if (!access.HasFlag(required)) throw new UnauthorizedAccessException();
        return access;
    }

    private static async Task<DocumentPackage> CommitPackageAsync(HttpContext context, CellBridgeActor actor,
        DocumentPackage expected, MemoryStream updated)
    {
        var ct = context.RequestAborted;
        if (updated is CompositePackageStream delta)
            await OfficePackagePrefetch.WarmEditEdgesAsync(delta, ct);
        return await BrowserCoauthor.CommitAsync(context, actor, expected, updated, ct);
    }

    private static async Task<IResult> PreviewWorkbook(DocumentDownload opened, WorkbookSaveRequest request,
        BrowserFormula.CalculationCache calculations, CancellationToken ct)
    {
        await OfficePackagePrefetch.WarmAsync(opened.Content, ct);
        var sheets = BrowserWorkbook.Preview(opened.Content, request.Changes!, calculatedOnly: true,
            isolateInvalidFormulas: request.IsolateInvalidFormulas, cache: calculations);
        return Results.Json(new
        {
            request.Version,
            sheets = sheets.Select(sheet => new
            {
                sheet.Name,
                cells = sheet.Cells.Where(cell => cell.Calculated)
                    .Select(cell => new { cell.Address, cell.Value, cell.ResultType }),
                sheet.Charts,
                sheet.InvalidFormulas
            })
        }, JsonSerializerOptions.Web);
    }

    private static Task<(TCommand? Command, IResult? Error)> ReadJsonCommandAsync<TCommand>(HttpContext context,
        IAntiforgery antiforgery, DocumentFormat format, JsonSerializerOptions options, string contentTypeError)
        where TCommand : class =>
        ReadJsonCommandAsync<TCommand>(context, antiforgery, format.MaxRequestBytes, () => RequestTooLarge(format),
            options, contentTypeError);

    private static async Task<(TCommand? Command, IResult? Error)> ReadJsonCommandAsync<TCommand>(HttpContext context,
        IAntiforgery antiforgery, int maxRequestBytes, Func<IResult> tooLarge, JsonSerializerOptions options, string contentTypeError)
        where TCommand : class
    {
        var request = context.Request;
        if (!request.HasJsonContentType())
            return (null, Error(StatusCodes.Status415UnsupportedMediaType, contentTypeError));
        if (request.ContentLength > maxRequestBytes) return (null, tooLarge());
        await ValidateAntiforgeryAsync(context, antiforgery);

        var cancellationToken = context.RequestAborted;
        var capacity = (int)(request.ContentLength ?? maxRequestBytes) + 1;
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
            if (length > maxRequestBytes) return (null, tooLarge());
            if (request.ContentLength is long expected && length != expected)
                return (null, Error(StatusCodes.Status400BadRequest, "The request length does not match the document data."));
            return (JsonSerializer.Deserialize<TCommand>(buffer.AsSpan(0, length), options), null);
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
        }
    }

    internal static async Task ValidateAntiforgeryAsync(HttpContext context, IAntiforgery antiforgery)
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
        block.Reference is not null || block.Picture?.CanEdit == true || block.Footnotes?.Any(note => note.CanEdit) == true ||
        block.Table?.SelfAndDescendants().Any(table =>
            table.CanEditStructure || table.Cells().Any(cell =>
                cell.Paragraphs.Any(p => p.CanEditText || p.Picture?.CanEdit == true))) == true;

    private static (MemoryStream Package, Func<BrowserMergeScope?, BrowserWordView>? Read) ApplyWord(
        Stream stream, WordSaveRequest edit, CellBridgeActor actor) => edit switch
    {
        { StyleEdit: { } style } => (WordEditingPackage.EditStyle(stream, style), null),
        { ReferenceEdit: { } reference } => BrowserWord.PrepareReferenceEdit(stream, reference),
        { TableEdit: { } table } => (WordEditingPackage.EditTable(stream, table), null),
        { PictureInsert: { } picture } => BrowserWord.PreparePictureInsert(stream, picture),
        { ObjectEdit: { } change } => BrowserWord.PrepareObjectEdit(stream, change),
        { PageSetup: { } pageSetup } => (WordEditingPackage.EditPageSetup(stream, pageSetup), null),
        { Review: { } review } => (BrowserWord.Review(stream, review, actor.Identity.DisplayName), null),
        _ => BrowserWord.PrepareParagraphSave(stream, edit.Paragraphs!)
    };

    private static bool ValidWordRevision(WordRevisionRequest edit) =>
        edit.Source >= 0 && edit.Id is { Length: > 0 } && edit.Decision is "accept" or "reject";

    private static (MemoryStream Package, Func<BrowserMergeScope?, BrowserWordView>? Read) ApplyWordRevision(
        Stream stream, WordRevisionRequest edit, CellBridgeActor actor) =>
        (BrowserWord.Review(stream, new(edit.Decision!, edit.Source, edit.Id), actor.Identity.DisplayName), null);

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
        { Restore.ValueKind: not JsonValueKind.Undefined } => edit.Paragraphs is null && edit.Review is null &&
            edit.ObjectEdit is null && edit.TableEdit is null && edit.PictureInsert is null && edit.PageSetup is null &&
            edit.ReferenceEdit is null && edit.StyleEdit is null && edit.ExtraProperties is null,
        { StyleEdit: { } style } => edit.Paragraphs is null && edit.Review is null && edit.ObjectEdit is null &&
            edit.TableEdit is null && edit.PictureInsert is null && edit.PageSetup is null && edit.ReferenceEdit is null &&
            edit.ExtraProperties is null && ValidEditKind(style.Kind) && !string.IsNullOrEmpty(style.Id),
        { ReferenceEdit: { } reference } => edit.Paragraphs is null && edit.Review is null && edit.ObjectEdit is null &&
            edit.TableEdit is null && edit.PictureInsert is null && edit.PageSetup is null && edit.ExtraProperties is null &&
            ValidEditKind(reference.Kind) && (reference.Kind == "setContents" ? reference.Source >= -1 : reference.Source >= 0),
        { PageSetup: { } pageSetup } => edit.Paragraphs is null && edit.Review is null && edit.ObjectEdit is null &&
            edit.TableEdit is null && edit.PictureInsert is null && edit.ExtraProperties is null && pageSetup.IsValid(),
        { Paragraphs: { } paragraphs, Review: null, ObjectEdit: null, TableEdit: null, PictureInsert: null } =>
            !Array.Exists(paragraphs, paragraph => paragraph is null || paragraph.Style is null ||
                paragraph.Align is null || paragraph.Runs is null || Array.Exists(paragraph.Runs, run => run?.Text is null)),
        { Paragraphs: null, Review: { } review, ObjectEdit: null, TableEdit: null, PictureInsert: null } =>
            review.Source >= 0 && review.Start is not < 0 && review.Length is not < 0 &&
            review.Kind is "accept" or "reject" or "editInsertion" or "suggest" or "comment" or "reply" or
                "resolve" or "reopen" or "deleteComment",
        { Paragraphs: null, Review: null, ObjectEdit: { } change, TableEdit: null, PictureInsert: null } =>
            change.Source >= 0 && change.TableParagraph is not < 0 &&
            (change.Runs is null || !Array.Exists(change.Runs, run => run?.Text is null)),
        { Paragraphs: null, Review: null, ObjectEdit: null, TableEdit: { } table, PictureInsert: null } =>
            ValidEditKind(table.Kind) && (table.Kind == "insert" ? table.Source >= -1 : table.Source >= 0),
        { Paragraphs: null, Review: null, ObjectEdit: null, TableEdit: null, PictureInsert: { } picture } =>
            picture.Source >= -1 && picture.Data is { Length: > 0 } && picture.Alt is not null,
        _ => false,
    };

    private static bool ValidSlidesSave(SlidesSaveRequest edit) =>
        edit.Restore.ValueKind != JsonValueKind.Undefined
            ? edit.Edit is null && edit.Changes is null && edit.ExtraProperties is null
            : edit.Edit is { } authoring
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
        catch (InvalidDataException error) when (error.InnerException is BrowserWorkbook.FormulaEditException formula)
        {
            return Results.Json(new { error = formula.Message, formula.Sheet, address = formula.Address.ToString() },
                JsonSerializerOptions.Web, statusCode: StatusCodes.Status422UnprocessableEntity);
        }
        catch (InvalidDataException error) when (error.InnerException is BrowserWorkbook.InputException)
        {
            return Error(StatusCodes.Status422UnprocessableEntity, error.InnerException.Message);
        }
        catch (InvalidDataException error) when (HttpMethods.IsPost(context.Request.Method) && IsEditInstruction(error.Message))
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

    // Word and Slides also use InvalidDataException for package parsing. Only exact, fixed
    // instructions are safe to return. Never forward a path, imported value or parser message.
    private static bool IsEditInstruction(string message) => message is
        BrowserImage.UploadError or
        "Use picture dimensions between 1 and 1440 points." or
        "Use valid picture alternative text with no more than 256 characters." or
        "Choose a current Word block after which to insert the picture." or
        "Choose a current Word table paragraph or inline picture that can be edited." or
        "This picture cannot be edited within the browser's Word display limits." or
        "This replacement exceeds the browser's Word picture display limits." or
        "Open this protected or signed document in Word to edit it." or
        "Use suggestions when Word Track Changes is on." or
        "Choose a paragraph in this document to review." or
        "Choose a paragraph that can be reviewed in the browser." or
        "Keep original paragraphs in their sections and use each source once." or
        "Choose a supported paragraph style and alignment." or
        "Choose a current Word table that can be edited." or
        "Choose a row or column within the Word table." or
        "The edit crosses a merged cell. Split that cell first." or
        "Delete the Word table to remove its last row." or
        "Delete the Word table to remove its last column." or
        "Choose an editable top-level embedded PNG or JPEG picture." or
        "Choose a smaller picture. Visible pictures can use up to 8 MiB in total." or
        "Open this protected or signed presentation in PowerPoint to edit it." or
        "Keep at least one slide in the presentation." or
        "Choose a slide in this presentation." or
        "Choose a slide and an editable paragraph." or
        "Choose a visible shape, picture, or table that supports this edit." or
        "The object does not permit that move or resize." or
        "Choose a supported presentation object edit." or
        "Choose a supported shape type." or
        "Use at most 256 line breaks per paragraph and 4,096 per save." or
        "Remove unsupported control characters from the edited text." or
        "Enter a value in the table cell. Use Excel to add a table formula.";

    private static DocumentView View(HttpContext context, IAntiforgery antiforgery, string path,
        DocumentPackage package, CellBridgeActor actor, bool canWrite, string? mergeScope, Guid? mount)
    {
        var presenceScope = mount is { } mapping
            ? context.RequestServices.GetRequiredService<BrowserPresenceRegistry>().Scope(
                new(BrowserPresenceRegistry.Mount(context.Request, mapping, trailingSegments: 3), package.ResourceId,
                    package.LifecycleGeneration), actor.Identity.Subject)
            : null;
        var pathUri = context.Request.PathBase.Add(context.Request.Path).ToUriComponent().TrimEnd('/');
        var draftScope = mount.HasValue && canWrite ? DraftScope(context.Request, actor, package, pathUri) : null;
        return new(Path.GetFileName(path), Version(package), canWrite, antiforgery.GetAndStoreTokens(context).RequestToken!,
            mergeScope, presenceScope, package, pathUri, draftScope);
    }

    internal static string Version(DocumentPackage package) =>
        WebEncoders.Base64UrlEncode(SHA256.HashData(JsonSerializer.SerializeToUtf8Bytes(package)));

    private static IResult? CheckDocument(DocumentHead head, DocumentFormat format) =>
        CheckFormat(head, format) ?? CheckPackageSize(head.Package.Length, format);

    private static IResult? CheckPackageSize(long length, DocumentFormat format) =>
        length > MaxPackageBytes ? PackageTooLarge(format) : null;

    private static IResult? CheckFormat(DocumentHead head, DocumentFormat format)
    {
        var extension = OfficeDocumentFormat.ForPath(head.Path)?.Extension;
        if (extension is not null && format.SupportsExtension(extension)) return null;
        var supported = format.MacroExtension is { } macro ? $"{format.Extension} and {macro}" : format.Extension;
        return Error(StatusCodes.Status415UnsupportedMediaType, $"The browser editor supports {supported} {format.Kind}s.");
    }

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
        string RequestLimit, string InvalidEditMessage)
    {
        internal string? MacroExtension => Extension switch
        {
            ".docx" => ".docm",
            ".xlsx" => ".xlsm",
            ".pptx" => ".pptm",
            _ => null,
        };

        internal bool SupportsExtension(string extension) =>
            Extension.Equals(extension, StringComparison.OrdinalIgnoreCase) ||
            MacroExtension?.Equals(extension, StringComparison.OrdinalIgnoreCase) == true;
    }
    private sealed record DocumentView(string Name, string Version, bool CanWrite, string CsrfToken, string? MergeScope,
        string? PresenceScope, DocumentPackage Package, string ApiPath, string? DraftScope);

    private interface ISaveRequest
    {
        string? Version { get; }
    }

    private sealed record WordSaveRequest(string? Version, BrowserParagraph[]? Paragraphs, BrowserReviewAction? Review,
        WordObjectEdit? ObjectEdit, WordTableEdit? TableEdit, WordPictureInsert? PictureInsert, WordPageSetup? PageSetup,
        WordReferenceEdit? ReferenceEdit, WordStyleEdit? StyleEdit, JsonElement History, JsonElement Restore) : IHistorySaveRequest
    {
        [JsonExtensionData]
        public Dictionary<string, JsonElement>? ExtraProperties { get; init; }

        HistoryMode IHistorySaveRequest.Mode =>
            Review is not null || ObjectEdit is not null || TableEdit is not null || PictureInsert is not null ||
                PageSetup is not null || ReferenceEdit is not null || StyleEdit is not null
                ? HistoryMode.Record : HistoryMode.Continue;
    }

    private sealed record WordRevisionRequest(string? Version, [property: JsonRequired] int Source, string? Id,
        string? Decision) : ISaveRequest;

    private sealed record SlidesSaveRequest(string? Version, BrowserSlideChange[]? Changes, BrowserSlideEdit? Edit,
        JsonElement History, JsonElement Restore) : IHistorySaveRequest
    {
        [JsonExtensionData]
        public Dictionary<string, JsonElement>? ExtraProperties { get; init; }

        HistoryMode IHistorySaveRequest.Mode => Edit is not null ? HistoryMode.Record : HistoryMode.Continue;
    }
}
