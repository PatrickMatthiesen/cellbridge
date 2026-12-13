using System.Text.Json;
using System.Text.Json.Serialization;
using CellBridge.AspNetCore;
using CellBridge.Client.Excel;
using CellBridge.Client.PowerPoint;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.Antiforgery;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserDocumentEndpoints
{
    private static readonly JsonSerializerOptions OperationsJson = new(JsonSerializerOptions.Web)
    {
        AllowDuplicateProperties = false,
        RespectRequiredConstructorParameters = true,
        Converters = { new JsonStringEnumConverter(JsonNamingPolicy.CamelCase, allowIntegerValues: false) },
    };

    private static void MapWorkbookOperations(RouteGroupBuilder routes, string pattern, DocumentFormat format) =>
        MapOperations<ExcelDocumentCommand, ExcelDocumentResult>(routes, pattern, format,
            command => (command.IsWrite, command.Version),
            (input, command, version, canEdit, ct) =>
                ExcelDocumentPackage.Execute(input, command, version, canEdit, cancellationToken: ct),
            (result, version) => result with { Version = version });

    private static void MapSlideOperations(RouteGroupBuilder routes, string pattern, DocumentFormat format) =>
        MapOperations<PowerPointDocumentCommand, PowerPointDocumentResult>(routes, pattern, format,
            command => (!PowerPointDocumentPackage.IsRead(command.Operation), command.Version),
            (input, command, version, canEdit, ct) =>
                PowerPointDocumentPackage.Execute(input, command, version, canEdit, cancellationToken: ct),
            (result, version) => result with { Version = version });

    private static void MapOperations<TCommand, TResult>(RouteGroupBuilder routes, string pattern, DocumentFormat format,
        Func<TCommand, (bool IsWrite, string? Version)> describe,
        Func<Stream, TCommand, string, bool, CancellationToken, (TResult Result, MemoryStream? UpdatedPackage)> execute,
        Func<TResult, string, TResult> withVersion) where TCommand : class
    {
        format = format with { MaxRequestBytes = 16 * 1024 * 1024, RequestLimit = "16 MiB" };
        routes.MapGet(pattern, (Guid id, HttpContext context, CellBridgeDocumentService documents,
            IAntiforgery antiforgery) => RunAsync(context, id, format, async actor =>
        {
            var ct = context.RequestAborted;
            var head = await documents.GetDocumentMetadataAsync(id, actor, ct);
            var access = await documents.GetAccessAsync(actor, head, ct);
            if (!access.HasFlag(DocumentAccess.Read)) throw new UnauthorizedAccessException();
            if (CheckFormat(head, format) is { } error) return error;
            return Results.Json(new
            {
                version = Version(head.Package),
                canEdit = access.HasFlag(DocumentAccess.Write),
                csrfToken = antiforgery.GetAndStoreTokens(context).RequestToken!,
            }, OperationsJson);
        }));

        routes.MapPost(pattern, (Guid id, HttpContext context, CellBridgeDocumentService documents,
            IAntiforgery antiforgery) => RunAsync(context, id, format, async actor =>
        {
            var ct = context.RequestAborted;
            if (!context.Request.HasJsonContentType())
                return Error(StatusCodes.Status415UnsupportedMediaType, $"Send the {format.Kind} operation as JSON.");
            if (context.Request.ContentLength > format.MaxRequestBytes) return RequestTooLarge(format);
            await ValidateAntiforgeryAsync(context, antiforgery);

            var (command, requestError) = await ReadCommandAsync<TCommand>(context.Request, format, OperationsJson, ct);
            if (requestError is not null) return requestError;
            if (command is null)
                return Error(StatusCodes.Status400BadRequest, $"Send a {format.Kind} operation.");
            var (isWrite, expectedVersion) = describe(command);
            if (isWrite && string.IsNullOrWhiteSpace(expectedVersion))
                return Error(StatusCodes.Status400BadRequest, $"Send the current {format.Kind} version with the operation.");

            var required = isWrite ? DocumentAccess.Read | DocumentAccess.Write : DocumentAccess.Read;
            var head = await documents.GetDocumentMetadataAsync(id, actor, ct);
            if (isWrite && !(await documents.GetAccessAsync(actor, head, ct)).HasFlag(required))
                throw new UnauthorizedAccessException();
            if (CheckFormat(head, format) is { } error) return error;
            if (isWrite && Version(head.Package) != expectedVersion) return Stale(format);
            if (head.Package.Length > MaxPackageBytes) return PackageTooLarge(format);

            await using var opened = await documents.OpenDocumentAsync(new DocumentIdentity.Resource(id), null, actor, ct);
            var access = await documents.GetAccessAsync(actor, opened.Current, ct);
            if (!access.HasFlag(required)) throw new UnauthorizedAccessException();
            if (CheckFormat(opened.Current, format) is { } changed) return changed;
            var version = Version(opened.Package);
            if (isWrite && version != expectedVersion) return Stale(format);
            if (opened.Package.Length > MaxPackageBytes) return PackageTooLarge(format);

            var (result, updatedPackage) = execute(opened.Content, command, version, access.HasFlag(DocumentAccess.Write), ct);
            using var updated = updatedPackage;
            if (isWrite && updated is not null)
            {
                if (updated.Length > MaxPackageBytes) return PackageTooLarge(format);
                var saved = await BrowserCoauthor.CommitAsync(context, actor, opened.Package, updated.ToArray(), ct);
                result = withVersion(result, Version(saved));
            }
            return Results.Json(result, OperationsJson);
        }));
    }
}
