using System.Text.Json;
using System.Text.Json.Serialization;
using CellBridge.AspNetCore;
using CellBridge.Client;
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
            var access = await RequireAccessAsync(documents, actor, head, DocumentAccess.Read, ct);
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
            var (command, requestError) = await ReadJsonCommandAsync<TCommand>(context, antiforgery, format,
                OperationsJson, $"Send the {format.Kind} operation as JSON.");
            if (requestError is not null) return requestError;
            if (command is null)
                return Error(StatusCodes.Status400BadRequest, $"Send a {format.Kind} operation.");
            var (isWrite, expectedVersion) = describe(command);
            if (isWrite && string.IsNullOrWhiteSpace(expectedVersion))
                return Error(StatusCodes.Status400BadRequest, $"Send the current {format.Kind} version with the operation.");

            return await WithOpenDocumentAsync(context, id, actor, documents, format,
                isWrite ? expectedVersion : null, isWrite ? DocumentAccess.Read | DocumentAccess.Write : DocumentAccess.Read,
                operations: true, async (opened, access) =>
                {
                    var version = isWrite ? expectedVersion! : Version(opened.Package);
                    if (opened.Content is ChunkMapStream indexed)
                    {
                        if (command is ExcelDocumentCommand excel && excel.IsValid() &&
                            (excel.Version is null || excel.Version == version))
                            await OfficePackagePrefetch.WarmWorkbookOperationAsync(indexed, excel, ct);
                        else if (command is PowerPointDocumentCommand slides &&
                            PowerPointDocumentPackage.Validate(slides) is null && (slides.Version is null || slides.Version == version))
                            await OfficePackagePrefetch.WarmPresentationOperationAsync(indexed, slides, ct);
                    }
                    var (result, updatedPackage) = execute(opened.Content, command, version,
                        access.HasFlag(DocumentAccess.Write), ct);
                    using var updated = updatedPackage;
                    if (isWrite && updated is not null)
                    {
                        if (CheckPackageSize(updated.Length, format) is { } error) return error;
                        var saved = await CommitPackageAsync(context, actor, opened.Package, updated);
                        result = withVersion(result, Version(saved));
                    }
                    return Results.Json(result, OperationsJson);
                });
        }));
    }
}
