using System.ComponentModel;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.Json.Serialization.Metadata;
using CellBridge.Client.Excel;
using CellBridge.Client.PowerPoint;
using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.Logging;
using ModelContextProtocol;
using ModelContextProtocol.Server;

namespace CellBridge.Mcp.AspNetCore;

[McpServerToolType]
internal sealed class McpDocumentCommandTools(McpWorkbookRegistry registry, McpRequestIdentity identity,
    ILogger<McpDocumentCommandTools> logger)
{
    private const int MaxCommandBytes = 256 * 1024;
    private const string UnavailableVersion = "The version is unavailable for this handle. Read the document to get a version.";

    internal static JsonSerializerOptions SerializerOptions { get; } = new(JsonSerializerDefaults.Web)
    {
        AllowDuplicateProperties = false,
        Converters = { new JsonStringEnumConverter(JsonNamingPolicy.CamelCase, allowIntegerValues: false) },
        RespectRequiredConstructorParameters = true,
        TypeInfoResolver = new DefaultJsonTypeInfoResolver(),
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow,
    };

    [McpServerTool(Name = "execute_excel_command", Destructive = true, Idempotent = true, OpenWorld = false, UseStructuredContent = true)]
    [Description("Run a typed Excel command on an open workbook. Writes require a version from this tool and a unique operationId. SetCells applies all sheet edits atomically.")]
    public Task<ExcelDocumentResult> ExecuteExcelCommand(string workbookHandle, ExcelDocumentCommand command,
        [Description("Required for writes. Retry with the same operationId and command on this handle.")] string? operationId = null,
        CancellationToken cancellationToken = default)
    {
        var access = command?.Operation switch
        {
            ExcelDocumentOperation.ListSheets or ExcelDocumentOperation.ReadRange => DocumentAccess.Read,
            ExcelDocumentOperation.SetCells or ExcelDocumentOperation.ClearRange or ExcelDocumentOperation.AddSheet => DocumentAccess.Write,
            _ => throw new McpException("Supply a supported Excel command."),
        };
        return UseAsync(McpDocumentFormat.Excel, workbookHandle, access, async (entry, token) =>
        {
            CheckCommand(command, command.Version, access, operationId);
            var workbook = entry.Workbook!;

            async Task<ExcelDocumentResult> Execute(CancellationToken commandToken)
            {
                if (!TryResolveVersion(entry, command.Version, out var version))
                    return new(ExcelDocumentStatus.BaseRevisionUnavailable, UnavailableVersion);

                var result = await workbook.ExecuteAsync(command with { Version = version }, registry.MaxReadCells, commandToken);
                return Present(result);
            }

            ExcelDocumentResult Present(ExcelDocumentResult result) => result with
            {
                Version = entry.TokenForVersion(result.Version),
                Message = result.Status == ExcelDocumentStatus.OutcomeUnknown && entry.HasPendingCommit
                    ? McpWorkbookEntry.PendingWriteMessage : result.Message,
            };

            if (access == DocumentAccess.Write)
            {
                var mutation = McpWorkbookTools.Fingerprint(new { tool = "execute_excel_command", command });
                return await entry.WriteCommandAsync(operationId!, mutation, Execute,
                    async retryToken => Present(await workbook.RetryPendingOperationAsync(retryToken)),
                    () => new ExcelDocumentResult(ExcelDocumentStatus.OutcomeUnknown, McpWorkbookEntry.PendingWriteMessage), token);
            }

            EnsureNoPendingWrite(entry);
            var read = await Execute(token);
            if (read.CanEdit ?? (read.Status == ExcelDocumentStatus.Success))
                return read with { CanEdit = await registry.CanWriteAsync(entry, token) };
            return read;
        }, cancellationToken);
    }

    [McpServerTool(Name = "execute_powerpoint_command", Destructive = true, Idempotent = true, OpenWorld = false, UseStructuredContent = true)]
    [Description("Run a typed PowerPoint command on an open presentation. ListSlides returns slide IDs and zero-based positions. ReadSlide returns shapes and notes. Writes require a version from this tool and a unique operationId.")]
    public Task<McpPowerPointCommandResult> ExecutePowerPointCommand(string presentationHandle, PowerPointDocumentCommand command,
        [Description("Required for writes. Retry with the same operationId and command on this handle.")] string? operationId = null,
        [Description("Zero-based start position for ListSlides.")] int? startIndex = null,
        [Description("Maximum slides to return for ListSlides.")] int? maxSlides = null,
        CancellationToken cancellationToken = default)
    {
        var access = command?.Operation switch
        {
            PowerPointDocumentOperation.ListSlides or PowerPointDocumentOperation.ReadSlide => DocumentAccess.Read,
            PowerPointDocumentOperation.SetShapeText or PowerPointDocumentOperation.SetSlideNotes or
                PowerPointDocumentOperation.AddSlide or PowerPointDocumentOperation.DeleteSlide => DocumentAccess.Write,
            _ => throw new McpException("Supply a supported PowerPoint command."),
        };
        return UseAsync(McpDocumentFormat.PowerPoint, presentationHandle, access, async (entry, token) =>
        {
            CheckCommand(command, command.Version, access, operationId);
            if (command.Operation is PowerPointDocumentOperation.SetShapeText or PowerPointDocumentOperation.SetSlideNotes)
                McpOfficeTools.CheckText(command.Text);
            if ((startIndex is not null || maxSlides is not null) && command.Operation != PowerPointDocumentOperation.ListSlides)
                throw new McpException("Only ListSlides accepts startIndex and maxSlides.");
            var start = startIndex ?? 0;
            var limit = maxSlides ?? registry.MaxOfficeReadItems;
            ArgumentOutOfRangeException.ThrowIfNegative(start);
            if (limit < 1 || limit > registry.MaxOfficeReadItems)
                throw new McpException($"maxSlides must be between 1 and {registry.MaxOfficeReadItems}.");

            var presentation = entry.Presentation!;

            async Task<McpPowerPointCommandResult> Execute(CancellationToken commandToken)
            {
                if (!TryResolveVersion(entry, command.Version, out var version))
                    return new(PowerPointDocumentStatus.BaseRevisionUnavailable, UnavailableVersion);

                var result = await presentation.ExecuteAsync(command with { Version = version }, commandToken);
                return Present(result);
            }

            McpPowerPointCommandResult Present(PowerPointDocumentResult result)
            {
                var nextIndex = result.Slides is { } slides && slides.Count - start > limit ? start + limit : (int?)null;
                var message = result.Status == PowerPointDocumentStatus.OutcomeUnknown && entry.HasPendingCommit
                    ? McpWorkbookEntry.PendingWriteMessage : result.Message;
                var page = result.Slides?.Skip(start).Take(limit)
                    .Select(slide => new McpSlideSummary(slide.Id, slide.Position)).ToArray();
                return new(result.Status, message, entry.TokenForVersion(result.Version), result.CanEdit,
                    page, result.Slide, result.AddedSlideId, nextIndex);
            }

            if (access == DocumentAccess.Write)
            {
                var mutation = McpWorkbookTools.Fingerprint(new { tool = "execute_powerpoint_command", command });
                return await entry.WriteCommandAsync(operationId!, mutation, Execute,
                    async retryToken => Present(await presentation.RetryPendingOperationAsync(retryToken)),
                    () => new McpPowerPointCommandResult(PowerPointDocumentStatus.OutcomeUnknown, McpWorkbookEntry.PendingWriteMessage), token);
            }

            EnsureNoPendingWrite(entry);
            var read = await Execute(token);
            if (read.CanEdit ?? (read.Status == PowerPointDocumentStatus.Success))
                return read with { CanEdit = await registry.CanWriteAsync(entry, token) };
            return read;
        }, cancellationToken);
    }

    private Task<T> UseAsync<T>(McpDocumentFormat format, string handle, DocumentAccess access,
        Func<McpWorkbookEntry, CancellationToken, Task<T>> use, CancellationToken cancellationToken) =>
        McpOfficeTools.RunAsync(format, () => registry.UseAsync(identity, handle, format, access,
            async (entry, token) => McpOfficeTools.CheckResponse(await use(entry, token), SerializerOptions),
            cancellationToken), logger);

    private static void CheckCommand<T>(T command, string? version, DocumentAccess access, string? operationId)
    {
        if (access == DocumentAccess.Write)
        {
            McpOfficeTools.RequireOperationId(operationId);
            if (version is null)
                throw new McpException("Supply the version returned by this command tool for this handle.");
        }
        else if (operationId is not null)
        {
            throw new McpException("Only write commands accept an operationId.");
        }

        if (version is { Length: not 64 })
            throw new McpException(UnavailableVersion);
        McpOfficeTools.CheckJsonSize(command, SerializerOptions, MaxCommandBytes,
            "The Office command is too large. Supply less document content.");
    }

    private static bool TryResolveVersion(McpWorkbookEntry entry, string? token, out string? version)
    {
        version = null;
        return token is null || entry.TryResolveVersion(token, out version);
    }

    private static void EnsureNoPendingWrite(McpWorkbookEntry entry)
    {
        if (entry.HasPendingCommit)
            throw new McpException(McpWorkbookEntry.PendingWriteMessage);
    }
}

internal sealed record McpPowerPointCommandResult(PowerPointDocumentStatus Status, string? Message = null,
    string? Version = null, bool? CanEdit = null, IReadOnlyList<McpSlideSummary>? Slides = null,
    PowerPointSlide? Slide = null, uint? AddedSlideId = null, int? NextIndex = null);
