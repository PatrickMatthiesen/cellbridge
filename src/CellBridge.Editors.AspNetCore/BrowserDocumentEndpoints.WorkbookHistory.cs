using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Serialization;
using CellBridge.AspNetCore;
using CellBridge.Client;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.DataProtection;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserDocumentEndpoints
{
    private static void MapWorkbook(RouteGroupBuilder routes, string pattern, DocumentFormat format, Guid mount,
        BrowserFormula.CalculationCache calculations) =>
        MapDocument<WorkbookSaveRequest, BrowserSheet[]>(routes, pattern, format with
        {
            InvalidEditMessage = "Send a workbook version with cell changes or dimensions, one workbook edit, or one restore proof."
        }, mount, (stream, scope) => BrowserWorkbook.Read(stream, scope, calculations), ValidWorkbookSave,
            (stream, edit, _, scope) => ApplyWorkbook(stream, edit, scope, calculations),
            WorkbookResponse);

    private static (MemoryStream Package, Func<BrowserMergeScope?, BrowserSheet[]>? Read) ApplyWorkbook(
        Stream stream, WorkbookSaveRequest edit, BrowserMergeScope? scope, BrowserFormula.CalculationCache calculations)
    {
        if (edit.Edit is { } authoring)
            return (BrowserWorkbook.AuthorForSave(stream, authoring, MaxPackageBytes), null);
        if (edit.Dimensions is { Length: > 0 } dimensions)
            return (BrowserWorkbook.Apply(stream, edit.Changes, dimensions, calculations), null);
        return BrowserWorkbook.PrepareCellSave(stream, edit.Changes!, scope, calculations);
    }

    private static async Task<(MemoryStream? Restored, SaveHistory? History, IResult? Error)> PrepareHistoryAsync(
        HttpContext context, CellBridgeDocumentService documents, CellBridgeActor actor, DocumentFormat format,
        DocumentHead currentHead, IHistorySaveRequest edit, Guid? mount)
    {
        var hasHistory = edit.History.ValueKind != JsonValueKind.Undefined;
        if (!hasHistory && edit.Mode == HistoryMode.Continue && edit.Restore.ValueKind == JsonValueKind.Undefined)
            return default;

        var head = currentHead.Package;
        var workbook = format.Extension == ".xlsx";
        var protector = context.RequestServices.GetRequiredService<IDataProtectionProvider>()
            .CreateProtector(workbook ? "CellBridge.BrowserWorkbook.History.v1" : "CellBridge.BrowserDocument.History.v1",
                actor.Identity.Subject,
                head.ResourceId.ToString("D"), head.LifecycleGeneration.ToString(CultureInfo.InvariantCulture));
        if (!workbook)
            protector = protector.CreateProtector(format.Extension,
                BrowserPresenceRegistry.Mount(context.Request, mount!.Value, trailingSegments: 3),
                JsonSerializer.Serialize(currentHead.Security.AuthorizationPolicy, SaveJson));

        var prior = ReadHistoryProof(protector, edit.History);
        var current = prior is not null && prior.Revision == head.RevisionNumber && prior.Version == edit.Version;

        if (edit.Restore.ValueKind != JsonValueKind.Undefined)
        {
            if (prior is null || ReadHistoryProof(protector, edit.Restore) is not { CanRestore: true } target)
                return (null, null, Error(StatusCodes.Status422UnprocessableEntity,
                    $"The {format.Kind} restore proof is missing or invalid."));
            if (!current || target.ChainId != prior.ChainId || target.Revision > prior.Revision)
                return (null, null, Error(StatusCodes.Status409Conflict,
                    $"The {format.Kind} undo history has changed. Reload the {format.Kind} before restoring."));

            // The target proof names the commit. Its predecessor is the only revision that proof can restore.
            var ct = context.RequestAborted;
            DocumentDownload historical;
            try
            {
                historical = await documents.OpenDocumentAsync(new DocumentIdentity.Resource(head.ResourceId),
                    target.PreviousRevision, actor, ct);
            }
            catch (KeyNotFoundException)
            {
                // A missing document still returns 404. Gone applies to the target revision.
                await documents.GetDocumentMetadataAsync(head.ResourceId, actor, ct);
                return (null, null, Error(StatusCodes.Status410Gone,
                    $"The {format.Kind} revision needed for this undo or redo is no longer available."));
            }

            await using (historical)
            {
                if (historical.Current.Package != head || !workbook &&
                    historical.Current.Security.AuthorizationPolicy != currentHead.Security.AuthorizationPolicy)
                    return (null, null, Stale(format));
                if (CheckDocument(historical.Current, format) is { } changed) return (null, null, changed);
                await RequireAccessAsync(documents, actor, historical.Current, RestoreAccess, ct);

                var selected = historical.Package;
                if (selected.ResourceId != head.ResourceId || selected.LifecycleGeneration != head.LifecycleGeneration ||
                    selected.RevisionNumber != target.PreviousRevision || Version(selected) != target.PreviousVersion ||
                    selected.Length > MaxPackageBytes ||
                    await ReadHistoryPackageAsync(historical.Content, selected.Length, ct) is not { } package ||
                    package.LongLength != selected.Length)
                    return (null, null, Error(StatusCodes.Status422UnprocessableEntity,
                        $"The {format.Kind} revision cannot be restored in the browser."));

                return (BrowserPackageInput.CreateOwnedStream(package),
                    new(protector, prior.ChainId, CanRestore: true, Reset: false), null);
            }
        }

        var record = edit.Mode == HistoryMode.Record;
        Guid? chainId = current ? prior!.ChainId : null;
        if (record) chainId ??= Guid.NewGuid();
        return (null, new(protector, chainId, record, Reset: !current && hasHistory), null);
    }

    private static async ValueTask<byte[]?> ReadHistoryPackageAsync(Stream content, long length, CancellationToken ct)
    {
        if (content is not ChunkMapStream indexed)
            return BrowserPackageInput.TryRead(content, MaxPackageBytes, ct)?.Bytes;
        if (indexed.Length - indexed.Position != length) return null;
        var bytes = new byte[(int)length];
        await indexed.ReadExactlyAsync(bytes, ct);
        return bytes;
    }

    private static void ValidateRestoreHead(DocumentHead head, StorageLimits limits)
    {
        var package = head.Package;
        if (package.ResourceId != head.ResourceId || package.LifecycleGeneration != head.LifecycleGeneration ||
            package.RevisionNumber != head.LatestRevisionNumber)
            throw new StorageCorruptionException("Invalid or unsupported current package reconstruction descriptor.");
        package.ValidateDescriptor(limits.MaxDocumentBytes);
    }

    private static HistoryProof? ReadHistoryProof(IDataProtector protector, JsonElement value)
    {
        if (value.ValueKind != JsonValueKind.String || value.GetString() is not { Length: > 0 and <= 2048 } token)
            return null;
        try
        {
            var proof = JsonSerializer.Deserialize<HistoryProof>(protector.Unprotect(token), SaveJson);
            return proof is { ChainId: var chain, Revision: > 1, Version.Length: 43, PreviousVersion.Length: 43 } &&
                chain != Guid.Empty && proof.PreviousRevision == proof.Revision - 1 ? proof : null;
        }
        catch (Exception error) when (error is CryptographicException or JsonException or FormatException or ArgumentException)
        {
            return null;
        }
    }

    private static bool ValidWorkbookSave(WorkbookSaveRequest edit)
    {
        if (edit.IsolateInvalidFormulas)
            return false;
        return edit.Restore.ValueKind != JsonValueKind.Undefined
            ? edit.Edit is null && edit.Changes is null && edit.Dimensions is null
            : edit.Edit is { } authoring
                ? edit.Changes is null && edit.Dimensions is null && ValidEditKind(authoring.Kind) &&
                    authoring.Sheet is { Length: > 0 and <= 31 } && authoring.Range is { Length: <= 32 }
                : ValidWorkbookChanges(edit) ||
                    (edit.Changes is null or { Length: 0 }) && edit.Dimensions is { Length: > 0 };
    }

    private static bool ValidWorkbookPreview(WorkbookSaveRequest edit) => edit.Edit is null && edit.Dimensions is null &&
        edit.History.ValueKind == JsonValueKind.Undefined && edit.Restore.ValueKind == JsonValueKind.Undefined &&
        ValidWorkbookChanges(edit);

    private static bool ValidWorkbookChanges(WorkbookSaveRequest edit) =>
        edit.Changes is { Length: > 0 and <= MaxChanges } changes &&
        !Array.Exists(changes, change => change is null || change.Sheet is not { Length: > 0 and <= 31 } ||
            change.Address is not { Length: > 0 and <= 16 } || change.Value is not { Length: <= 32_767 });

    private static IResult WorkbookResponse(DocumentView view, BrowserSheet[] sheets, string? _, HistoryResponse history) =>
        Results.Json(new WorkbookDocumentResponse(view.Name, view.Version,
            view.MergeScope, view.PresenceScope, view.CanWrite, view.CanWrite,
            sheets.Select(BrowserWorkbookSheetResponse.Create), view.CsrfToken, history.Token, history.Reset,
            view.DraftScope), JsonSerializerOptions.Web);

    private sealed record WorkbookSaveRequest(string? Version, BrowserChange[]? Changes, BrowserWorkbookEdit? Edit,
        JsonElement History, JsonElement Restore, bool IsolateInvalidFormulas = false,
        [property: JsonConverter(typeof(WorkbookDimensionsConverter))] BrowserWorkbookDimension[]? Dimensions = null)
        : IHistorySaveRequest
    {
        HistoryMode IHistorySaveRequest.Mode => Edit is not null ? HistoryMode.Record : HistoryMode.Continue;
    }

    private sealed class WorkbookDimensionsConverter : JsonConverter<BrowserWorkbookDimension[]>
    {
        private const int MaxDimensions = 1_000;

        public override bool HandleNull => true;

        public override BrowserWorkbookDimension[] Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options)
        {
            using var document = JsonDocument.ParseValue(ref reader);
            var array = document.RootElement;
            if (array.ValueKind != JsonValueKind.Array || array.GetArrayLength() > MaxDimensions)
                throw new JsonException();

            var result = new BrowserWorkbookDimension[array.GetArrayLength()];
            var targets = new HashSet<(string Sheet, bool Row, int Index)>();
            var count = 0;
            foreach (var item in array.EnumerateArray())
            {
                if (item.ValueKind != JsonValueKind.Object || item.GetPropertyCount() != 4 ||
                    !item.TryGetProperty("sheet", out var sheet) || sheet.ValueKind != JsonValueKind.String ||
                    sheet.GetString() is not { Length: > 0 and <= 31 } name ||
                    !item.TryGetProperty("axis", out var axis) || axis.ValueKind != JsonValueKind.String ||
                    axis.GetString() is not ("row" or "column") ||
                    !item.TryGetProperty("index", out var index) || index.ValueKind != JsonValueKind.Number ||
                    !index.TryGetInt32(out var position) || !item.TryGetProperty("size", out var size))
                    throw new JsonException();

                var row = axis.ValueEquals("row");
                if (position < 1 || position > (row ? BrowserWorkbook.Grid.End.Row : BrowserWorkbook.Grid.End.Column) ||
                    !targets.Add((name, row, position)))
                    throw new JsonException();

                double? value = null;
                if (size.ValueKind != JsonValueKind.Null)
                {
                    if (size.ValueKind != JsonValueKind.Number || !size.TryGetDouble(out var number) ||
                        !double.IsFinite(number) || number <= 0 || number > (row ? 409 : 255))
                        throw new JsonException();
                    value = number;
                }
                result[count++] = new(name, row, position, value);
            }
            return result;
        }

        public override void Write(Utf8JsonWriter writer, BrowserWorkbookDimension[] value, JsonSerializerOptions options) =>
            throw new NotSupportedException();
    }

    private interface IHistorySaveRequest : ISaveRequest
    {
        JsonElement History { get; }
        JsonElement Restore { get; }
        HistoryMode Mode { get; }
    }

    private enum HistoryMode { Continue, Record }

    private readonly record struct HistoryResponse(string? Token, bool Reset);

    private sealed record SaveHistory(IDataProtector? Protector, Guid? ChainId, bool CanRestore, bool Reset)
    {
        internal HistoryResponse Complete(DocumentPackage saved, string version, ulong previousRevision, string previousVersion)
        {
            var token = ChainId is { } id
                ? Protector!.Protect(JsonSerializer.Serialize(new HistoryProof(id, saved.RevisionNumber,
                    version, previousRevision, previousVersion, CanRestore), SaveJson))
                : null;
            return new(token, Reset);
        }
    }

    private sealed record HistoryProof(Guid ChainId, ulong Revision, string Version, ulong PreviousRevision,
        string PreviousVersion, bool CanRestore);

    private sealed record WorkbookDocumentResponse(string Name, string Version, string? MergeScope, string? PresenceScope,
        bool CanWrite, bool CanEdit, IEnumerable<BrowserWorkbookSheetResponse> Sheets, string CsrfToken,
        [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? History,
        [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool HistoryReset,
        [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? DraftScope);
}
