using CellBridge.FssHttpB;

namespace CellBridge.AspNetCore;

internal sealed record FileQuerySelection(HashSet<ExGuid> PayloadIds, QueryChangesSubResponseData Data,
    string? Error = null);

internal static class FileQueryResponseBuilder
{
    public static bool SupportsControls(QueryChangesSubRequestData? request) =>
        request is null || (!request.HasUnsupportedQueryControls && request.Waterline is null &&
            request.StorageManifestRoot is null);

    public static bool Supports(QueryChangesSubRequestData? request, CellId cell) =>
        SupportsControls(request) && (!IsScoped(request) || cell.Equals(request!.CellId));

    public static bool IsScoped(QueryChangesSubRequestData? request) => request?.CellId is { } cell &&
        !(cell.LongId.IsNull && cell.ShortId.IsNull);

    public static bool Supports(QueryChangesSubRequestData? request, IReadOnlyCollection<CellId> cells) =>
        SupportsControls(request) && (!IsScoped(request) || cells.Contains(request!.CellId!));

    public static FileQuerySelection Select(IEnumerable<DataElement> elements, ExGuid index,
        CellId cell, ulong sequence, QueryChangesSubRequestData? request,
        IReadOnlyDictionary<ExGuid, IReadOnlyList<SerialNumber>>? mappingSerials = null,
        IReadOnlySet<ExGuid>? scope = null, ExGuid? cellStorageId = null,
        IReadOnlyDictionary<ExGuid, long>? payloadLengths = null, bool includeKnownIndex = false)
    {
        var metadata = elements as IReadOnlyList<DataElement> ?? elements.ToArray();
        bool includeManifest = request is null || request.IncludeStorageManifest;
        bool includeCell = request is null || request.IncludeCellChanges;
        bool Visible(DataElement e) =>
            (includeManifest || e.DataElementType != DataElementType.StorageManifestDataElementData) &&
            (includeCell || e.DataElementType != DataElementType.CellManifestDataElementData);

        IReadOnlyList<DataElement> scoped = scope is null ? metadata : Filter(metadata, e => scope.Contains(e.DataElementExtendedGuid));
        IReadOnlyList<DataElement> visible = includeManifest && includeCell ? scoped : Filter(scoped, Visible);
        var knowledge = request?.Knowledge is { RequiresFullResponse: false } supported ? supported : null;
        HashSet<SerialNumber>? ambiguous = knowledge is not null ? FindAmbiguousSerials(metadata, mappingSerials) : null;

        HashSet<ExGuid>? unknownIds = null;
        bool hasKnownIndex = false;
        if (knowledge is not null)
        {
            unknownIds = new HashSet<ExGuid>();
            for (int i = 0; i < visible.Count; i++)
            {
                var e = visible[i];
                if (IsUnknown(e, knowledge, ambiguous, mappingSerials))
                    unknownIds.Add(e.DataElementExtendedGuid);
                else if (includeKnownIndex && e.DataElementType == DataElementType.StorageIndexDataElementData &&
                    e.DataElementExtendedGuid.Equals(index))
                    hasKnownIndex = true;
            }
        }

        bool anyUnknown = unknownIds is null ? visible.Count > 0 : unknownIds.Count > 0;
        bool round = request?.RoundKnowledgeToWholeCellChanges == true && anyUnknown;
        var selected = knowledge is null || round ? ToIdSet(visible) : unknownIds!;
        IReadOnlyList<DataElement> advertised = request?.IncludeFilteredOutDataElementsInKnowledge == true ? scoped : visible;
        bool partial = false;
        string? error = null;
        if (request?.MaxDataElements is > 0 and var maximum && selected.Count > 0)
        {
            var candidates = visible.Where(e => selected.Contains(e.DataElementExtendedGuid))
                .OrderBy(e => e.DataElementExtendedGuid.Equals(index))
                .ThenBy(e => e.DataElementExtendedGuid.Guid).ThenBy(e => e.DataElementExtendedGuid.Value).ToArray();
            ulong Size(DataElement element) => checked((ulong)(element.GetSerializedLength() +
                (element.Data is null ? payloadLengths?.GetValueOrDefault(element.DataElementExtendedGuid) ?? 0 : 0)));
            ulong used = 0;
            var page = new HashSet<ExGuid>();
            foreach (var element in candidates)
            {
                // Maximum Data Elements starts partial delivery at a byte
                // threshold. Finish the complete element that crosses it,
                // including when the first element is larger than the value.
                // The independent server response limit still applies.
                if (used >= maximum) break;
                page.Add(element.DataElementExtendedGuid);
                used = checked(used + Size(element));
            }
            partial = page.Count < selected.Count;
            if (partial)
            {
                if (knowledge is null)
                    ambiguous = FindAmbiguousSerials(metadata, mappingSerials);
                // Rounding would request the same complete cell on every follow-up.
                // Aliased/null serials cannot identify which individual payloads a
                // client already received. Do not emit a page that cannot progress.
                if (round || request.Knowledge?.RequiresFullResponse == true ||
                    candidates.Any(e => e.SerialNumber.IsNull || (ambiguous is not null && ambiguous.Contains(e.SerialNumber))))
                    error = "This query cannot continue within its byte budget using unambiguous element knowledge.";
                else
                {
                    selected = page;
                    // Preserve already held knowledge, and advance only for this
                    // page. Filtered-out elements follow the explicit request flag.
                    advertised = Filter(advertised, e => !Visible(e) ||
                        (unknownIds is not null && !unknownIds.Contains(e.DataElementExtendedGuid)) ||
                        page.Contains(e.DataElementExtendedGuid));
                }
            }
        }
        // Protocol 14 Office resolves this index inside an unchanged response package.
        if (!partial && selected.Count == 0 && hasKnownIndex && !index.IsNull)
            selected.Add(index);
        // A reduced filter scope does not establish complete waterline possession.
        ulong waterline = !partial && scope is null && advertised.Count == metadata.Count ? sequence : 0;
        cellStorageId ??= cell.ShortId;
        return new(selected, new QueryChangesSubResponseData
        {
            // Publish the root mapping after the referenced elements. Partial
            // pages cache immutable elements without announcing a complete root.
            StorageIndexExtendedGuid = partial ? ExGuid.Null : index,
            CellKnowledgeCellGuid = cell.LongId.Guid,
            PartialResult = partial,
            CellKnowledgeTo = partial ? 0 : sequence,
            WaterlineCellStorageExtendedGuid = cellStorageId,
            Waterline = waterline,
            KnowledgeBytes = BinaryKnowledgeBuilder.FromElements(advertised, cellStorageId, waterline,
                mappingSerials: CollectMappingSerials(advertised, mappingSerials)),
        }, error);
    }

    private static List<DataElement> Filter(IReadOnlyList<DataElement> source, Func<DataElement, bool> predicate)
    {
        var result = new List<DataElement>(source.Count);
        for (int i = 0; i < source.Count; i++)
            if (predicate(source[i])) result.Add(source[i]);
        return result;
    }

    private static HashSet<ExGuid> ToIdSet(IReadOnlyList<DataElement> elements)
    {
        var ids = new HashSet<ExGuid>(elements.Count);
        for (int i = 0; i < elements.Count; i++)
            ids.Add(elements[i].DataElementExtendedGuid);
        return ids;
    }

    private static bool IsUnknown(DataElement e, ClientKnowledge knowledge, HashSet<SerialNumber>? ambiguous,
        IReadOnlyDictionary<ExGuid, IReadOnlyList<SerialNumber>>? mappingSerials)
    {
        if (e.SerialNumber.IsNull || (ambiguous is not null && ambiguous.Contains(e.SerialNumber)) ||
            !knowledge.Contains(e.SerialNumber))
            return true;
        if (mappingSerials is not null && mappingSerials.TryGetValue(e.DataElementExtendedGuid, out var serials))
        {
            for (int i = 0; i < serials.Count; i++)
                if (!knowledge.Contains(serials[i])) return true;
        }
        return false;
    }

    private static HashSet<SerialNumber>? FindAmbiguousSerials(IReadOnlyList<DataElement> metadata,
        IReadOnlyDictionary<ExGuid, IReadOnlyList<SerialNumber>>? mappingSerials)
    {
        // Client graphs can alias DE serials to each other or to mappings.
        // Those serials cannot prove possession of an individual payload.
        var owners = new Dictionary<SerialNumber, ExGuid>(metadata.Count);
        HashSet<SerialNumber>? ambiguous = null;
        for (int i = 0; i < metadata.Count; i++)
        {
            var e = metadata[i];
            if (e.SerialNumber.IsNull) continue;
            if (!owners.TryGetValue(e.SerialNumber, out var owner))
                owners.Add(e.SerialNumber, e.DataElementExtendedGuid);
            else if (!owner.Equals(e.DataElementExtendedGuid))
                (ambiguous ??= []).Add(e.SerialNumber);
        }
        if (mappingSerials is { Count: > 0 })
        {
            foreach (var serials in mappingSerials.Values)
            {
                for (int i = 0; i < serials.Count; i++)
                {
                    var serial = serials[i];
                    if (!serial.IsNull && owners.ContainsKey(serial))
                        (ambiguous ??= []).Add(serial);
                }
            }
        }
        return ambiguous;
    }

    private static IReadOnlyList<SerialNumber> CollectMappingSerials(IReadOnlyList<DataElement> advertised,
        IReadOnlyDictionary<ExGuid, IReadOnlyList<SerialNumber>>? mappingSerials)
    {
        if (mappingSerials is null || mappingSerials.Count == 0) return [];
        IReadOnlyList<SerialNumber>? single = null;
        List<SerialNumber>? combined = null;
        for (int i = 0; i < advertised.Count; i++)
        {
            if (!mappingSerials.TryGetValue(advertised[i].DataElementExtendedGuid, out var serials) || serials.Count == 0)
                continue;
            if (single is null && combined is null) single = serials;
            else
            {
                combined ??= [.. single!];
                combined.AddRange(serials);
            }
        }
        return combined ?? single ?? [];
    }

    public static FsshttpbResponse Build(ulong requestId, FileQuerySelection selection,
        IEnumerable<DataElement> payloads, QueryChangesSubRequestData? request)
    {
        if (selection.Error is { } error) return Unsupported(requestId, error);
        var package = new DataElementPackage();
        package.DataElements.AddRange(payloads);
        var response = new FsshttpbResponse
        {
            DataElementPackage = package,
            SubResponses = { new FsshttpbSubResponse { RequestId = requestId,
                RequestType = RequestTypes.QueryChanges, Data = selection.Data } },
        };
        QueryChangesResponseShaper.Apply(response, request);
        return response;
    }

    public static FsshttpbResponse Unsupported(ulong id, string message = "This query scope, filter or version is unsupported.") => new()
    {
        SubResponses = { new FsshttpbSubResponse { RequestId = id, RequestType = RequestTypes.QueryChanges,
            Status = true, Error = new ResponseError(ErrorType.Cell,
                (ulong)CellErrorCode.RequestNotSupported, message) } },
    };
}
