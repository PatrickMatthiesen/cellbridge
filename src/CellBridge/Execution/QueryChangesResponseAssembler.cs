using CellBridge.FssHttpB;

namespace CellBridge.AspNetCore;

/// <summary>Combines independently shaped queries without changing their knowledge or publication order.</summary>
internal sealed class QueryChangesResponseAssembler(FsshttpbResponse response, long maxBytes,
    RequestHashOptions? hashOptions = null, ProtocolHashingOptions? hashing = null,
    QueryResponseSpool? spool = null)
{
    private readonly Dictionary<ExGuid, DataElement> _elements = new();
    private readonly HashSet<ExGuid> _saveIds = [];
    private readonly List<QueryBudget> _queryBudgets = [];
    private readonly Dictionary<ExGuid, DataElement> _projections = new();
    private readonly ProtocolHashingOptions _hashing = hashing ?? ProtocolHashingOptions.Default;

    private sealed record QueryBudget(HashSet<ExGuid> Ids, ulong Maximum);

    // This budget counts serialized data elements, as page selection does.
    // Mandatory save payloads must pass this same check before publication.
    // A cancelled save can also reach this check when recovering an accepted receipt.
    public bool CanAppend(DataElementPackage? package) =>
        TryCombine(package, true, CancellationToken.None, out _, out _, out _, out _);

    public void AppendSave(FsshttpbResponse save)
    {
        // Publication already committed. Preserve its acknowledgment even when the
        // caller cancelled during commit. The service observes cancellation next.
        if (!TryCombine(save.DataElementPackage, true, CancellationToken.None,
            out var proposed, out var projected, out var saveIds, out var error))
            throw new InvalidOperationException($"A published save response failed its preflight: {error}");
        CommitPackage(save.DataElementPackage, proposed, projected, saveIds);
        response.SubResponses.AddRange(save.SubResponses);
    }

    // Returns whether the admitted package may reference staged query bytes.
    public bool Append(FsshttpbResponse query, QueryChangesSubRequestData? controls = null,
        CancellationToken cancellationToken = default)
    {
        if (!TryCombine(query.DataElementPackage, false, cancellationToken,
            out var proposed, out var projected, out var saveIds, out var error))
        {
            Reject(query, error!);
            response.SubResponses.AddRange(query.SubResponses);
            return false;
        }
        CommitPackage(query.DataElementPackage, proposed, projected, saveIds);
        // Selection can finish an element beyond the client threshold, and
        // hashing can enlarge it. Freeze the admitted projected page's allowance
        // for later merges and save preflight. TryCombine enforces previous
        // allowances and the independent aggregate server limit first.
        if (query.DataElementPackage is { } package && controls?.MaxDataElements is > 0)
        {
            var ids = package.DataElements.Select(e => e.DataElementExtendedGuid).ToHashSet();
            _queryBudgets.Add(new(ids, Math.Max(controls.MaxDataElements.Value,
                checked((ulong)ids.Sum(id => Size(projected[id]))))));
        }
        response.SubResponses.AddRange(query.SubResponses);
        return query.DataElementPackage is { DataElements.Count: > 0 };
    }

    private bool TryCombine(DataElementPackage? package, bool save, CancellationToken ct,
        out Dictionary<ExGuid, DataElement> proposed, out Dictionary<ExGuid, DataElement> projected,
        out HashSet<ExGuid> saveIds, out string? error)
    {
        proposed = new Dictionary<ExGuid, DataElement>(_elements);
        projected = new();
        saveIds = new(_saveIds);
        error = null;
        foreach (var element in package?.DataElements ?? [])
        {
            if (save) saveIds.Add(element.DataElementExtendedGuid);
            if (proposed.TryGetValue(element.DataElementExtendedGuid, out var previous))
            {
                // A storage index is a transmission envelope. A PutChanges delta
                // and a later full query can describe the same accepted map.
                if (previous.DataElementType == DataElementType.StorageIndexDataElementData &&
                    element.DataElementType == previous.DataElementType)
                {
                    try
                    {
                        proposed[element.DataElementExtendedGuid] = CombineIndexes(previous, element,
                            generated: !saveIds.Contains(element.DataElementExtendedGuid), ct);
                    }
                    catch (InvalidDataException ex) { error = ex.Message; return false; }
                    continue;
                }
                if (previous.DataElementType != element.DataElementType ||
                    !PayloadEquals(previous, element, ct) ||
                    !previous.SerialNumber.IsNull && !element.SerialNumber.IsNull && !previous.SerialNumber.Equals(element.SerialNumber))
                {
                    error = "Response results contain conflicting immutable data-element identities.";
                    return false;
                }
                if (previous.SerialNumber.IsNull && !element.SerialNumber.IsNull)
                {
                    proposed[element.DataElementExtendedGuid] = element;
                }
            }
            else
            {
                proposed.Add(element.DataElementExtendedGuid, element);
            }
        }
        long proposedBytes = 0;
        try
        {
            foreach (var (id, element) in proposed)
            {
                ct.ThrowIfCancellationRequested();
                DataElement output;
                if (saveIds.Contains(id)) output = element;
                else if (_elements.TryGetValue(id, out var original) && ReferenceEquals(original, element) &&
                    _projections.TryGetValue(id, out var cached)) output = cached;
                else output = Project(element, ct);
                projected.Add(id, output);
                proposedBytes = checked(proposedBytes + Size(output));
            }
        }
        catch (Exception ex) when (ex is InvalidDataException or EndOfStreamException)
        {
            error = "The query contains an object group unsuitable for negotiated hashing.";
            return false;
        }
        if (proposedBytes > maxBytes)
        {
            error = "The combined response payload exceeds the server data-element budget.";
            return false;
        }
        var candidate = projected;
        foreach (var constraint in _queryBudgets)
        {
            ulong used = 0;
            foreach (var id in constraint.Ids)
            {
                ulong size = (ulong)Size(candidate[id]);
                if (size > constraint.Maximum - used)
                {
                    error = "The projected response exceeds an admitted QueryChanges page allowance.";
                    return false;
                }
                used += size;
            }
        }
        if (package is not null && spool?.CanRetainInline(projected.Values, ct) == false)
        {
            error = "The request exceeds the server inline data-element budget.";
            return false;
        }
        return true;
    }

    private bool PayloadEquals(DataElement left, DataElement right, CancellationToken ct) =>
        spool?.PayloadEquals(left, right, ct) ?? left.Data.AsSpan().SequenceEqual(right.Data);

    private DataElement Project(DataElement element, CancellationToken ct)
    {
        if (spool is null) return ObjectGroupWireHash.Project(element, hashOptions, _hashing);
        var source = _hashing.Enabled && hashOptions?.Requested == true &&
            element.DataElementType == DataElementType.ObjectGroupDataElementData
                ? spool.ReadForHash(element) : element;
        var payload = ObjectGroupWireHash.ProjectPayload(source, hashOptions, _hashing);
        ct.ThrowIfCancellationRequested();
        if (payload is null) return element;
        var result = new DataElement(element.DataElementType,
            new(element.DataElementExtendedGuid.Value, element.DataElementExtendedGuid.Guid),
            new(element.SerialNumber.Guid, element.SerialNumber.Value));
        if (hashOptions!.HashesInsteadOfData)
            result.Data = payload;
        else
            spool.PrependPayload(element, result, payload);
        return result;
    }

    private DataElement CombineIndexes(DataElement previous, DataElement next, bool generated, CancellationToken ct)
    {
        if (!previous.SerialNumber.IsNull && !next.SerialNumber.IsNull && !previous.SerialNumber.Equals(next.SerialNumber))
            throw new InvalidDataException("Response results contain conflicting storage-index serials.");
        // Generated indexes already use the canonical mapping encoding.
        if (generated && PayloadEquals(previous, next, ct))
            return previous.SerialNumber.IsNull && !next.SerialNumber.IsNull ? next : previous;
        var mappings = StorageIndexPatch.Read(spool?.Materialize(previous) ?? previous)
            .ToDictionary(mapping => (mapping.Type, mapping.Revision, mapping.Cell));
        foreach (var mapping in StorageIndexPatch.Read(spool?.Materialize(next) ?? next))
        {
            var key = (mapping.Type, mapping.Revision, mapping.Cell);
            if (mappings.TryGetValue(key, out var existing) &&
                (!existing.Target.Equals(mapping.Target) || !existing.Serial.Equals(mapping.Serial)))
                throw new InvalidDataException("Response results contain conflicting storage-index mapping values.");
            mappings[key] = mapping;
        }
        return new(previous.DataElementType, previous.DataElementExtendedGuid,
            previous.SerialNumber.IsNull ? next.SerialNumber : previous.SerialNumber)
        { Data = StorageIndexPatch.Serialize(mappings.Values) };
    }

    private void CommitPackage(DataElementPackage? package, Dictionary<ExGuid, DataElement> proposed,
        Dictionary<ExGuid, DataElement> projected, HashSet<ExGuid> saveIds)
    {
        if (package is not null)
        {
            response.DataElementPackage ??= new();
            response.DataElementPackage.DataElements.Clear();
            response.DataElementPackage.DataElements.AddRange(projected.Values);
            _elements.Clear();
            foreach (var pair in proposed) _elements.Add(pair.Key, pair.Value);
            _projections.Clear();
            foreach (var pair in projected) _projections.Add(pair.Key, pair.Value);
            _saveIds.Clear();
            _saveIds.UnionWith(saveIds);
        }
    }

    // Admission has always counted Current framing, independently of the final
    // response profile. Measure the same bytes without copying every payload.
    private long Size(DataElement element) => spool is null ? element.GetSerializedLength()
        : element.GetSerializedLength(FsshttpbSerializationProfile.Current, spool.PayloadLength(element));

    private static void Reject(FsshttpbResponse query, string message)
    {
        query.DataElementPackage = null;
        foreach (var subResponse in query.SubResponses.Where(s => s.RequestType == RequestTypes.QueryChanges && !s.Status))
        {
            subResponse.Status = true;
            subResponse.Data = null;
            subResponse.Error = new ResponseError(ErrorType.Cell,
                (ulong)CellErrorCode.RequestNotSupported, message);
        }
    }
}
