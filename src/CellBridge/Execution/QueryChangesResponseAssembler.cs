using CellBridge.FssHttpB;

namespace CellBridge.AspNetCore;

/// <summary>Combines independently shaped queries without changing their knowledge or publication order.</summary>
internal sealed class QueryChangesResponseAssembler(FsshttpbResponse response, long maxBytes,
    RequestHashOptions? hashOptions = null, ProtocolHashingOptions? hashing = null,
    QueryResponseSpool? spool = null)
{
    private const string InvalidHashInput = "The query contains an object group unsuitable for negotiated hashing.";

    private readonly Dictionary<ExGuid, (int Index, Projection Element)> _elements = new();
    private readonly Dictionary<ExGuid, List<QueryBudget>> _budgetsByElement = new();
    private readonly ProtocolHashingOptions _hashing = hashing ?? ProtocolHashingOptions.Default;
    private readonly QueryResponseSpool.InlineBudget? _inline = spool?.CreateInlineBudget();
    private long _projectedBytes;

    private readonly record struct Projection(DataElement Original, DataElement Output, long Size, bool IsSaved);

    private sealed class QueryBudget(ulong maximum, long used)
    {
        public ulong Maximum { get; } = maximum;
        public long Used { get; set; } = used;
    }

    private sealed record PackageChanges(List<Projection> Elements, long ProjectedBytes, long PageBytes,
        Dictionary<QueryBudget, long>? BudgetDeltas, Dictionary<byte[], long>? InlineDeltas, long InlineBytes);

    private readonly record struct Admission(PackageChanges? Changes, string? Error = null);

    // This budget counts serialized data elements, as page selection does.
    // Mandatory save payloads must pass this same check before publication.
    // A cancelled save can also reach this check when recovering an accepted receipt.
    public bool CanAppend(DataElementPackage? package) => TryCombine(package, save: true, CancellationToken.None).Error is null;

    public void AppendSave(FsshttpbResponse save)
    {
        // Publication already committed. Preserve its acknowledgment even when the
        // caller cancelled during commit. The service observes cancellation next.
        var admission = TryCombine(save.DataElementPackage, save: true, CancellationToken.None);
        if (admission.Error is { } error)
            throw new InvalidOperationException($"A published save response failed its preflight: {error}");
        if (admission.Changes is { } changes) CommitPackage(changes);
        else if (save.DataElementPackage is not null) response.DataElementPackage ??= new();
        response.SubResponses.AddRange(save.SubResponses);
    }

    public bool Append(FsshttpbResponse query, QueryChangesSubRequestData? controls = null,
        CancellationToken cancellationToken = default) =>
        AppendQuery(query, controls, TryCombine(query.DataElementPackage, save: false, cancellationToken));

    // Returns whether the admitted package may reference staged query bytes.
    public async ValueTask<bool> AppendAsync(FsshttpbResponse query, QueryChangesSubRequestData? controls = null,
        CancellationToken cancellationToken = default) =>
        AppendQuery(query, controls, await TryCombineAsync(query.DataElementPackage, cancellationToken));

    private bool AppendQuery(FsshttpbResponse query, QueryChangesSubRequestData? controls, Admission admission)
    {
        if (admission.Error is { } error) Reject(query, error);
        else if (admission.Changes is { } changes)
        {
            CommitPackage(changes);
            // Selection can finish an element beyond the threshold, and hashing
            // can enlarge it. Freeze the admitted page's allowance for later
            // merges and save preflight.
            if (controls?.MaxDataElements is > 0)
            {
                var budget = new QueryBudget(Math.Max(controls.MaxDataElements.Value, checked((ulong)changes.PageBytes)),
                    changes.PageBytes);
                foreach (var element in changes.Elements)
                {
                    var id = element.Original.DataElementExtendedGuid;
                    if (!_budgetsByElement.TryGetValue(id, out var constraints))
                        _budgetsByElement.Add(id, constraints = []);
                    constraints.Add(budget);
                }
            }
        }
        else if (query.DataElementPackage is not null)
        {
            response.DataElementPackage ??= new();
        }
        response.SubResponses.AddRange(query.SubResponses);
        return admission.Changes is not null;
    }

    private Admission TryCombine(DataElementPackage? package, bool save, CancellationToken ct)
    {
        if (package is not { DataElements.Count: > 0 }) return default;
        if (MergeElements(package, save, ct, out var error) is not { } proposed) return new(null, error);

        var projected = new List<Projection>(proposed.Count);
        try
        {
            foreach (var element in proposed.Values)
            {
                ct.ThrowIfCancellationRequested();
                var output = ReuseProjection(element, save, out bool isSaved) ?? Project(element, ct);
                projected.Add(new(element, output, Size(output), isSaved));
            }
        }
        catch (Exception ex) when (ex is InvalidDataException or EndOfStreamException)
        {
            return new(null, InvalidHashInput);
        }
        return Validate(projected, ct);
    }

    private async ValueTask<Admission> TryCombineAsync(DataElementPackage? package, CancellationToken ct)
    {
        if (package is not { DataElements.Count: > 0 }) return default;
        if (MergeElements(package, save: false, ct, out var error) is not { } proposed) return new(null, error);

        var projected = new List<Projection>(proposed.Count);
        try
        {
            foreach (var element in proposed.Values)
            {
                ct.ThrowIfCancellationRequested();
                var output = ReuseProjection(element, save: false, out bool isSaved) ?? await ProjectAsync(element, ct);
                projected.Add(new(element, output, Size(output), isSaved));
            }
        }
        catch (Exception ex) when (ex is InvalidDataException or EndOfStreamException)
        {
            return new(null, InvalidHashInput);
        }
        return Validate(projected, ct);
    }

    private Dictionary<ExGuid, DataElement>? MergeElements(DataElementPackage package, bool save, CancellationToken ct,
        out string? error)
    {
        error = null;
        var proposed = new Dictionary<ExGuid, DataElement>(package.DataElements.Count);
        foreach (var element in package.DataElements)
        {
            var id = element.DataElementExtendedGuid;
            var current = _elements.GetValueOrDefault(id).Element;
            if (!proposed.TryGetValue(id, out var previous)) previous = current.Original;
            if (previous is null)
            {
                proposed.Add(id, element);
                continue;
            }

            // A storage index is a transmission envelope. A PutChanges delta
            // and a later full query can describe the same accepted map.
            if (previous.DataElementType == DataElementType.StorageIndexDataElementData &&
                element.DataElementType == previous.DataElementType)
            {
                try { proposed[id] = CombineIndexes(previous, element, generated: !save && !current.IsSaved, ct); }
                catch (InvalidDataException ex) { error = ex.Message; return null; }
                continue;
            }
            if (previous.DataElementType != element.DataElementType ||
                !PayloadEquals(previous, element, ct) ||
                !previous.SerialNumber.IsNull && !element.SerialNumber.IsNull && !previous.SerialNumber.Equals(element.SerialNumber))
            {
                error = "Response results contain conflicting immutable data-element identities.";
                return null;
            }
            proposed[id] = previous.SerialNumber.IsNull && !element.SerialNumber.IsNull ? element : previous;
        }
        return proposed;
    }

    private DataElement? ReuseProjection(DataElement element, bool save, out bool isSaved)
    {
        var current = _elements.GetValueOrDefault(element.DataElementExtendedGuid).Element;
        isSaved = save || current.IsSaved;
        if (isSaved) return element;
        return ReferenceEquals(current.Original, element) ? current.Output : null;
    }

    private Admission Validate(List<Projection> projected, CancellationToken ct)
    {
        long deltaBytes = 0;
        long pageBytes = 0;
        Dictionary<QueryBudget, long>? budgetDeltas = null;
        foreach (var element in projected)
        {
            ct.ThrowIfCancellationRequested();
            var id = element.Original.DataElementExtendedGuid;
            long delta = element.Size - _elements.GetValueOrDefault(id).Element.Size;
            deltaBytes = checked(deltaBytes + delta);
            pageBytes = checked(pageBytes + element.Size);
            if (delta == 0 || !_budgetsByElement.TryGetValue(id, out var budgets)) continue;
            budgetDeltas ??= new();
            foreach (var budget in budgets)
                budgetDeltas[budget] = checked(budgetDeltas.GetValueOrDefault(budget) + delta);
        }
        long projectedBytes = checked(_projectedBytes + deltaBytes);
        if (projectedBytes > maxBytes)
            return new(null, "The combined response payload exceeds the server data-element budget.");

        if (budgetDeltas is not null)
        {
            foreach (var (budget, delta) in budgetDeltas)
            {
                // Both the old and new page usage are bounded by the aggregate
                // long-sized budget. The client allowance itself can be ulong.MaxValue.
                if (checked((ulong)(budget.Used + delta)) > budget.Maximum)
                    return new(null, "The projected response exceeds an admitted QueryChanges page allowance.");
            }
        }

        Dictionary<byte[], long>? inlineDeltas = null;
        long inlineBytes = 0;
        if (_inline is not null)
        {
            foreach (var element in projected)
            {
                ct.ThrowIfCancellationRequested();
                var previous = _elements.GetValueOrDefault(element.Original.DataElementExtendedGuid).Element.Output;
                _inline.TrackChange(previous, element.Output, ref inlineDeltas);
            }
            if (inlineDeltas is not null && !_inline.CanRetainInline(inlineDeltas, ct, out inlineBytes))
                return new(null, "The request exceeds the server inline data-element budget.");
        }
        return new(new(projected, projectedBytes, pageBytes, budgetDeltas, inlineDeltas, inlineBytes));
    }

    private bool PayloadEquals(DataElement left, DataElement right, CancellationToken ct) =>
        spool?.PayloadEquals(left, right, ct) ?? left.Data.AsSpan().SequenceEqual(right.Data);

    private DataElement Project(DataElement element, CancellationToken ct)
    {
        if (spool is null) return ObjectGroupWireHash.Project(element, hashOptions, _hashing);
        var source = NeedsHashInput(element) ? spool.ReadForHash(element) : element;
        return ProjectSpoolPayload(element, source, ct);
    }

    private async ValueTask<DataElement> ProjectAsync(DataElement element, CancellationToken ct)
    {
        if (spool is null) return ObjectGroupWireHash.Project(element, hashOptions, _hashing);
        var source = NeedsHashInput(element) ? await spool.ReadForHashAsync(element, ct) : element;
        return ProjectSpoolPayload(element, source, ct);
    }

    private bool NeedsHashInput(DataElement element) => _hashing.Enabled && hashOptions?.Requested == true &&
        element.DataElementType == DataElementType.ObjectGroupDataElementData;

    private DataElement ProjectSpoolPayload(DataElement element, DataElement source, CancellationToken ct)
    {
        var payload = ObjectGroupWireHash.ProjectPayload(source, hashOptions, _hashing);
        ct.ThrowIfCancellationRequested();
        if (payload is null) return element;
        var result = new DataElement(element.DataElementType,
            new(element.DataElementExtendedGuid.Value, element.DataElementExtendedGuid.Guid),
            new(element.SerialNumber.Guid, element.SerialNumber.Value));
        if (hashOptions!.HashesInsteadOfData)
            result.Data = payload;
        else
            spool!.PrependPayload(element, result, payload);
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

    private void CommitPackage(PackageChanges changes)
    {
        var output = (response.DataElementPackage ??= new()).DataElements;
        foreach (var element in changes.Elements)
        {
            var id = element.Original.DataElementExtendedGuid;
            if (_elements.TryGetValue(id, out var current))
            {
                _elements[id] = (current.Index, element);
                if (!ReferenceEquals(current.Element.Output, element.Output))
                    output[current.Index] = element.Output;
            }
            else
            {
                _elements.Add(id, (output.Count, element));
                output.Add(element.Output);
            }
        }
        _projectedBytes = changes.ProjectedBytes;
        if (changes.BudgetDeltas is { } budgetDeltas)
            foreach (var (budget, delta) in budgetDeltas) budget.Used = checked(budget.Used + delta);
        if (changes.InlineDeltas is { } inlineDeltas)
            _inline!.Commit(inlineDeltas, changes.InlineBytes);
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
