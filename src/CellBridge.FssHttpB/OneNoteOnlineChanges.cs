using System.Security.Cryptography;

namespace CellBridge.FssHttpB;

/// <summary>The Put Changes mapping expectations or rooting requirements were not met.</summary>
public sealed class OneNoteOnlineCoherencyException : IOException
{
    internal OneNoteOnlineCoherencyException(string message) : base(message) { }
}

/// <summary>Validates and applies complete MS-FSSHTTPB Put Changes for MS-ONESTORE.</summary>
public static partial class OneNoteOnlineChanges
{
    private const byte ImplyNullExpected = 0x01;
    // Favor Coherency Failure, Abort Remaining, Multi-Request Put Hint and Return Complete Knowledge.
    // The hint does not make an otherwise complete Put partial.
    private const byte SupportedFlags = ImplyNullExpected | 0x78;
    private const ushort CheckForIdReuse = 0x04;
    private const ushort RequireStorageMappingsRooted = 0x20;
    private const ushort DefinedAdditionalFlags = 0x3F;

    /// <summary>
    /// Produces a validated candidate without changing the current snapshot.
    /// The caller validates locks and publishes against the same current snapshot atomically.
    /// </summary>
    /// <exception cref="OneNoteOnlineCoherencyException">A mapping expectation or rooting check failed.</exception>
    /// <exception cref="InvalidDataException">Malformed data, conflicting identities or exceeded graph limits.</exception>
    /// <exception cref="NotSupportedException">Unsupported upload or OneNote graph representation.</exception>
    public static GenericPartitionGraphSnapshot Apply(GenericPartitionGraphSnapshot current, PutChangesSubRequestData put,
        IEnumerable<DataElement> elements)
    {
        ArgumentNullException.ThrowIfNull(current);
        return ApplyStore(ReadStore(current), put, elements).Graph;
    }

    internal static OneNoteOnlineStore ApplyStore(OneNoteOnlineStore before, PutChangesSubRequestData put,
        IEnumerable<DataElement> elements)
    {
        ArgumentNullException.ThrowIfNull(before);
        ArgumentNullException.ThrowIfNull(put);
        ArgumentNullException.ThrowIfNull(elements);

        ValidatePutFields(put);

        var current = before.Graph;
        var deferred = current.DeferredBlobs;
        var stored = new Dictionary<ExGuid, DataElement>(current.OwnedElements.Count);
        foreach (var element in current.OwnedElements)
            stored.Add(element.DataElementExtendedGuid, element);
        var uploaded = ReadUpload(elements, current.Limits);
        if (!uploaded.TryGetValue(put.StorageIndex, out var proposedIndex) ||
            !put.ExpectedStorageIndex.IsNull && !uploaded.ContainsKey(put.ExpectedStorageIndex))
            throw new InvalidDataException("A referenced OneNote storage index is missing from the upload.");

        var actual = ReadIndex(stored[current.StorageIndex], current.Limits);
        var updates = ReadIndex(proposedIndex, current.Limits);
        var expected = put.ExpectedStorageIndex.IsNull ? [] : ReadIndex(uploaded[put.ExpectedStorageIndex], current.Limits);
        var actualByKey = actual.ToDictionary(Key);
        var expectedAliases = new HashSet<ExGuid>();
        if (expected.Count != 0)
        {
            expected = expected.Select(expectation =>
            {
                if (expectation.Cell is null || expectation.Target.IsNull ||
                    !actualByKey.TryGetValue(Key(expectation), out var prior) || prior.Target.IsNull ||
                    prior.Target.Equals(expectation.Target) || !uploaded.TryGetValue(expectation.Target, out var alias) ||
                    alias.DataElementType != DataElementType.CellManifestDataElementData)
                    return expectation;

                // OneNote can send an expected cell manifest under a fresh
                // envelope ID. Match its complete, parsed revision identity.
                var revision = ReadRecords(() => IndexedGraphRecords.ReadCellRevision(alias),
                    "Invalid expected OneNote cell manifest.");
                if (!revision.Equals(current.GetCurrentRevision(expectation.Cell))) return expectation;
                expectedAliases.Add(expectation.Target);
                return expectation with { Target = prior.Target };
            }).ToArray();
        }
        if (!StorageIndexPatch.IsCoherent(actual, updates, expected, (put.Flags & ImplyNullExpected) != 0))
            throw new OneNoteOnlineCoherencyException("An affected OneNote storage mapping is no longer coherent.");

        // A revision ID identifies an immutable revision, including when it is a
        // historical base. Updating a cell head must not repoint that identity.
        foreach (var update in updates)
            if (update.Revision is not null && actualByKey.TryGetValue(Key(update), out var prior) &&
                !prior.Target.IsNull && !prior.Target.Equals(update.Target))
                throw new InvalidDataException("An existing OneNote revision mapping cannot be replaced or removed.");

        var rooted = (put.AdditionalFlagsBits & RequireStorageMappingsRooted) != 0;
        if (rooted)
        {
            ValidateRooted(before, expected, actualByKey, allowTombstones: false);
        }

        // Index envelopes are immutable too. The expected index only supplies
        // conditions, so its serials never contribute to the committed knowledge.
        var added = new List<DataElement>();
        var updateTargets = updates.Select(update => update.Target).ToHashSet();
        foreach (var element in uploaded.Values)
        {
            var id = element.DataElementExtendedGuid;
            if (stored.TryGetValue(id, out var old) && !SamePayload(old, element, deferred))
                throw new InvalidDataException("A OneNote data-element identifier was reused for different content.");
            if (element.DataElementType == DataElementType.StorageIndexDataElementData &&
                !id.Equals(put.StorageIndex) && !id.Equals(put.ExpectedStorageIndex))
                throw new NotSupportedException("An unselected OneNote upload index is unsupported.");
            if (old is null && (id.Equals(put.StorageIndex) || !id.Equals(put.ExpectedStorageIndex)) &&
                (!expectedAliases.Contains(id) || updateTargets.Contains(id)))
                added.Add(element);
        }

        if (added.Count == 0 && updates.All(update =>
            actualByKey.TryGetValue(Key(update), out var prior) && prior.Target.Equals(update.Target) &&
            (update.Serial.IsNull || prior.Serial.Equals(update.Serial))))
        {
            if (rooted) ValidateRooted(before, updates, actualByKey, allowTombstones: true);
            return before;
        }

        var (candidate, applied) = MergeGraph(stored, deferred, added, actualByKey, updates, current.Limits, current.StorageIndex);
        var after = ReadStore(candidate);
        if (before.Kind != after.Kind || before.Header.FileId != after.Header.FileId ||
            before.Header.AncestorFileId != after.Header.AncestorFileId)
            throw new InvalidDataException("A OneNote Put Changes cannot change the file identity or kind.");
        if (after.PendingCells.Count != 0)
        {
            var deleted = actual.Concat(applied).Where(mapping => mapping.Cell is not null).Select(mapping => mapping.Cell).ToHashSet();
            if (after.PendingCells.Any(deleted.Contains))
                throw new InvalidDataException("A mapped OneNote cell cannot become an unresolved reference.");
        }

        if (rooted)
            ValidateRooted(after, applied, actualByKey, allowTombstones: true);
        var required = candidate.RequiredElements.ToHashSet();
        if (added.Any(element => !element.DataElementExtendedGuid.Equals(put.StorageIndex) &&
            !required.Contains(element.DataElementExtendedGuid)))
            throw new InvalidDataException("The OneNote upload contains an unreferenced data element.");
        return after;
    }

    private static void ValidatePutFields(PutChangesSubRequestData put)
    {
        if ((put.Flags & ~SupportedFlags) != 0 ||
            (put.AdditionalFlagsBits & DefinedAdditionalFlags & ~(CheckForIdReuse | RequireStorageMappingsRooted)) != 0)
            throw new NotSupportedException("Unsupported OneNote Put Changes flags.");
        if (put.StorageIndex is null || put.StorageIndex.IsNull || put.ExpectedStorageIndex is null ||
            put.AdditionalFlagsTrailingBytes is null ||
            (!put.HasAdditionalFlags && (put.AdditionalFlagsBits != 0 || put.AdditionalFlagsTrailingBytes.Length != 0)))
            throw new InvalidDataException("Invalid OneNote Put Changes fields.");
        if (put.HasAdditionalFlags && put.AdditionalFlagsTrailingBytes.Length != 0)
        {
            var reserved = new BinaryReaderEx(put.AdditionalFlagsTrailingBytes);
            _ = ReadRecords(() => Compact64bitInt.ReadValue(reserved), "Invalid OneNote Put Changes additional flags.");
            if (reserved.Remaining != 0)
                throw new InvalidDataException("Invalid OneNote Put Changes additional flags.");
        }
    }

    private static (GenericPartitionGraphSnapshot Snapshot, StorageIndexMapping[] Applied) MergeGraph(
        Dictionary<ExGuid, DataElement> stored,
        IReadOnlyDictionary<ExGuid, GenericPartitionGraphSnapshot.DeferredBlobInfo>? deferred,
        List<DataElement> added,
        Dictionary<(StreamObjectTypeHeaderStart, ExGuid?, CellId?), StorageIndexMapping> actual,
        IReadOnlyList<StorageIndexMapping> updates, GenericGraphLimits limits, ExGuid? currentIndex = null)
    {
        var claims = new Dictionary<SerialNumber, (ExGuid? Element, StorageIndexMapping? Mapping)>();
        foreach (var element in stored.Values)
        {
            Claim(element.SerialNumber, element.DataElementExtendedGuid, null);
            if (element.DataElementType != DataElementType.StorageIndexDataElementData) continue;
            IEnumerable<StorageIndexMapping> mappings = element.DataElementExtendedGuid.Equals(currentIndex)
                ? actual.Values : ReadIndex(element, limits);
            foreach (var mapping in mappings) Claim(mapping.Serial, null, mapping);
        }
        foreach (var update in updates) Claim(update.Serial, null, update);
        foreach (var element in added) Claim(element.SerialNumber, element.DataElementExtendedGuid, null);

        // One new namespace yields a compact Knowledge range for records with
        // null serials, without renumbering existing records or client claims.
        var indexId = new ExGuid(1, Guid.NewGuid());
        ulong serialValue = 0;
        SerialNumber NextSerial() => new(indexId.Guid, ++serialValue);
        foreach (var element in added)
            stored.Add(element.DataElementExtendedGuid, element.SerialNumber.IsNull
                ? new(element.DataElementType, element.DataElementExtendedGuid, NextSerial()) { Data = element.Data }
                : element);
        var applied = updates.Select(update => update.Serial.IsNull
            ? update with { Serial = actual.TryGetValue(Key(update), out var prior) &&
                prior.Target.Equals(update.Target) ? prior.Serial : NextSerial() }
            : update).ToArray();
        var mergedIndex = new DataElement(DataElementType.StorageIndexDataElementData, indexId, NextSerial())
        {
            Data = StorageIndexPatch.Merge(actual.Values.ToArray(), applied),
        };
        var loadedElements = deferred is { Count: > 0 }
            ? stored.Values.Where(e => !deferred.ContainsKey(e.DataElementExtendedGuid)).Append(mergedIndex)
            : stored.Values.Append(mergedIndex);
        var candidate = ReadRecords(() => GenericPartitionGraphSnapshot.CreateOnlineOwned(
            loadedElements, indexId, limits, deferred), "Invalid merged OneNote graph.");
        return (candidate, applied);

        void Claim(SerialNumber serial, ExGuid? element, StorageIndexMapping? mapping)
        {
            if (serial.IsNull) return;
            if (claims.TryGetValue(serial, out var existing) && existing != (element, mapping))
                throw new InvalidDataException("A OneNote serial number was reused for a different record.");
            claims[serial] = (element, mapping);
        }
    }

    private static Dictionary<ExGuid, DataElement> ReadUpload(IEnumerable<DataElement> elements, GenericGraphLimits limits,
        bool allowIdenticalDuplicates = true)
    {
        var result = new Dictionary<ExGuid, DataElement>();
        long bytes = 0;
        int count = 0;
        foreach (var element in elements)
        {
            if (element?.DataElementExtendedGuid is not { IsNull: false } id || element.SerialNumber is null || element.Data is null)
                throw new InvalidDataException("A OneNote upload element must contain an identifier, serial and payload.");
            if (++count > limits.MaxElements || element.Data.LongLength > limits.MaxPayloadBytes - bytes)
                throw new InvalidDataException("OneNote upload element or payload budget exceeded.");
            bytes += element.Data.LongLength;
            if (element.DataElementType is not (DataElementType.StorageIndexDataElementData or
                DataElementType.StorageManifestDataElementData or DataElementType.CellManifestDataElementData or
                DataElementType.RevisionManifestDataElementData or DataElementType.ObjectGroupDataElementData or
                DataElementType.ObjectDataBLOBDataElementData))
                throw new NotSupportedException("Partial or unknown OneNote upload elements are unsupported.");
            if (result.TryGetValue(id, out var previous))
            {
                if (!allowIdenticalDuplicates || !SamePayload(previous, element) || !previous.SerialNumber.Equals(element.SerialNumber))
                    throw new InvalidDataException("The OneNote upload contains duplicate or conflicting elements.");
                continue;
            }
            result.Add(new(id.Value, id.Guid), new(element.DataElementType, new(id.Value, id.Guid),
                new(element.SerialNumber.Guid, element.SerialNumber.Value)) { Data = element.Data.ToArray() });
        }
        return result;
    }

    private static IReadOnlyList<StorageIndexMapping> ReadIndex(DataElement index, GenericGraphLimits limits)
    {
        var mappings = ReadRecords(() => StorageIndexPatch.Read(index), "Invalid OneNote storage index.");
        if (mappings.Count > limits.MaxReferenceVisits ||
            mappings.Any(mapping => mapping.Cell is { } cell && (cell.LongId.IsNull || cell.ShortId.IsNull)))
            throw new InvalidDataException("Invalid OneNote storage-index keys or exceeded mapping budget.");
        return mappings;
    }

    private static void ValidateRooted(OneNoteOnlineStore store, IReadOnlyList<StorageIndexMapping> mappings,
        Dictionary<(StreamObjectTypeHeaderStart, ExGuid?, CellId?), StorageIndexMapping> previous, bool allowTombstones)
    {
        var cells = store.DataCells.Concat(store.Graph.Roots.Select(root => root.Cell)).ToHashSet();
        var revisions = new HashSet<ExGuid>();
        foreach (var cell in cells)
        {
            var revision = store.Graph.GetCurrentRevision(cell);
            while (!revision.IsNull && revisions.Add(revision))
                revision = store.Graph.ReadRevisionMetadata(revision).BaseRevision;
        }

        foreach (var mapping in mappings)
        {
            previous.TryGetValue(Key(mapping), out var prior);
            if (mapping.Target.IsNull && (prior is null || prior.Target.IsNull || allowTombstones)) continue;
            bool reachable = mapping.Cell is { } cell ? cells.Contains(cell)
                : mapping.Revision is { } revision ? revisions.Contains(revision) : true;
            if (!reachable || !allowTombstones && (prior is null || !prior.Target.Equals(mapping.Target)))
                throw new OneNoteOnlineCoherencyException("A supplied OneNote storage mapping is unrooted.");
        }
    }

    private static OneNoteOnlineStore ReadStore(GenericPartitionGraphSnapshot graph)
    {
        try
        {
            return ReadRecords(() => OneNoteOnlineStore.Read(graph, OneNoteOnlineReadProfile.OneDrive),
                "Invalid OneNote revision store.");
        }
        catch (NotSupportedException)
        {
            throw new NotSupportedException("Unsupported OneNote revision store representation.");
        }
    }

    private static T ReadRecords<T>(Func<T> read, string message)
    {
        try
        {
            return read();
        }
        catch (Exception error) when (error is InvalidDataException or EndOfStreamException or OverflowException)
        {
            throw new InvalidDataException(message);
        }
    }

    private static (StreamObjectTypeHeaderStart, ExGuid?, CellId?) Key(StorageIndexMapping mapping) =>
        (mapping.Type, mapping.Revision, mapping.Cell);

    private static bool SamePayload(DataElement left, DataElement right,
        IReadOnlyDictionary<ExGuid, GenericPartitionGraphSnapshot.DeferredBlobInfo>? deferred = null)
    {
        if (left.DataElementType != right.DataElementType) return false;
        if (left.Data is not null) return left.Data.AsSpan().SequenceEqual(right.Data);
        if (deferred is not null && deferred.TryGetValue(left.DataElementExtendedGuid, out var info) &&
            right.Data is { } rightBytes && rightBytes.Length == info.PayloadLength)
        {
            Span<byte> digest = stackalloc byte[SHA256.HashSizeInBytes];
            SHA256.HashData(rightBytes, digest);
            return digest.SequenceEqual(info.Sha256);
        }
        return false;
    }
}
