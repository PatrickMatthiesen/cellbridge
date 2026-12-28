namespace CellBridge.FssHttpB;

public static partial class OneNoteOnlineChanges
{
    private const byte InitialSectionFlags = 0x38;
    private const int InitialSectionUploadElements = 9;

    /// <summary>Validates an initial native OneNote section upload and assigns its server serials.</summary>
    /// <remarks>The caller must authorize creation and publish atomically against an absent resource.</remarks>
    /// <exception cref="InvalidDataException">Malformed or incomplete section upload, conflicting identities or exceeded limits.</exception>
    /// <exception cref="NotSupportedException">Unsupported upload or OneNote graph representation.</exception>
    public static GenericPartitionGraphSnapshot CreateSection(PutChangesSubRequestData put,
        IEnumerable<DataElement> elements, GenericGraphLimits limits)
    {
        ArgumentNullException.ThrowIfNull(put);
        ArgumentNullException.ThrowIfNull(elements);
        ArgumentNullException.ThrowIfNull(limits);
        ValidatePutFields(put);
        if (put.Flags != InitialSectionFlags || !put.HasAdditionalFlags ||
            put.AdditionalFlagsBits != RequireStorageMappingsRooted || put.LockId is not null ||
            put.ContentVersionCoherencyCheck is not { Length: 0 })
            throw new NotSupportedException("Unsupported initial OneNote section Put Changes options.");
        if (put.ExpectedStorageIndex.IsNull || put.ExpectedStorageIndex.Equals(put.StorageIndex))
            throw new InvalidDataException("A new OneNote section requires a separate explicit expected index.");

        var uploaded = ReadUpload(elements, limits with { MaxElements = Math.Min(limits.MaxElements, InitialSectionUploadElements) },
            allowIdenticalDuplicates: false);
        if (uploaded.Count != InitialSectionUploadElements ||
            !uploaded.TryGetValue(put.StorageIndex, out var proposedIndex) ||
            !uploaded.Remove(put.ExpectedStorageIndex, out var expectedIndex))
            throw new InvalidDataException("A new OneNote section requires a complete upload with both storage indexes.");

        var proposed = ReadIndex(proposedIndex, limits);
        var expected = ReadIndex(expectedIndex, limits);
        var cells = proposed.Where(mapping => mapping.Cell is not null).ToArray();
        var revisions = proposed.Where(mapping => mapping.Revision is not null).ToArray();
        if (proposed.Count != 5 || cells.Length != 2 || revisions.Length != 2 ||
            proposed.Any(mapping => mapping.Target.IsNull) ||
            proposed.Select(mapping => mapping.Target).Distinct().Count() != proposed.Count)
            throw new InvalidDataException("A new OneNote section requires five distinct manifest, cell and revision targets.");

        // The native client explicitly expects the storage manifest and both
        // cell mappings to be absent. Revision identities are introduced by this Put.
        var expectedKeys = proposed.Where(mapping => mapping.Revision is null).Select(Key).ToHashSet();
        if (expected.Count != expectedKeys.Count ||
            expected.Any(mapping => !mapping.Target.IsNull || !expectedKeys.Contains(Key(mapping))))
            throw new InvalidDataException("A new OneNote section requires null expectations for exactly its storage and cell mappings.");

        var identities = uploaded.Keys.Append(put.ExpectedStorageIndex).ToHashSet();
        foreach (var mapping in cells)
            if (!identities.Add(mapping.Cell!.ShortId))
                throw new InvalidDataException("A new OneNote section cannot reuse a cell identifier.");
        foreach (var mapping in revisions)
            if (!identities.Add(mapping.Revision!))
                throw new InvalidDataException("A new OneNote section cannot reuse a revision identifier.");

        var added = uploaded.Values.ToList();
        var (candidate, _) = MergeGraph([], null, added, [], proposed, limits);
        var store = ReadStore(candidate);
        if (store.Kind != OneNoteOnlineKind.Section)
            throw new NotSupportedException("The initial OneNote upload must describe a section.");
        if (store.PendingCells.Count != 0)
            throw new InvalidDataException("A new OneNote section cannot refer to incomplete child cells.");

        // The two validated storage roots must each have their own base-free
        // revision and object group. All other elements must be in their closure.
        var heads = candidate.Roots.Select(root => candidate.GetCurrentRevision(root.Cell)).ToArray();
        var groups = new HashSet<ExGuid>();
        if (heads[0].Equals(heads[1]) || heads.Select(candidate.ReadRevisionMetadata).Any(revision =>
            !revision.BaseRevision.IsNull || revision.ObjectGroups.Count != 1 || !groups.Add(revision.ObjectGroups[0])) ||
            candidate.RequiredElements.Count != added.Count)
            throw new InvalidDataException("A new OneNote section requires two independent initial cell revisions and no unrelated data.");

        return candidate;
    }
}
