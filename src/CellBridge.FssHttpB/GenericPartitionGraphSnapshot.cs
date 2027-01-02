namespace CellBridge.FssHttpB;

public sealed record GenericGraphLimits(int MaxElements = 100_000, long MaxPayloadBytes = 512L * 1024 * 1024,
    int MaxRevisionDepth = 256, int MaxObjectVisits = 1_000_000, int MaxReferenceVisits = 1_000_000);

public sealed record StorageRootReference(ExGuid Root, CellId Cell);
public sealed record RevisionRootReference(ExGuid Root, ExGuid Object);

/// <summary>
/// Immutable, opaque MS-FSSHTTPB graph reader. It preserves application schemas,
/// roots and object partitions; it does not reconstruct or publish document files.
/// Returned identifiers, arrays and objects are detached from the snapshot.
/// </summary>
public sealed class GenericPartitionGraphSnapshot
{
    internal sealed record DeferredBlobInfo(ExGuid Id, SerialNumber SerialNumber, long PayloadOffset, int PayloadLength,
        byte[] Sha256, int FileDataOffset = DeferredBlobInfo.UnknownFileDataOffset)
    {
        internal const int UnknownFileDataOffset = -1;
        internal const int NotFileDataOffset = -2;
    }

    private readonly Dictionary<ExGuid, DataElement> _elements = new();
    private readonly Dictionary<CellId, ExGuid> _cellMappings = new();
    private readonly Dictionary<ExGuid, ExGuid> _revisionMappings = new();
    private readonly Dictionary<ExGuid, RevisionInfo> _revisions = new();
    private readonly Dictionary<ExGuid, IReadOnlyList<ObjectGroupObject>> _groups = new();
    private readonly Dictionary<CellId, CellInfo> _cells = new();
    private readonly Dictionary<ExGuid, ReadOnlyMemory<byte>> _blobs = new();
    private readonly Dictionary<ExGuid, DeferredBlobInfo> _deferredBlobs = new();
    private readonly HashSet<ExGuid> _required = new();
    private readonly List<StorageRootReference> _roots = new();
    private readonly HashSet<CellId> _pendingCells = [];
    private readonly ExGuid _storageIndex;
    private ExGuid _storageManifest = ExGuid.Null;
    private readonly GenericGraphLimits _limits;
    private readonly ObjectGroupParsingBudget _parsingBudget;
    private int _objectVisits;
    private int _referenceVisits;

    private GenericPartitionGraphSnapshot(IEnumerable<DataElement> elements, ExGuid storageIndex, GenericGraphLimits limits,
        CellId? onlyRoot = null, bool online = false, bool copyElements = true,
        IReadOnlyDictionary<ExGuid, DeferredBlobInfo>? deferredBlobs = null)
    {
        if (limits.MaxElements <= 0 || limits.MaxPayloadBytes < 0 || limits.MaxRevisionDepth <= 0 ||
            limits.MaxObjectVisits <= 0 || limits.MaxReferenceVisits <= 0)
            throw new ArgumentOutOfRangeException(nameof(limits));
        _limits = limits;
        _parsingBudget = new(limits.MaxObjectVisits, limits.MaxReferenceVisits);
        _storageIndex = Copy(storageIndex);
        long payloadBytes = 0;
        foreach (var element in elements)
        {
            ArgumentNullException.ThrowIfNull(element);
            if (_elements.Count >= limits.MaxElements)
                throw new InvalidDataException("Generic graph element budget exceeded.");
            payloadBytes = checked(payloadBytes + (element.Data?.LongLength ?? 0));
            if (payloadBytes > limits.MaxPayloadBytes)
                throw new InvalidDataException("Generic graph payload budget exceeded.");
            var stored = copyElements ? Copy(element) : element;
            if (!_elements.TryAdd(stored.DataElementExtendedGuid, stored))
                throw new InvalidDataException("Generic graph contains duplicate data-element identifiers.");
            // Unscoped OneNote queries may return inline BLOBs outside the cell
            // closure. Validate their framing without marking them as referenced.
            if (online && stored.DataElementType == DataElementType.ObjectDataBLOBDataElementData)
                _blobs.Add(stored.DataElementExtendedGuid, IndexedGraphRecords.ReadBlobView(stored));
        }
        if (deferredBlobs is not null)
        {
            foreach (var info in deferredBlobs.Values)
            {
                if (_elements.Count >= limits.MaxElements)
                    throw new InvalidDataException("Generic graph element budget exceeded.");
                payloadBytes = checked(payloadBytes + info.PayloadLength);
                if (payloadBytes > limits.MaxPayloadBytes)
                    throw new InvalidDataException("Generic graph payload budget exceeded.");
                var stub = new DataElement(DataElementType.ObjectDataBLOBDataElementData, info.Id, info.SerialNumber);
                if (!_elements.TryAdd(info.Id, stub))
                    throw new InvalidDataException("Generic graph contains duplicate data-element identifiers.");
                _deferredBlobs.Add(info.Id, info);
            }
        }
        PayloadBytes = payloadBytes;
        ReadIndex(Require(_storageIndex, DataElementType.StorageIndexDataElementData));
        foreach (var (cell, elementId) in _cellMappings)
        {
            var current = IndexedGraphRecords.ReadCellRevision(Require(elementId, DataElementType.CellManifestDataElementData));
            _cells.Add(cell, ResolveCell(current));
        }
        if (onlyRoot is null)
        {
            foreach (var root in _roots)
                if (!_cells.ContainsKey(root.Cell)) throw new InvalidDataException("Unresolved storage root cell.");
        }
        else if (_cells.Count != 1 || !_cells.ContainsKey(onlyRoot) || !_roots.Any(r => r.Cell.Equals(onlyRoot)))
            throw new InvalidDataException("Expected a query scoped to one storage root cell.");
        // Protect every mapping in this selected index, including historical
        // revisions. Objects are interpreted only in their selected cell scope.
        foreach (var revision in _revisionMappings.Keys) ReadRevision(revision);
        ValidateRevisionChains();
        ValidateReferences(online);
    }

    public static GenericPartitionGraphSnapshot Create(IEnumerable<DataElement> elements, ExGuid storageIndex,
        GenericGraphLimits? limits = null)
    {
        ArgumentNullException.ThrowIfNull(elements);
        ArgumentNullException.ThrowIfNull(storageIndex);
        return new(elements, storageIndex, limits ?? new());
    }

    // Desktop OneNote writes the parent section before the new page cell.
    // Both storage roots, every mapped cell, revision and object must resolve.
    internal static GenericPartitionGraphSnapshot CreateOnline(IEnumerable<DataElement> elements, ExGuid storageIndex,
        GenericGraphLimits? limits = null) => new(elements, storageIndex, limits ?? new(), online: true);

    internal static GenericPartitionGraphSnapshot CreateOnlineOwned(IEnumerable<DataElement> elements, ExGuid storageIndex,
        GenericGraphLimits? limits = null, IReadOnlyDictionary<ExGuid, DeferredBlobInfo>? deferredBlobs = null) =>
        new(elements, storageIndex, limits ?? new(), online: true, copyElements: false, deferredBlobs: deferredBlobs);

    internal IReadOnlyCollection<DataElement> OwnedElements => _elements.Values;
    internal IReadOnlyDictionary<ExGuid, DeferredBlobInfo> DeferredBlobs => _deferredBlobs;

    internal bool IsPending(CellId cell) => _pendingCells.Contains(cell);
    internal IReadOnlyList<CellId> PendingCells => _pendingCells.Select(Copy).ToArray();

    // Never return a partial graph to callers as a complete storage snapshot.
    internal static GenericPartitionGraphSnapshot ReadSingleRoot(IEnumerable<DataElement> elements, ExGuid storageIndex,
        CellId onlyRoot, GenericGraphLimits? limits) => new(elements, storageIndex, limits ?? new(), onlyRoot);

    public Guid SchemaGuid { get; private set; }
    public ExGuid StorageIndex => Copy(_storageIndex);
    public int ElementCount => _elements.Count;
    public long PayloadBytes { get; }
    public IReadOnlyList<StorageRootReference> Roots => _roots.Select(r => new StorageRootReference(Copy(r.Root), Copy(r.Cell))).ToArray();
    public IReadOnlyCollection<CellId> Cells => _cells.Keys.Select(Copy).ToArray();
    public IReadOnlyCollection<DataElement> Elements => _elements.Values.Select(Copy).ToArray();
    public IReadOnlyDictionary<ExGuid, IReadOnlyList<SerialNumber>> MappingSerials => _elements.Values
        .Where(e => e.DataElementType == DataElementType.StorageIndexDataElementData)
        .ToDictionary(e => Copy(e.DataElementExtendedGuid), e => StorageIndexMappingSerials.Read(e.Data ?? []));

    /// <summary>Visits immutable payload streams without exposing the snapshot's buffers.</summary>
    public async ValueTask VisitElementsAsync(Func<DataElement, Stream, ValueTask> visit)
    {
        ArgumentNullException.ThrowIfNull(visit);
        foreach (var element in _elements.Values)
        {
            var metadata = new DataElement(element.DataElementType, Copy(element.DataElementExtendedGuid),
                new SerialNumber(element.SerialNumber.Guid, element.SerialNumber.Value));
            using var stream = new MemoryStream(element.Data ?? [], writable: false);
            await visit(metadata, stream);
        }
    }
    /// <summary>Conservative reference closure of all mappings in the selected index.</summary>
    public IReadOnlyCollection<ExGuid> RequiredElements => _required.Select(Copy).ToArray();

    /// <summary>Cell dependency closure, including contextual index/manifest records and referenced cells.</summary>
    public IReadOnlyCollection<ExGuid> GetRequiredElements(CellId cell)
    {
        _ = Cell(cell);
        var required = new HashSet<ExGuid> { _storageIndex, _storageManifest };
        var visited = new HashSet<CellId>();
        var pending = new Queue<CellId>();
        pending.Enqueue(cell);
        int visits = 0;
        while (pending.TryDequeue(out var current))
        {
            Visit();
            if (!visited.Add(current)) continue;
            if (!_cells.TryGetValue(current, out var info)) throw new InvalidDataException("Unresolved scoped cell reference.");
            required.Add(_cellMappings[current]);
            var revision = info.Revision;
            while (!revision.IsNull)
            {
                Visit();
                var data = _revisions[revision];
                required.Add(_revisionMappings[revision]);
                foreach (var group in data.Groups) { Visit(); required.Add(group); }
                foreach (var obj in data.Objects.Values)
                {
                    Visit();
                    if (obj.Declaration.BlobReference is { } blob) required.Add(blob);
                }
                revision = data.BaseRevision;
            }
            foreach (var obj in info.Objects.Values)
            {
                Visit();
                foreach (var reference in obj.CellReferences)
                {
                    Visit();
                    if (!IsNullCellSlot(reference) && !IsPending(reference)) pending.Enqueue(reference);
                }
            }
        }
        return required.Select(Copy).ToArray();

        void Visit()
        {
            if (++visits > _limits.MaxReferenceVisits) throw new InvalidDataException("Scoped graph traversal budget exceeded.");
        }
    }

    public ExGuid GetCurrentRevision(CellId cell) => Copy(Cell(cell).Revision);
    public IReadOnlyList<RevisionRootReference> GetRevisionRoots(CellId cell) => Cell(cell).Roots
        .Select(r => new RevisionRootReference(Copy(r.Root), Copy(r.Object))).ToArray();

    /// <summary>
    /// Returns the nearest definition of each object partition in this cell's
    /// current revision chain. References identify objects, not their partitions.
    /// BLOB-backed contents are resolved by their declared data-element ID.
    /// </summary>
    public IReadOnlyCollection<ObjectGroupObject> GetObjects(CellId cell) => Cell(cell).Objects.Values.Select(Detach).ToArray();
    public IReadOnlyCollection<ObjectGroupObject> GetObjectPartitions(CellId cell, ExGuid objectId) =>
        Cell(cell).Objects.Where(p => p.Key.Value == objectId.Value && p.Key.Guid == objectId.Guid)
            .Select(p => Detach(p.Value)).ToArray();

    // Schema adapters may validate the graph-owned values, but must detach anything they expose.
    internal GenericGraphLimits Limits => _limits;
    internal IEnumerable<ObjectGroupObject> ReadCurrentObjects(CellId cell) => Cell(cell).Objects.Values;
    internal ReadOnlyMemory<byte> ReadBlobContent(ExGuid id) => _blobs[id];
    internal ProtocolRevisionRecord ReadRevisionMetadata(ExGuid revision)
    {
        var info = _revisions[revision];
        return new(info.Revision, info.BaseRevision, info.Roots, info.Groups);
    }
    internal IReadOnlyList<ObjectGroupObject> ReadObjectGroup(ExGuid group) => _groups[group];

    private bool IsNullCellSlot(CellId cell) => cell.LongId.IsNull && cell.ShortId.IsNull &&
        OneNoteOnlineStore.IsOneNoteSchema(SchemaGuid);

    private CellInfo Cell(CellId cell) => _cells.TryGetValue(cell, out var result) ? result
        : throw new InvalidDataException("Cell is not mapped by the selected storage index.");

    private void ReadIndex(DataElement element)
    {
        var reader = Reader(element);
        ExGuid? manifest = null;
        var cellKeys = new HashSet<CellId>();
        var revisionKeys = new HashSet<ExGuid>();
        while (reader.Remaining > 0)
        {
            var header = StreamObjectHeaderStart.Parse(reader);
            var body = Body(reader, header);
            switch (header.Type)
            {
                case StreamObjectTypeHeaderStart.StorageIndexManifestMapping:
                    if (manifest is not null) throw new InvalidDataException("Duplicate storage manifest mapping.");
                    manifest = ExGuid.Deserialize(body);
                    _ = SerialNumber.Deserialize(body);
                    break;
                case StreamObjectTypeHeaderStart.StorageIndexCellMapping:
                    var cell = CellId.Deserialize(body);
                    var cellElement = ExGuid.Deserialize(body);
                    _ = SerialNumber.Deserialize(body);
                    if (!cellKeys.Add(cell)) throw new InvalidDataException("Duplicate cell mapping.");
                    if (!cellElement.IsNull) _cellMappings.Add(cell, cellElement);
                    break;
                case StreamObjectTypeHeaderStart.StorageIndexRevisionMapping:
                    var revision = ExGuid.Deserialize(body);
                    var revisionElement = ExGuid.Deserialize(body);
                    _ = SerialNumber.Deserialize(body);
                    if (revision.IsNull || !revisionKeys.Add(revision))
                        throw new InvalidDataException("Null or duplicate revision mapping.");
                    if (!revisionElement.IsNull) _revisionMappings.Add(revision, revisionElement);
                    break;
                default: throw new InvalidDataException($"Unexpected index record {header.Type}.");
            }
            Empty(body);
            VisitReference();
        }
        if (manifest is null || manifest.IsNull)
        {
            if (_cellMappings.Count != 0 || _revisionMappings.Count != 0)
                throw new InvalidDataException("A nonempty graph requires a storage manifest mapping.");
            return;
        }
        _storageManifest = Copy(manifest);
        var storage = IndexedGraphRecords.ReadStorageManifest(Require(manifest, DataElementType.StorageManifestDataElementData));
        SchemaGuid = storage.Schema;
        foreach (var root in storage.Roots)
        {
            _roots.Add(root);
            VisitReference();
        }
    }

    private RevisionInfo ReadRevision(ExGuid id)
    {
        if (_revisions.TryGetValue(id, out var cached)) return cached;
        if (!_revisionMappings.TryGetValue(id, out var elementId)) throw new InvalidDataException("Unmapped revision reference.");
        var revision = IndexedGraphRecords.ReadRevision(Require(elementId, DataElementType.RevisionManifestDataElementData));
        if (!revision.Revision.Equals(id)) throw new InvalidDataException("Revision mapping does not match its target revision.");
        var objects = new Dictionary<ObjectKey, ObjectGroupObject>();
        foreach (var _ in revision.Roots) VisitReference();
        foreach (var groupId in revision.ObjectGroups)
        {
            if (!_groups.TryGetValue(groupId, out var group))
            {
                group = ObjectGroupDataElement.ParseOpaque(Require(groupId, DataElementType.ObjectGroupDataElementData), _parsingBudget).Objects;
                _groups.Add(groupId, group);
            }
            foreach (var item in group)
            {
                VisitObject();
                var key = Key(item);
                if (objects.TryGetValue(key, out var previous) && !Same(previous, item))
                    throw new InvalidDataException("Conflicting object-partition definitions in one revision.");
                objects[key] = item;
                if (item.Declaration.BlobReference is { } blob) ReadBlob(blob);
            }
            VisitReference();
        }
        var result = new RevisionInfo(revision.Revision, revision.BaseRevision, revision.Roots, objects, revision.ObjectGroups);
        _revisions.Add(id, result);
        return result;
    }

    private CellInfo ResolveCell(ExGuid current)
    {
        var first = ReadRevision(current);
        var objects = new Dictionary<ObjectKey, ObjectGroupObject>();
        var seen = new HashSet<ExGuid>();
        var id = current;
        while (!id.IsNull)
        {
            if (!seen.Add(id)) throw new InvalidDataException("Revision-base cycle.");
            if (seen.Count > _limits.MaxRevisionDepth) throw new InvalidDataException("Revision depth budget exceeded.");
            var revision = ReadRevision(id);
            foreach (var (key, value) in revision.Objects)
            {
                VisitObject();
                objects.TryAdd(key, value); // Nearest revision wins per partition.
            }
            id = revision.BaseRevision;
        }
        return new(current, first.Roots, objects);
    }

    private void ValidateRevisionChains()
    {
        var depths = new Dictionary<ExGuid, int>();
        foreach (var start in _revisionMappings.Keys)
        {
            var path = new List<ExGuid>();
            var seen = new HashSet<ExGuid>();
            var current = start;
            while (!current.IsNull && !depths.ContainsKey(current))
            {
                VisitReference();
                if (!seen.Add(current)) throw new InvalidDataException("Mapped historical revision-base cycle.");
                if (path.Count >= _limits.MaxRevisionDepth) throw new InvalidDataException("Historical revision depth budget exceeded.");
                path.Add(current);
                current = ReadRevision(current).BaseRevision;
            }
            int depth = current.IsNull ? 0 : depths[current];
            for (int i = path.Count - 1; i >= 0; i--)
            {
                if (++depth > _limits.MaxRevisionDepth) throw new InvalidDataException("Historical revision depth budget exceeded.");
                depths.Add(path[i], depth);
            }
        }
    }

    private void ValidateReferences(bool online)
    {
        foreach (var (cell, info) in _cells)
        {
            var ids = info.Objects.Keys.Select(k => (k.Value, k.Guid)).ToHashSet();
            foreach (var root in info.Roots)
            {
                VisitReference();
                if (!ids.Contains((root.Object.Value, root.Object.Guid))) throw new InvalidDataException("Unresolved revision root object.");
            }
            foreach (var obj in info.Objects.Values)
            {
                foreach (var reference in obj.ObjectReferences)
                {
                    VisitReference();
                    if (!ids.Contains((reference.Value, reference.Guid)) &&
                        !(reference.IsNull && OneNoteOnlineStore.IsOneNoteSchema(SchemaGuid)))
                        throw new InvalidDataException("Unresolved object reference in its cell/revision scope.");
                }
                foreach (var reference in obj.CellReferences)
                {
                    VisitReference();
                    if (_cells.ContainsKey(reference) || IsNullCellSlot(reference)) continue;
                    if (!online || SchemaGuid != OneNoteOnlineStore.SectionSchema ||
                        !OneNoteOnlineStore.CanDeferChild(cell, reference))
                        throw new InvalidDataException("Unresolved object cell reference.");
                    _pendingCells.Add(reference);
                }
            }
            // Opaque object/cell cycles are permitted. Validation visits each
            // stored edge once rather than recursively expanding references.
        }
    }

    private void ReadBlob(ExGuid id)
    {
        if (_blobs.ContainsKey(id) || _deferredBlobs.ContainsKey(id))
        {
            _required.Add(id);
            return;
        }
        _blobs.Add(id, IndexedGraphRecords.ReadBlobView(Require(id, DataElementType.ObjectDataBLOBDataElementData)));
    }

    private DataElement Require(ExGuid id, DataElementType type)
    {
        if (!_elements.TryGetValue(id, out var element) || element.DataElementType != type)
            throw new InvalidDataException($"Missing or wrong-kind graph target {id}, expected {type}.");
        _required.Add(id);
        return element;
    }

    private void VisitObject()
    {
        if (++_objectVisits > _limits.MaxObjectVisits) throw new InvalidDataException("Object traversal budget exceeded.");
    }
    private void VisitReference()
    {
        if (++_referenceVisits > _limits.MaxReferenceVisits) throw new InvalidDataException("Reference traversal budget exceeded.");
    }
    private static BinaryReaderEx Reader(DataElement element) => new(element.Data ?? throw new InvalidDataException("Missing graph payload."));
    private static BinaryReaderEx Body(BinaryReaderEx reader, StreamObjectTypeHeaderStart type)
    {
        var header = StreamObjectHeaderStart.Parse(reader);
        if (header.Type != type) throw new InvalidDataException($"Expected {type}, got {header.Type}.");
        return Body(reader, header);
    }
    private static BinaryReaderEx Body(BinaryReaderEx reader, StreamObjectHeaderStart header)
    {
        if (header.Compound != 0) throw new InvalidDataException("Graph record must not be compound.");
        return new(reader.ReadMemory(header.Length));
    }
    private static void Empty(BinaryReaderEx reader)
    {
        if (reader.Remaining != 0) throw new InvalidDataException("Trailing graph record bytes.");
    }
    private static ObjectKey Key(ObjectGroupObject obj) => new(obj.ObjectGuid.Value, obj.ObjectGuid.Guid, obj.Declaration.PartitionId);
    private static bool Same(ObjectGroupObject a, ObjectGroupObject b) => a.Declaration == b.Declaration &&
        a.ObjectReferences.SequenceEqual(b.ObjectReferences) && a.CellReferences.SequenceEqual(b.CellReferences) && a.Content.SequenceEqual(b.Content);
    private ObjectGroupObject Detach(ObjectGroupObject obj) => obj with
    {
        Declaration = obj.Declaration with { ObjectGuid = Copy(obj.ObjectGuid),
            BlobReference = obj.Declaration.BlobReference is { } blob ? Copy(blob) : null },
        ObjectReferences = obj.ObjectReferences.Select(Copy).ToArray(),
        CellReferences = obj.CellReferences.Select(Copy).ToArray(),
        Content = (obj.Declaration.BlobReference is { } id ? _blobs[id] : obj.Content).ToArray(),
    };
    private static ExGuid Copy(ExGuid id) => new(id.Value, id.Guid);
    private static CellId Copy(CellId id) => new(Copy(id.LongId), Copy(id.ShortId));
    private static DataElement Copy(DataElement element) => new(element.DataElementType, Copy(element.DataElementExtendedGuid),
        new SerialNumber(element.SerialNumber.Guid, element.SerialNumber.Value)) { Data = element.Data?.ToArray() };
    private readonly record struct ObjectKey(uint Value, Guid Guid, ulong Partition);
    private sealed record RevisionInfo(ExGuid Revision, ExGuid BaseRevision, IReadOnlyList<RevisionRootReference> Roots,
        Dictionary<ObjectKey, ObjectGroupObject> Objects, IReadOnlyList<ExGuid> Groups);
    private sealed record CellInfo(ExGuid Revision, IReadOnlyList<RevisionRootReference> Roots,
        Dictionary<ObjectKey, ObjectGroupObject> Objects);
}
