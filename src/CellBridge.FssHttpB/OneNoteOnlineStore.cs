using System.Buffers.Binary;
using System.Text;

namespace CellBridge.FssHttpB;

public enum OneNoteOnlineKind
{
    Section,
    TableOfContents,
}

public enum OneNoteOnlineReadProfile
{
    Standard,
    OneDrive,
}

public sealed record OneNoteOnlineHeader(Guid FileId, Guid AncestorFileId, uint? LastWriterVersion, uint NameCrc);

/// <summary>Reads the MS-ONESTORE 2.7 application schema over a complete generic cell graph.</summary>
public sealed class OneNoteOnlineStore
{
    public static Guid SectionSchema { get; } = new("1F937CB4-B26F-445F-B9F8-17E20160E461");
    public static Guid TableOfContentsSchema { get; } = new("E4DBFD38-E5C7-408B-A8A1-0E7B421E1F5F");

    private static readonly Guid DefaultContextGuid = new("84DEFAB9-AAA3-4A0D-A3A8-520C77AC7073");
    private static readonly ExGuid HeaderStorageRoot = new(1, new("1A5A319C-C26B-41AA-B9C5-9BD8C44E07D4"));
    private static readonly ExGuid DataStorageRoot = new(2, DefaultContextGuid);
    private static readonly ExGuid DefaultContext = new(1, DefaultContextGuid);
    private static readonly CellId HeaderCell = new(DefaultContext, new(1, new("111E4CF3-7FEF-4087-AF6A-B9544ACD334D")));
    private static readonly ExGuid HeaderObject = new(1, new("B4760B1A-FBDF-4AE3-9D08-53219D8A8D21"));
    private static readonly Guid HeaderGroupMask = new("26402DF1-68C7-43C0-A37C-04B9100893CE");
    private static readonly Guid RootRoleGuid = new("4A3717F8-1C14-49E7-9526-81D942DE1741");
    private static readonly UnicodeEncoding Utf16 = new(false, false, true);

    private const ulong DataPartition = 1, FileDataPartition = 2, StaticMetadataPartition = 4;
    private const uint SectionNode = 0x00060007, SectionMetadata = 0x00020031, TocContainer = 0x00020001;
    private const uint IsBinary = 0x00010000, IsPropertySet = 0x00020000, IsGraphNode = 0x00040000;
    private const uint IsFileData = 0x00080000, IsReadOnly = 0x00100000;

    private readonly CellId _dataCell;
    private readonly ExGuid _contentRoot;
    private readonly CellId[] _dataCells;

    private OneNoteOnlineStore(GenericPartitionGraphSnapshot graph, OneNoteOnlineKind kind, OneNoteOnlineHeader header,
        CellId dataCell, ExGuid contentRoot, CellId[] dataCells)
    {
        Graph = graph;
        Kind = kind;
        Header = header;
        _dataCell = dataCell;
        _contentRoot = contentRoot;
        _dataCells = dataCells;
    }

    public OneNoteOnlineKind Kind { get; }
    public OneNoteOnlineHeader Header { get; }
    /// <summary>The original snapshot, including historical or opaque elements outside the validated data cells.</summary>
    public GenericPartitionGraphSnapshot Graph { get; }
    /// <summary>The default context of the section or TOC root object space.</summary>
    public CellId DataCell => Copy(_dataCell);
    /// <summary>The object ID for the default content role in <see cref="DataCell"/>.</summary>
    public ExGuid ContentRoot => new(_contentRoot.Value, _contentRoot.Guid);
    /// <summary>The root data cell and any cells reached through its effective cell references.</summary>
    public IReadOnlyList<CellId> DataCells => _dataCells.Select(Copy).ToArray();
    /// <summary>Referenced child spaces whose data has not arrived yet. An export
    /// must wait for these cells instead of dropping their content.</summary>
    public IReadOnlyList<CellId> PendingCells => Graph.PendingCells;

    // A native page edit introduces the page's default context, then its
    // version-history context. The latter must stay in the same object space.
    internal static bool CanDeferChild(CellId parent, CellId child) =>
        !child.ShortId.IsNull && !child.LongId.IsNull && !parent.Equals(child) &&
        !HeaderCell.ShortId.Equals(child.ShortId) && !HeaderCell.ShortId.Equals(parent.ShortId) &&
        (child.LongId.Equals(DefaultContext) || child.ShortId.Equals(parent.ShortId));

    public static bool IsOneNoteSchema(Guid schema) => schema == SectionSchema || schema == TableOfContentsSchema;

    /// <summary>Validates an unencrypted .one or .onetoc2 graph without publishing or rewriting its elements.</summary>
    /// <exception cref="InvalidDataException">Malformed OneNote graph or traversal budget exceeded.</exception>
    /// <exception cref="NotSupportedException">Unsupported schema, encryption, or object representation.</exception>
    public static OneNoteOnlineStore Read(GenericPartitionGraphSnapshot graph,
        OneNoteOnlineReadProfile profile = OneNoteOnlineReadProfile.Standard)
    {
        ArgumentNullException.ThrowIfNull(graph);
        if (profile == OneNoteOnlineReadProfile.Standard && graph.PendingCells.Count != 0)
            throw new InvalidDataException("The section is waiting for referenced child cells.");
        var (kind, dataCell) = ValidateManifest(graph);
        int remainingProperties = graph.Limits.MaxObjectVisits;
        try
        {
            var header = ReadHeader(graph, kind, profile, ref remainingProperties);
            var (contentRoot, cells) = ValidateDataCells(graph, kind, dataCell, profile, ref remainingProperties);
            return new(graph, kind, header, dataCell, contentRoot, cells);
        }
        catch (EndOfStreamException error)
        {
            throw new InvalidDataException("Truncated OneNote property data.", error);
        }
    }

    /// <summary>Reads discovery metadata from a QueryChanges response scoped to the header cell only.</summary>
    public static OneNoteOnlineHeader ReadHeaderCell(IEnumerable<DataElement> elements, ExGuid storageIndex,
        OneNoteOnlineReadProfile profile = OneNoteOnlineReadProfile.Standard, GenericGraphLimits? limits = null)
    {
        ArgumentNullException.ThrowIfNull(elements);
        ArgumentNullException.ThrowIfNull(storageIndex);
        try
        {
            var graph = GenericPartitionGraphSnapshot.ReadSingleRoot(elements, storageIndex, HeaderCell, limits);
            var (kind, _) = ValidateManifest(graph);
            int budget = graph.Limits.MaxObjectVisits;
            return ReadHeader(graph, kind, profile, ref budget);
        }
        catch (EndOfStreamException error)
        {
            throw new InvalidDataException("Truncated OneNote header cell.", error);
        }
    }

    private static (OneNoteOnlineKind Kind, CellId Data) ValidateManifest(GenericPartitionGraphSnapshot graph)
    {
        if (!IsOneNoteSchema(graph.SchemaGuid))
            throw new NotSupportedException($"Unsupported OneNote storage schema {graph.SchemaGuid:D}.");
        var kind = graph.SchemaGuid == SectionSchema ? OneNoteOnlineKind.Section : OneNoteOnlineKind.TableOfContents;
        var roots = graph.Roots;
        var headerCell = roots.SingleOrDefault(root => root.Root.Equals(HeaderStorageRoot))?.Cell;
        var dataCell = roots.SingleOrDefault(root => root.Root.Equals(DataStorageRoot))?.Cell;
        if (roots.Count != 2 || !HeaderCell.Equals(headerCell) || dataCell is null ||
            !DefaultContext.Equals(dataCell.LongId) || dataCell.ShortId.IsNull || HeaderCell.Equals(dataCell))
            throw new InvalidDataException("Invalid OneNote storage root declarations.");
        return (kind, dataCell);
    }

    private static OneNoteOnlineHeader ReadHeader(GenericPartitionGraphSnapshot graph, OneNoteOnlineKind kind,
        OneNoteOnlineReadProfile profile, ref int remainingProperties)
    {
        if (!Enum.IsDefined(profile)) throw new ArgumentOutOfRangeException(nameof(profile));
        var revision = graph.ReadRevisionMetadata(graph.GetCurrentRevision(HeaderCell));
        if (revision.Roots.Count != 1 || revision.Roots[0].Root.Guid != RootRoleGuid ||
            revision.Roots[0].Root.Value != 1 || !revision.Roots[0].Object.Equals(HeaderObject))
            throw new InvalidDataException("Invalid OneNote header revision root.");

        // OneDrive also assigns independent IDs. Follow the selected revision's only
        // group and verify the actual header object, never guess an ID from the revision.
        if (revision.ObjectGroups.Count != 1)
            throw new InvalidDataException("The OneNote header revision requires one object group.");
        if (profile == OneNoteOnlineReadProfile.Standard && !revision.ObjectGroups[0].Equals(
            new ExGuid(revision.Revision.Value ^ 0x80000000, Xor(revision.Revision.Guid, HeaderGroupMask))))
            throw new InvalidDataException("Invalid OneNote header object group ID.");
        var group = graph.ReadObjectGroup(revision.ObjectGroups[0]);
        bool cloudSection = profile == OneNoteOnlineReadProfile.OneDrive && kind == OneNoteOnlineKind.Section;
        bool hasMetadata = cloudSection && group.Count == 2 &&
            group[0].ObjectGuid.Equals(HeaderObject) && group[0].Declaration.PartitionId == StaticMetadataPartition &&
            InlineWithoutReferences(group[0]) && group[0].Content.Length == 4 &&
            BinaryPrimitives.ReadUInt32LittleEndian(group[0].Content) == 0;
        if ((!hasMetadata && group.Count != 1) || !group[^1].ObjectGuid.Equals(HeaderObject) ||
            group[^1].Declaration.PartitionId != DataPartition || !InlineWithoutReferences(group[^1]) ||
            graph.ReadCurrentObjects(HeaderCell).Skip(group.Count).Any())
            throw new InvalidDataException("Invalid OneNote header object partitions.");

        var properties = new Dictionary<uint, ReadOnlyMemory<byte>>();
        OneNotePropertySet.Validate(group[^1], HeaderCell, DefaultContext, ref remainingProperties, properties);
        uint? version = hasMetadata && !properties.ContainsKey(0x14001D99) ? null :
            BinaryPrimitives.ReadUInt32LittleEndian(RequireProperty(properties, 0x14001D99, 4));
        if (version is not null && version != (kind == OneNoteOnlineKind.Section ? 0x2Au : 0x1Bu) &&
            !(profile == OneNoteOnlineReadProfile.OneDrive && kind == OneNoteOnlineKind.TableOfContents && version == 0x27))
            throw new NotSupportedException($"Unsupported OneNote header version 0x{version:X} for {kind}.");
        return new(new Guid(RequireProperty(properties, 0x1C001D94, 16)),
            new Guid(RequireProperty(properties, 0x1C001D95, 16)), version,
            BinaryPrimitives.ReadUInt32LittleEndian(RequireProperty(properties, 0x14001D93, 4)));
    }

    private static (ExGuid ContentRoot, CellId[] Cells) ValidateDataCells(GenericPartitionGraphSnapshot graph, OneNoteOnlineKind kind,
        CellId dataCell, OneNoteOnlineReadProfile profile, ref int remainingProperties)
    {
        var visitedCells = new HashSet<CellId> { dataCell };
        var pendingCells = new Queue<CellId>();
        pendingCells.Enqueue(dataCell);
        var revisions = new Dictionary<ExGuid, ExGuid?[]>();
        var groups = new HashSet<ExGuid>();
        var validatedData = new HashSet<ObjectGroupObject>(ReferenceEqualityComparer.Instance);
        var validatedFiles = new HashSet<ObjectGroupObject>(ReferenceEqualityComparer.Instance);
        var spaceEdges = new Dictionary<CellId, List<CellId>>();
        ExGuid? contentRoot = null;
        while (pendingCells.TryDequeue(out var cell))
        {
            var roots = ResolveRoots(graph, graph.GetCurrentRevision(cell), revisions, groups);
            var objects = new Dictionary<ExGuid, (uint Jcid, ObjectGroupObject Data)>();
            var targets = new List<CellId>();
            spaceEdges.Add(cell, targets);
            foreach (var partitions in graph.ReadCurrentObjects(cell).GroupBy(obj => obj.ObjectGuid))
            {
                var obj = ValidateObject(partitions, cell, validatedData, validatedFiles, profile, ref remainingProperties);
                objects.Add(partitions.Key, obj);
                foreach (var reference in obj.Data.CellReferences)
                {
                    if (reference.LongId.IsNull) continue; // An explicit null slot.
                    if (HeaderCell.Equals(reference))
                        throw new InvalidDataException("OneNote object data cannot reference the header cell.");
                    if (graph.IsPending(reference)) continue;
                    if (!reference.ShortId.Equals(cell.ShortId)) targets.Add(reference);
                    if (visitedCells.Add(reference)) pendingCells.Enqueue(reference);
                }
            }
            RequireAcyclic(objects, obj => obj.Data.ObjectReferences.Where(id => !id.IsNull), "object references");
            if (roots[1] is null || roots.OfType<ExGuid>().Any(root => !objects.ContainsKey(root)))
                throw new InvalidDataException("Unresolved OneNote cell revision root.");
            if (cell.Equals(dataCell))
            {
                contentRoot = RequireRoot(1, kind == OneNoteOnlineKind.Section ? SectionNode : TocContainer);
                if (kind == OneNoteOnlineKind.Section) _ = RequireRoot(2, SectionMetadata);
            }

            ExGuid RequireRoot(uint role, uint jcid) =>
                roots[role] is { } id && objects[id].Jcid == jcid ? id :
                    throw new InvalidDataException($"OneNote root role {role} requires JCID 0x{jcid:X8}.");
        }
        RequireAcyclic(spaceEdges, edges => edges, "object-space references");
        return (contentRoot!, visitedCells.ToArray());
    }

    private static ExGuid?[] ResolveRoots(GenericPartitionGraphSnapshot graph, ExGuid head,
        Dictionary<ExGuid, ExGuid?[]> revisions, HashSet<ExGuid> groups)
    {
        // The generic reader already checked the chain. Retain the nearest declaration
        // of each role as MS-ONESTORE 2.1.9 includes inherited roots.
        var chain = new Stack<ProtocolRevisionRecord>();
        var revision = head;
        ExGuid?[]? resolved = null;
        while (!revision.IsNull && !revisions.TryGetValue(revision, out resolved))
        {
            var record = graph.ReadRevisionMetadata(revision);
            chain.Push(record);
            revision = record.BaseRevision;
        }
        resolved ??= new ExGuid?[5];
        while (chain.TryPop(out var record))
        {
            if (record.Roots.Count != 0) resolved = (ExGuid?[])resolved.Clone();
            foreach (var root in record.Roots)
            {
                if (root.Root.Guid != RootRoleGuid || root.Root.Value is < 1 or > 4)
                    throw new NotSupportedException("Unsupported OneNote revision root role.");
                if (root.Root.Value == 3)
                    throw new NotSupportedException("Encrypted OneNote revision stores are unsupported.");
                if (root.Object.IsNull) throw new InvalidDataException("Null OneNote revision root object.");
                resolved[root.Root.Value] = root.Object;
            }
            var rootObjects = resolved.OfType<ExGuid>();
            if (rootObjects.Distinct().Count() != rootObjects.Count())
                throw new InvalidDataException("OneNote object has more than one revision root role.");
            foreach (var id in record.ObjectGroups)
            {
                if (!groups.Add(id)) continue;
                var previous = new Dictionary<ExGuid, int>();
                foreach (var obj in graph.ReadObjectGroup(id))
                {
                    int order = obj.Declaration.PartitionId switch
                    {
                        StaticMetadataPartition => 1,
                        DataPartition => 2,
                        FileDataPartition => 3,
                        _ => throw new NotSupportedException("Unsupported OneNote object partition."),
                    };
                    if (previous.TryGetValue(obj.ObjectGuid, out int prior) && prior >= order)
                        throw new InvalidDataException("OneNote object partitions are out of order or duplicated.");
                    previous[obj.ObjectGuid] = order;
                }
            }
            revisions.Add(record.Revision, resolved);
        }
        return resolved;
    }

    private static (uint Jcid, ObjectGroupObject Data) ValidateObject(IEnumerable<ObjectGroupObject> partitions, CellId cell,
        HashSet<ObjectGroupObject> validatedData, HashSet<ObjectGroupObject> validatedFiles,
        OneNoteOnlineReadProfile profile, ref int remainingProperties)
    {
        ObjectGroupObject? metadata = null, data = null, file = null;
        foreach (var obj in partitions)
        {
            if (obj.ObjectGuid.IsNull) throw new InvalidDataException("Null OneNote object identity.");
            switch (obj.Declaration.PartitionId)
            {
                case StaticMetadataPartition: metadata = obj; break;
                case DataPartition: data = obj; break;
                case FileDataPartition: file = obj; break;
            }
        }
        if (metadata is null || !InlineWithoutReferences(metadata) || metadata.Content.Length != 4 ||
            data is null || data.Declaration.BlobReference is not null)
            throw new InvalidDataException("OneNote object requires inline JCID and object data partitions.");

        uint jcid = BinaryPrimitives.ReadUInt32LittleEndian(metadata.Content);
        if ((jcid & IsBinary) != 0) throw new NotSupportedException("Binary OneNote objects are unsupported.");
        bool fileData = (jcid & IsFileData) != 0;
        if (fileData)
        {
            if ((jcid & (IsPropertySet | IsGraphNode | IsReadOnly)) != 0 || !InlineWithoutReferences(data) || file is null ||
                file.Declaration.BlobReference is not { IsNull: false } || !HasNoReferences(file))
                throw new InvalidDataException("Invalid OneNote file data object partitions.");
        }
        else if (file is not null || (jcid & IsPropertySet) == 0)
        {
            throw new InvalidDataException("Invalid OneNote property-set object partitions.");
        }

        if (fileData)
        {
            if (validatedFiles.Add(data))
            {
                var properties = new Dictionary<uint, ReadOnlyMemory<byte>>();
                OneNotePropertySet.Validate(data, cell, DefaultContext, ref remainingProperties, properties);
                ValidateFileProperties(properties, profile);
            }
        }
        else if (data.CellReferences.Count != 0 || validatedData.Add(data))
        {
            OneNotePropertySet.Validate(data, cell, DefaultContext, ref remainingProperties);
        }
        return (jcid, data);
    }

    private static void ValidateFileProperties(Dictionary<uint, ReadOnlyMemory<byte>> properties,
        OneNoteOnlineReadProfile profile)
    {
        const uint fileGuid = 0x1C00343E, extension = 0x1C003424;
        bool invalid = properties.ContainsKey(0x8800343D);
        // Desktop OneNote omits a false FileDataObject_InvalidData on a pasted
        // image. Only the online profile accepts this, with the GUID still required.
        bool valid = properties.ContainsKey(0x0800343D) ||
            (profile == OneNoteOnlineReadProfile.OneDrive && !invalid && properties.ContainsKey(fileGuid));
        if (invalid == valid || invalid == properties.ContainsKey(fileGuid) || !properties.TryGetValue(extension, out var fileExtension))
            throw new InvalidDataException("Invalid OneNote file data object properties.");
        if (valid) _ = RequireProperty(properties, fileGuid, 16);
        try { _ = Utf16.GetCharCount(fileExtension.Span); }
        catch (DecoderFallbackException error) { throw new InvalidDataException("Invalid OneNote file data extension.", error); }
    }

    private static void RequireAcyclic<TKey, TValue>(Dictionary<TKey, TValue> nodes,
        Func<TValue, IEnumerable<TKey>> targets, string description) where TKey : notnull
    {
        var incoming = nodes.Keys.ToDictionary(id => id, _ => 0);
        foreach (var node in nodes.Values)
            foreach (var target in targets(node)) incoming[target]++;
        var pending = new Queue<TKey>(incoming.Where(pair => pair.Value == 0).Select(pair => pair.Key));
        int visited = 0;
        while (pending.TryDequeue(out var id))
        {
            visited++;
            foreach (var target in targets(nodes[id]))
                if (--incoming[target] == 0) pending.Enqueue(target);
        }
        if (visited != nodes.Count) throw new InvalidDataException($"Cycle in OneNote {description}.");
    }

    private static bool InlineWithoutReferences(ObjectGroupObject obj) =>
        obj.Declaration.BlobReference is null && HasNoReferences(obj);
    private static bool HasNoReferences(ObjectGroupObject obj) =>
        obj.ObjectReferences.Count == 0 && obj.CellReferences.Count == 0;

    private static ReadOnlySpan<byte> RequireProperty(Dictionary<uint, ReadOnlyMemory<byte>> properties, uint id, int size) =>
        properties.TryGetValue(id, out var data) && data.Length == size ? data.Span :
            throw new InvalidDataException($"Missing or invalid OneNote property 0x{id:X8}.");

    private static CellId Copy(CellId cell) =>
        new(new(cell.LongId.Value, cell.LongId.Guid), new(cell.ShortId.Value, cell.ShortId.Guid));

    private static Guid Xor(Guid left, Guid right)
    {
        Span<byte> a = stackalloc byte[16], b = stackalloc byte[16];
        left.TryWriteBytes(a);
        right.TryWriteBytes(b);
        for (int i = 0; i < a.Length; i++) a[i] ^= b[i];
        return new(a);
    }
}
