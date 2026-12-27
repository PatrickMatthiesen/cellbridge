using System.Buffers.Binary;

namespace CellBridge.FssHttpB;

/// <summary>Exports the current rooted content of a OneNote cell graph as a standalone revision store.</summary>
public static partial class OneNoteStandaloneWriter
{
    private static readonly ExGuid DefaultContext = new(1, new("84DEFAB9-AAA3-4A0D-A3A8-520C77AC7073"));
    private static readonly ExGuid HistoryContext = new(1, new("7111497F-1B6B-4209-9491-C98B04CF4C5A"));

    private const uint SectionNode = 0x00060007, SectionMetadata = 0x00020031, TocContainer = 0x00020001;
    private const uint PageManifest = 0x00060037, PageMetadata = 0x00020030, ConflictPageMetadata = 0x00020038;
    private const uint VersionMetadata = 0x00020044, HistoryContent = 0x0006003C, HistoryMetadata = 0x00020046;
    private const uint VersionProxy = 0x0006003D;
    private const uint IsFileData = 0x00080000, IsReadOnly = 0x00100000;

    /// <summary>Writes an unencrypted .one section or .onetoc2 table of contents, according to <paramref name="store"/>.</summary>
    /// <remarks>Only the selected revisions and the objects and contexts reachable from their roots are exported.</remarks>
    /// <exception cref="NotSupportedException">The rooted graph uses a representation this writer cannot export.</exception>
    /// <exception cref="InvalidDataException">The rooted graph is malformed or the output exceeds 128 MiB.</exception>
    public static byte[] Write(OneNoteOnlineStore store) => Write(store, Guid.NewGuid());

    /// <summary>Writes a standalone revision store with repeatable bytes for a fixed snapshot and seed.</summary>
    /// <remarks>Use a different seed for each snapshot to give it a distinct file version.</remarks>
    public static byte[] Write(OneNoteOnlineStore store, Guid versionSeed)
    {
        ArgumentNullException.ThrowIfNull(store);
        if (store.PendingCells.Count != 0)
            throw new InvalidDataException("The OneNote section is waiting for referenced child cells.");
        var root = store.DataCell;
        bool isToc = store.Kind == OneNoteOnlineKind.TableOfContents;
        CheckHeaderProperties(store, root);

        using var output = new RevisionStoreOutput(isToc, versionSeed);
        int remainingProperties = store.Graph.Limits.MaxObjectVisits;
        var pending = new Queue<CellId>();
        var queued = new HashSet<CellId>();
        Enqueue(root);
        while (pending.TryDequeue(out var cell))
        {
            // This pass walks the rooted closure to select contexts, including
            // the history container. Old revisions and unreferenced objects do
            // not participate in the MS-ONESTORE 2.1.7 snapshot.
            var revision = ReadRevision(store.Graph, cell, cell.ShortId.Equals(root.ShortId), isToc, ref remainingProperties);
            foreach (var obj in revision.Objects)
                foreach (var reference in obj.Data.CellReferences)
                    if (!reference.LongId.IsNull) Enqueue(reference);

            output.AddRevision(cell, revision);
        }

        return output.Finish(store.Header, root.ShortId);

        void Enqueue(CellId cell)
        {
            if (isToc && !cell.Equals(root))
                throw new NotSupportedException("Standalone OneNote TOC objects cannot reference cells.");
            if (queued.Add(cell)) pending.Enqueue(cell);
        }
    }

    private static void CheckHeaderProperties(OneNoteOnlineStore store, CellId root)
    {
        if (store.Header.FileId == Guid.Empty)
            throw new InvalidDataException("A standalone OneNote file requires a nonempty file identity.");

        // The online header cell maps to the offline file header, not to an object space.
        var header = store.Graph.Roots.Single(reference => !reference.Cell.Equals(root)).Cell;
        var data = store.Graph.ReadCurrentObjects(header).Single(partition => partition.Declaration.PartitionId == 1);
        var properties = new Dictionary<uint, ReadOnlyMemory<byte>>();
        int budget = store.Graph.Limits.MaxObjectVisits;
        OneNotePropertySet.Validate(data, header, DefaultContext, ref budget, properties);
        if (properties.Keys.Any(id => id is not (0x1C001D94 or 0x1C001D95 or 0x14001D99 or 0x14001D93)))
            throw new NotSupportedException("The OneNote header contains properties without a standalone header field.");
    }

    private static Revision ReadRevision(GenericPartitionGraphSnapshot graph, CellId cell, bool isRoot, bool isToc,
        ref int remainingProperties)
    {
        var head = graph.GetCurrentRevision(cell);
        var roots = new SortedDictionary<uint, ExGuid>();
        for (var id = head; !id.IsNull;)
        {
            var revision = graph.ReadRevisionMetadata(id);
            foreach (var root in revision.Roots)
                roots.TryAdd(root.Root.Value, root.Object);
            id = revision.BaseRevision;
        }

        var metadata = new Dictionary<ExGuid, uint>();
        var data = new Dictionary<ExGuid, ObjectGroupObject>();
        var files = new Dictionary<ExGuid, ExGuid>();
        foreach (var partition in graph.ReadCurrentObjects(cell))
        {
            switch (partition.Declaration.PartitionId)
            {
                case 4: metadata.Add(partition.ObjectGuid, BinaryPrimitives.ReadUInt32LittleEndian(partition.Content)); break;
                case 1: data.Add(partition.ObjectGuid, partition); break;
                case 2: files.Add(partition.ObjectGuid, partition.Declaration.BlobReference!); break;
            }
        }
        CheckRootTypes(roots, metadata, cell.LongId, isRoot, isToc);

        var objects = new List<SnapshotObject>();
        var counts = new Dictionary<ExGuid, uint>();
        var pending = new Queue<ExGuid>();
        foreach (var root in roots.Values) AddReference(root);
        while (pending.TryDequeue(out var id))
        {
            uint jcid = metadata[id];
            // Desktop OneNote can reopen a section with an empty history container.
            // A linked prior page is a different representation. Do not silently drop it
            // or emit an unverified standalone version graph.
            if (jcid == VersionProxy)
                throw new NotSupportedException("Standalone OneNote export does not support linked prior page versions.");
            if ((jcid & 0xFFE00000) != 0 || (isToc && jcid != TocContainer))
                throw new NotSupportedException("Standalone OneNote export does not support this object class.");

            var obj = data[id];
            var file = (jcid & IsFileData) == 0 ? null :
                ReadFileData(obj, cell, graph.ReadBlobContent(files[id]), ref remainingProperties);
            objects.Add(new(jcid, obj, file));
            // The reference count counts citing objects, even when an object uses
            // the same target in multiple property slots (MS-ONESTORE 2.1.5).
            foreach (var reference in obj.ObjectReferences.Distinct())
                if (!reference.IsNull) AddReference(reference);
        }
        return new(head, roots, objects, counts);

        void AddReference(ExGuid id)
        {
            if (counts.TryGetValue(id, out uint count)) counts[id] = checked(count + 1);
            else
            {
                counts.Add(id, 1);
                pending.Enqueue(id);
            }
        }
    }

    private static FileData ReadFileData(ObjectGroupObject obj, CellId cell, ReadOnlyMemory<byte> blob,
        ref int remainingProperties)
    {
        const uint fileGuid = 0x1C00343E, extension = 0x1C003424, validData = 0x0800343D, invalidData = 0x8800343D;
        var properties = new Dictionary<uint, ReadOnlyMemory<byte>>();
        OneNotePropertySet.Validate(obj, cell, DefaultContext, ref remainingProperties, properties);
        if (properties.ContainsKey(invalidData))
            throw new NotSupportedException("Standalone OneNote export requires a valid file data reference.");
        if (properties.Keys.Any(id => id is not (fileGuid or extension or validData)))
            throw new NotSupportedException("OneNote file data has properties without a standalone declaration field.");

        // The OneNote file-data BLOB body is a Binary Item. Decode its compact
        // length only here because other graph schemas have different BLOB bodies.
        if (!Compact64bitInt.TryDecode(blob.Span, out ulong length, out int prefix) || length != (ulong)(blob.Length - prefix))
            throw new InvalidDataException("The OneNote file data BLOB length does not match its payload.");
        return new(new Guid(properties[fileGuid].Span), properties[extension], blob[prefix..]);
    }

    private static void CheckRootTypes(SortedDictionary<uint, ExGuid> roots, Dictionary<ExGuid, uint> objects,
        ExGuid context, bool isRoot, bool isToc)
    {
        uint Class(uint role) => roots.TryGetValue(role, out var id) ? objects[id] : 0;
        uint content = Class(1), metadata = Class(2), version = Class(4);
        bool valid = isRoot
            ? isToc ? content == TocContainer && roots.Count == 1
                : content == SectionNode && metadata == SectionMetadata && roots.Count == 2
            : content switch
            {
                PageManifest => context.Equals(DefaultContext) && metadata is PageMetadata or ConflictPageMetadata &&
                    version is 0 or VersionMetadata,
                HistoryContent => metadata == HistoryMetadata && version == 0 && context.Equals(HistoryContext),
                _ => false,
            };
        if (!valid)
            throw new NotSupportedException("Standalone OneNote export does not support these object-space root classes.");
    }

    private sealed record FileData(Guid Id, ReadOnlyMemory<byte> Extension, ReadOnlyMemory<byte> Content);
    private sealed record SnapshotObject(uint Jcid, ObjectGroupObject Data, FileData? File);
    private sealed record Revision(ExGuid Id, SortedDictionary<uint, ExGuid> Roots, List<SnapshotObject> Objects,
        Dictionary<ExGuid, uint> ReferenceCounts);
}
