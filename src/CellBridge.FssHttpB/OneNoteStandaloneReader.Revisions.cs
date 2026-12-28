using System.Buffers.Binary;

namespace CellBridge.FssHttpB;

public static partial class OneNoteStandaloneReader
{
    private sealed partial class RevisionStoreInput
    {
        private const uint TocContainer = 0x00020001;
        private const uint IsPropertySet = 0x00020000, IsReadOnly = 0x00100000;
        private const uint OsidStreamNotPresent = 0x80000000, ExtendedStreamsPresent = 0x40000000;
        private static readonly ExGuid HistoryContext = new(1, new("7111497F-1B6B-4209-9491-C98B04CF4C5A"));
        private readonly HashSet<ExGuid> _groupIds = [];
        private long _inspectedBytes;

        private IEnumerable<RootedRevision> ReadRootedSpaces(Dictionary<ExGuid, Chunk> spaceLocations, ExGuid rootSpace)
        {
            var pending = new Queue<CellId>();
            var queued = new HashSet<CellId>();
            var spaces = new Dictionary<ExGuid, ObjectSpace>();
            var revisionOwners = new Dictionary<ExGuid, ExGuid>();
            Enqueue(new(DefaultContext, rootSpace));
            while (pending.TryDequeue(out var cell))
            {
                if (!spaces.TryGetValue(cell.ShortId, out var space))
                {
                    if (!spaceLocations.TryGetValue(cell.ShortId, out var location))
                        throw Invalid("Missing referenced OneNote object space.");
                    space = ReadSpace(cell.ShortId, location);
                    spaces.Add(cell.ShortId, space);
                    foreach (var id in space.Revisions.Keys)
                        if (!revisionOwners.TryAdd(id, cell.ShortId))
                            throw Invalid("A standalone OneNote revision ID belongs to multiple object spaces.");
                }
                if (!space.Active.TryGetValue(cell.LongId, out var revision))
                    throw Invalid("Missing active OneNote revision for a referenced context.");
                var result = ResolveRevision(space, cell, revision, cell.ShortId.Equals(rootSpace));
                foreach (var obj in result.Objects)
                    foreach (var target in obj.CellReferences)
                        if (!target.LongId.IsNull) Enqueue(target);

                yield return result;
            }

            void Enqueue(CellId cell)
            {
                if (!queued.Add(cell)) return;
                VisitReferences();
                if (queued.Count > limits.MaxElements)
                    throw Invalid("Standalone OneNote cell budget exceeded.");
                pending.Enqueue(cell);
            }
        }

        // MS-ONESTORE 2.1.6 and 2.1.10–12. Only the last manifest list and the last
        // binding of each active (role 1) context participate in the import.
        private ObjectSpace ReadSpace(ExGuid spaceId, Chunk location)
        {
            using var manifest = ReadList(location).GetEnumerator();
            if (!manifest.MoveNext()) throw Invalid("Missing OneNote object-space manifest start.");
            Expect(manifest.Current, 0x00C, 0, 20);
            if (!ReadId(new(manifest.Current.Body)).Equals(spaceId))
                throw Invalid("OneNote object-space manifest identity mismatch.");

            Chunk revisionList = default;
            while (manifest.MoveNext())
            {
                Expect(manifest.Current, 0x010, 2, 0);
                revisionList = manifest.Current.Reference;
                _ = Slice(revisionList);
            }

            var nodes = ReadList(revisionList).ToArray();
            Expect(nodes[0], 0x014, 0, 24);
            if (!ReadId(new(nodes[0].Body)).Equals(spaceId))
                throw Invalid("OneNote revision list identity mismatch.");

            var space = new ObjectSpace();
            int index = 1;
            while (index < nodes.Length)
            {
                var node = nodes[index++];
                var body = new BinaryReaderEx(node.Body);
                ExGuid id;
                uint role;
                ExGuid context = DefaultContext;
                if (node.Id is 0x05C or 0x05D)
                {
                    node.Require(0, node.Id == 0x05C ? 24 : 44);
                    id = ReadId(body);
                    role = body.ReadUInt32();
                    if (node.Id == 0x05D) context = ReadContext(body);
                    if (!space.Revisions.ContainsKey(id))
                        throw Invalid("A OneNote revision label references an undefined revision.");
                }
                else
                {
                    int size = node.Id switch
                    {
                        0x01B when isToc => 54,
                        0x01E when !isToc => 46,
                        0x01F when !isToc => 66,
                        _ => throw UnsupportedNode(node.Id),
                    };
                    node.Require(0, size);
                    id = ReadId(body);
                    var baseId = ReadId(body, allowNull: true);
                    if (isToc) body.Skip(8); // Reserved creation timestamp.
                    role = body.ReadUInt32();
                    if (body.ReadUInt16() != 0) throw Unsupported("Encrypted standalone OneNote revisions are unsupported.");
                    if (node.Id == 0x01F) context = ReadContext(body);
                    Revision? dependency = null;
                    if (!baseId.IsNull && !space.Revisions.TryGetValue(baseId, out dependency))
                        throw Invalid("Missing or forward OneNote dependency revision.");
                    var revision = new Revision(dependency);
                    if (revision.Depth > limits.MaxRevisionDepth || !space.Revisions.TryAdd(id, revision))
                        throw Invalid("Duplicate OneNote revision or revision depth budget exceeded.");

                    ReadRevision(nodes, ref index, space, revision);
                }

                if (role > ushort.MaxValue) throw Invalid("Invalid OneNote revision role.");
                if (role == 1) space.Active[context] = id;
            }
            return space;
        }

        private static ExGuid ReadContext(BinaryReaderEx body)
        {
            var context = ReadId(body, allowNull: true);
            return context.IsNull ? DefaultContext : context;
        }

        private void ReadRevision(Node[] nodes, ref int index, ObjectSpace space, Revision revision)
        {
            uint? tocRoot = null;
            var pendingOverrides = new List<Node>();
            ExGuid signature = ExGuid.Null;
            while (index < nodes.Length)
            {
                var node = nodes[index++];
                var body = new BinaryReaderEx(node.Body);
                switch (node.Id)
                {
                    case 0x01C:
                        node.Require(0, 0);
                        if (tocRoot is uint rootId)
                            AddRoot(revision, 1, ResolveRequired(rootId, revision.Table));
                        foreach (var pending in pendingOverrides)
                            ReadOverrides(pending, revision.Table, InitialCrc, validateChecksum: false);
                        return;
                    case 0x05A when !isToc:
                        node.Require(0, 24);
                        var id = ReadId(body);
                        AddRoot(revision, body.ReadUInt32(), id);
                        break;
                    case 0x059 when isToc:
                        node.Require(0, 8);
                        if (tocRoot is not null) throw Invalid("A OneNote TOC requires a single root role.");
                        tocRoot = body.ReadUInt32();
                        CheckRootRole(body.ReadUInt32());
                        break;
                    case 0x021 when isToc:
                    case 0x022 when !isToc:
                        if (revision.Table is not null) throw Invalid("Duplicate OneNote revision GUID table.");
                        revision.Table = ReadTable(node, nodes, ref index, revision.Dependency?.Table);
                        break;
                    case 0x0B0 when !isToc:
                        node.Require(2, 20);
                        if (revision.Table is not null || index == nodes.Length)
                            throw Invalid("Invalid OneNote object group placement.");
                        var (table, crc) = ReadGroup(node.Reference, ReadId(body), space, revision);
                        ReadOverrides(nodes[index++], table, crc, validateChecksum: true);
                        break;
                    case 0x084 when isToc:
                        pendingOverrides.Add(node);
                        break;
                    case 0x084:
                        ReadOverrides(node, revision.Table, InitialCrc, validateChecksum: true);
                        break;
                    case 0x08C when isToc && revision.Table is not null:
                        node.Require(0, 20);
                        signature = ReadId(body, allowNull: true);
                        break;
                    case 0x02D or 0x02E or 0x041 or 0x042 when isToc && revision.Table is not null:
                        _ = ReadDeclaration(node, revision.Table, space, revision, signature);
                        break;
                    case 0x07C:
                        throw Unsupported("Encrypted standalone OneNote revisions are unsupported.");
                    default:
                        throw UnsupportedNode(node.Id);
                }
            }

            throw Invalid("Missing OneNote revision manifest end.");
        }

        private (Dictionary<uint, Guid> Table, uint Crc) ReadGroup(Chunk location, ExGuid groupId, ObjectSpace space, Revision revision)
        {
            if (!_groupIds.Add(groupId)) throw Invalid("Duplicate OneNote object group ID.");
            var nodes = ReadList(location).ToArray();
            Expect(nodes[0], 0x0B4, 0, 20);
            if (!ReadId(new(nodes[0].Body)).Equals(groupId))
                throw Invalid("OneNote object group identity mismatch.");

            int index = 1;
            if (index == nodes.Length) throw Invalid("Missing OneNote object group GUID table.");
            var start = nodes[index++];
            var table = ReadTable(start, nodes, ref index, dependency: null);
            uint crc = InitialCrc;
            ExGuid signature = ExGuid.Null;
            Span<byte> countBytes = stackalloc byte[4];
            while (index < nodes.Length)
            {
                var node = nodes[index++];
                switch (node.Id)
                {
                    case 0x08C:
                        node.Require(0, 20);
                        signature = ReadId(new(node.Body), allowNull: true);
                        break;
                    case 0x0A4 or 0x0A5 or 0x0C4 or 0x0C5 or 0x072 or 0x073:
                        uint count = node.Id is 0x072 or 0x073
                            ? ReadFileDataDeclaration(node, table, space, revision)
                            : ReadDeclaration(node, table, space, revision, signature);
                        BinaryPrimitives.WriteUInt32LittleEndian(countBytes, count);
                        crc = UpdateCrc(crc, countBytes);
                        break;
                    case 0x0B8:
                        node.Require(0, 0);
                        if (index != nodes.Length) throw Invalid("Unexpected nodes after the OneNote object group end.");
                        return (table, crc);
                    default:
                        throw UnsupportedNode(node.Id);
                }
            }

            throw Invalid("Missing OneNote object group end.");
        }

        private Dictionary<uint, Guid> ReadTable(Node start, Node[] nodes, ref int index, Dictionary<uint, Guid>? dependency)
        {
            Expect(start, isToc ? 0x021 : 0x022, 0, isToc ? 1 : 0);

            var table = new Dictionary<uint, Guid>();
            var guids = new HashSet<Guid>();
            while (index < nodes.Length)
            {
                var node = nodes[index++];
                var body = new BinaryReaderEx(node.Body);
                switch (node.Id)
                {
                    case 0x024:
                        node.Require(0, 20);
                        Add(body.ReadUInt32(), ReadGuid(body));
                        break;
                    case 0x025 when isToc:
                        node.Require(0, 8);
                        uint from = body.ReadUInt32();
                        Add(body.ReadUInt32(), GetGuid(dependency, from));
                        break;
                    case 0x026 when isToc:
                        node.Require(0, 12);
                        uint first = body.ReadUInt32(), count = body.ReadUInt32(), firstNew = body.ReadUInt32();
                        if (count == 0 || count > 0xFFFFFF || first >= 0xFFFFFF || firstNew >= 0xFFFFFF ||
                            count > 0xFFFFFF - first || count > 0xFFFFFF - firstNew)
                            throw Invalid("Invalid inherited OneNote GUID table range.");
                        for (uint i = 0; i < count; i++) Add(firstNew + i, GetGuid(dependency, first + i));
                        break;
                    case 0x028:
                        node.Require(0, 0);
                        return table;
                    default:
                        throw UnsupportedNode(node.Id);
                }
            }

            throw Invalid("Missing OneNote GUID table end.");

            void Add(uint entry, Guid guid)
            {
                VisitReferences();
                if (entry >= 0xFFFFFF || guid == Guid.Empty || !table.TryAdd(entry, guid) || !guids.Add(guid))
                    throw Invalid("Invalid or duplicate OneNote GUID table entry.");
            }
        }

        private uint ReadDeclaration(Node node, Dictionary<uint, Guid> table, ObjectSpace space, Revision revision, ExGuid signature)
        {
            if (node.BaseType != 1) throw Invalid("Invalid OneNote object declaration chunk reference.");
            var body = new BinaryReaderEx(node.Body);
            var id = ResolveRequired(body.ReadUInt32(), table);
            uint jcid, flags, count;
            bool readOnly = node.Id is 0x0C4 or 0x0C5;
            bool updatesObject = node.Id is 0x041 or 0x042;
            if (isToc)
            {
                jcid = TocContainer;
                if (updatesObject)
                {
                    uint packed = node.Id == 0x041 ? body.ReadByte() : body.ReadUInt32();
                    flags = packed & 3;
                    count = node.Id == 0x041 ? packed >> 2 : body.ReadUInt32();
                }
                else
                {
                    uint format = body.ReadUInt16();
                    if ((format & 0x3C00) != 0) throw Unsupported("Encrypted OneNote TOC objects are unsupported.");
                    if ((format & 0x3FF) != 1) throw Unsupported("Unsupported standalone OneNote TOC object class.");
                    flags = body.ReadUInt32() & 3;
                    count = node.Id == 0x02D ? body.ReadByte() : body.ReadUInt32();
                }
                if ((flags & 2) != 0) throw Invalid("A standalone OneNote TOC cannot reference another object space.");
            }
            else
            {
                jcid = body.ReadUInt32();
                if ((jcid & 0xFFE90000) != 0 || (jcid & IsPropertySet) == 0)
                    throw Unsupported("Unsupported standalone OneNote object class or file data.");
                if (((jcid & IsReadOnly) != 0) != readOnly)
                    throw Invalid("OneNote read-only declaration disagrees with its object class.");
                flags = (uint)(body.ReadByte() & 3);
                count = node.Id is 0x0A4 or 0x0C4 ? body.ReadByte() : body.ReadUInt32();
            }

            var data = Register(node.Reference, RegionKind.Property);
            if (readOnly)
            {
                var declaredHash = ReadGuid(body);
                // Desktop OneNote can store a distinct declaration hash alongside
                // the hashed chunk list. The independently verified chunk hash
                // still covers every byte of the referenced property set.
                if (!_hashedChunks.Contains(node.Reference) && declaredHash != HashPropertyChunk(node.Reference))
                    throw Invalid("Invalid OneNote read-only object checksum.");
            }
            if (body.Remaining != 0) throw Invalid("Trailing OneNote object declaration data.");

            if (space.Classes.TryGetValue(id, out uint priorClass) && priorClass != jcid)
                throw Invalid("A OneNote object changed its object class.");
            space.Classes.TryAdd(id, jcid);

            if (readOnly) CheckSameData(space.ReadOnlyChunks, id, node.Reference, data);
            if (!signature.IsNull) CheckSameData(space.SignedChunks, (id, signature), node.Reference, data);
            if (!revision.Objects.TryAdd(id, new(jcid, data, flags, table, updatesObject)))
                throw Invalid("Duplicate OneNote object declaration within one revision.");
            return count;
        }

        private void CheckSameData<TKey>(Dictionary<TKey, Chunk> chunks, TKey key, Chunk chunk, ReadOnlyMemory<byte> data)
            where TKey : notnull
        {
            if (chunks.TryAdd(key, chunk) || chunks[key] == chunk) return;
            InspectBytes(data.Length);
            if (!data.Span.SequenceEqual(Slice(chunks[key]).Span))
                throw Invalid("Conflicting data for an immutable OneNote object.");
        }

        private void InspectBytes(int count)
        {
            _inspectedBytes += count;
            if (_inspectedBytes > 2L * MaximumSize) throw Invalid("Standalone OneNote checksum and comparison budget exceeded.");
        }

        // MS-ONESTORE 2.6.10. Overrides update reference counts without changing
        // object bytes. The online snapshot reconstructs reachability from roots.
        private void ReadOverrides(Node node, Dictionary<uint, Guid>? table, uint crc, bool validateChecksum)
        {
            if (node.Id != 0x084 || node.BaseType != 1)
                throw Invalid("Expected OneNote reference-count overrides.");
            if (node.Reference.Nil ? node.Body.Length >= 1024 : !node.Body.IsEmpty)
                throw Invalid("Invalid OneNote reference-count override placement.");
            var data = node.Reference.Nil ? node.Body : Register(node.Reference, RegionKind.RefCounts);
            var reader = new BinaryReaderEx(data);
            uint small = reader.ReadUInt32(), large = reader.ReadUInt32(), expectedCrc = reader.ReadUInt32();
            if ((ulong)small * 5 + (ulong)large * 8 != (ulong)reader.Remaining)
                throw Invalid("Invalid OneNote reference-count override length.");
            VisitReferences(checked((int)(small + large)));
            if (validateChecksum && FinishCrc(UpdateCrc(crc, reader.RemainingSpan)) != expectedCrc)
                throw Invalid("Invalid OneNote reference-count override checksum.");
            var ids = new HashSet<ExGuid>();
            for (uint i = 0; i < small + large; i++)
            {
                var id = ResolveRequired(reader.ReadUInt32(), table);
                if (!ids.Add(id)) throw Invalid("Duplicate OneNote reference-count override.");
                if (i < small) reader.Skip(1);
                else if (reader.ReadUInt32() <= byte.MaxValue)
                    throw Invalid("Invalid large OneNote reference-count override.");
            }
        }

        private static Guid GetGuid(Dictionary<uint, Guid>? table, uint index) =>
            table is not null && table.TryGetValue(index, out var guid) ? guid :
                throw Invalid("Unresolved standalone OneNote GUID table index.");

        private static ExGuid Resolve(uint compact, Dictionary<uint, Guid>? table) =>
            compact == 0 ? ExGuid.Null : new(compact & 0xFF, GetGuid(table, compact >> 8));

        private static ExGuid ResolveRequired(uint compact, Dictionary<uint, Guid>? table) =>
            compact == 0 ? throw Invalid("Unexpected null standalone OneNote CompactID.") : Resolve(compact, table);

        private void CheckRootRole(uint role)
        {
            if (role == 3) throw Unsupported("Encrypted standalone OneNote roots are unsupported.");
            if (role is < 1 or > 4 || (isToc && role != 1))
                throw Unsupported("Unsupported standalone OneNote root role.");
        }

        private void AddRoot(Revision revision, uint role, ExGuid id)
        {
            CheckRootRole(role);
            if (!revision.Roots.TryAdd(role, id) || revision.Roots.Values.Count(root => root.Equals(id)) != 1)
                throw Invalid("Duplicate standalone OneNote revision root.");
        }

        private sealed class ObjectSpace
        {
            internal readonly Dictionary<ExGuid, Revision> Revisions = [];
            internal readonly Dictionary<ExGuid, ExGuid> Active = [];
            internal readonly Dictionary<ExGuid, uint> Classes = [];
            internal readonly Dictionary<ExGuid, InlineFile> InlineFiles = [];
            internal readonly Dictionary<ExGuid, Chunk> ReadOnlyChunks = [];
            internal readonly Dictionary<(ExGuid, ExGuid), Chunk> SignedChunks = [];
        }

        private sealed class Revision(Revision? dependency)
        {
            internal Revision? Dependency { get; } = dependency;
            internal int Depth { get; } = (dependency?.Depth ?? 0) + 1;
            internal Dictionary<uint, Guid>? Table;
            internal readonly Dictionary<uint, ExGuid> Roots = [];
            internal readonly Dictionary<ExGuid, Declaration> Objects = [];
        }

        private sealed record Declaration(uint Jcid, ReadOnlyMemory<byte> Data, uint Flags,
            Dictionary<uint, Guid> Table, bool UpdatesObject, InlineFile? File = null);
    }
}
