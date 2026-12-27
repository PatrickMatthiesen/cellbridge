using System.Buffers.Binary;
using System.Security.Cryptography;

namespace CellBridge.FssHttpB;

/// <summary>Imports the committed, rooted content of a standalone OneNote revision store.</summary>
public static partial class OneNoteStandaloneReader
{
    private const int HeaderSize = 1024;
    private const int MaximumSize = 128 * 1024 * 1024;
    private static readonly Guid SectionFileType = new("7B5C52E4-D88C-4DA7-AEB1-5378D02996D3");
    private static readonly Guid TocFileType = new("43FF2FA1-EFD9-4C76-9EE2-10EA5722765F");
    private static readonly Guid RevisionStoreFormat = new("109ADD3F-911B-49F5-A5D0-1791EDC8AED8");
    private static readonly ExGuid DefaultContext = new(1, new("84DEFAB9-AAA3-4A0D-A3A8-520C77AC7073"));

    /// <summary>Reads an unencrypted .one section or .onetoc2 table of contents into an online cell graph.</summary>
    /// <remarks>The filename identifies the expected kind. The graph preserves the stored header identity and name CRC.
    /// Each reachable context contains its effective objects and roots from the latest committed active revision.
    /// Supported inline file data is preserved without opening external references.</remarks>
    /// <exception cref="InvalidDataException">Malformed data, a mismatched file kind, or exceeded import limits.</exception>
    /// <exception cref="NotSupportedException">Encryption, external file data, or another unsupported representation.</exception>
    public static GenericPartitionGraphSnapshot Read(ReadOnlyMemory<byte> bytes, string fileName, GenericGraphLimits? limits = null)
    {
        ArgumentNullException.ThrowIfNull(fileName);
        string extension = Path.GetExtension(fileName);
        bool isToc = extension.Equals(".onetoc2", StringComparison.OrdinalIgnoreCase);
        if ((!isToc && !extension.Equals(".one", StringComparison.OrdinalIgnoreCase)) ||
            fileName.AsSpan(0, fileName.Length - extension.Length).IsWhiteSpace() ||
            fileName.IndexOfAny(['/', '\\', ':', '*', '?', '"', '<', '>', '|']) >= 0 ||
            fileName.Any(char.IsControl))
            throw new ArgumentException("Expected a OneNote leaf filename ending in .one or .onetoc2.", nameof(fileName));

        limits ??= new();
        if (limits.MaxElements <= 0 || limits.MaxPayloadBytes < 0 || limits.MaxRevisionDepth <= 0 ||
            limits.MaxObjectVisits <= 0 || limits.MaxReferenceVisits <= 0)
            throw new ArgumentOutOfRangeException(nameof(limits));
        if (bytes.Length is < HeaderSize or > MaximumSize)
            throw Invalid("Standalone OneNote input must be between 1024 bytes and 128 MiB.");

        try
        {
            return new RevisionStoreInput(bytes, isToc, limits).Read();
        }
        catch (Exception error) when (error is EndOfStreamException or OverflowException)
        {
            throw new InvalidDataException("Truncated or oversized standalone OneNote record.", error);
        }
    }

    private sealed partial class RevisionStoreInput(ReadOnlyMemory<byte> file, bool isToc, GenericGraphLimits limits)
    {
        private readonly Dictionary<uint, uint> _nodeCounts = [];
        private readonly HashSet<uint> _listIds = [];
        private readonly Dictionary<int, Region> _regions = [];
        private readonly HashSet<Chunk> _hashedChunks = [];
        private readonly Dictionary<Chunk, Guid> _computedHashes = [];
        private int _nodeVisits, _referenceVisits;
        private long _rootedPropertyBytes;

        internal GenericPartitionGraphSnapshot Read()
        {
            var reader = new BinaryReaderEx(file[..HeaderSize]);
            var type = ReadGuid(reader);
            if (type != (isToc ? TocFileType : SectionFileType))
                throw Invalid("The standalone OneNote file type disagrees with the filename.");
            var fileId = ReadGuid(reader);
            reader.Skip(16); // Legacy file version.
            if (ReadGuid(reader) != RevisionStoreFormat)
                throw Invalid("Invalid standalone OneNote format identifier.");
            uint version = isToc ? 0x1Bu : 0x2Au;
            for (int i = 0; i < 4; i++)
                if (reader.ReadUInt32() != version)
                    throw Unsupported("Unsupported standalone OneNote version.");
            reader.Skip(16); // Legacy chunk references.
            uint transactions = reader.ReadUInt32();
            reader.Skip(28);
            var ancestorId = ReadGuid(reader);
            uint nameCrc = reader.ReadUInt32();
            var hashed = ReadChunk(reader);
            var log = ReadChunk(reader);
            var root = ReadChunk(reader);
            var free = ReadChunk(reader);
            if (reader.ReadUInt64() != (ulong)file.Length || fileId == Guid.Empty || fileId == ancestorId)
                throw Invalid("Invalid standalone OneNote header length or identity.");
            if (!free.Absent) _ = Slice(free); // Free space is outside the rooted snapshot.

            ReadTransactions(log, transactions);
            if (!hashed.Absent) ReadHashedChunks(hashed);

            var spaces = new Dictionary<ExGuid, Chunk>();
            ExGuid? rootSpace = null;
            Chunk? fileDataStore = null;
            foreach (var node in ReadList(root))
            {
                var body = new BinaryReaderEx(node.Body);
                switch (node.Id)
                {
                    case 0x004:
                        node.Require(0, 20);
                        if (rootSpace is not null) throw Invalid("Duplicate OneNote root object space.");
                        rootSpace = ReadId(body);
                        break;
                    case 0x008:
                        node.Require(2, 20);
                        _ = Slice(node.Reference);
                        if (!spaces.TryAdd(ReadId(body), node.Reference))
                            throw Invalid("Duplicate OneNote object space.");
                        break;
                    case 0x090:
                        node.Require(2, 0);
                        if (isToc) throw Unsupported("OneNote TOC file data stores are unsupported.");
                        if (fileDataStore is not null) throw Invalid("Duplicate standalone OneNote file data store.");
                        fileDataStore = node.Reference;
                        break;
                    default:
                        throw UnsupportedNode(node.Id);
                }
            }
            if (rootSpace is null || !spaces.ContainsKey(rootSpace) || (isToc && spaces.Count != 1))
                throw Invalid("Invalid standalone OneNote root object space.");
            if (fileDataStore is Chunk location) ReadFileDataStore(location);

            var graph = BuildGraph(new(fileId, ancestorId, version, nameCrc), rootSpace, ReadRootedSpaces(spaces, rootSpace));
            CheckRegionOverlaps();
            _ = OneNoteOnlineStore.Read(graph, OneNoteOnlineReadProfile.OneDrive);
            return graph;
        }

        // MS-ONESTORE 2.3.3 and note 8. Desktop OneNote carries its running CRC
        // through preceding entries and sentinels. An uncommitted suffix is ignored.
        private void ReadTransactions(Chunk chunk, uint transactions)
        {
            if (transactions == 0) throw Invalid("The OneNote transaction log has no committed transaction.");
            uint crc = InitialCrc, transactionCrc = InitialCrc;
            bool runningChecksum = true, individualChecksum = !isToc;
            while (true)
            {
                var fragment = Register(chunk, RegionKind.Transaction);
                if (fragment.Length < 20)
                    throw Invalid("Invalid OneNote transaction fragment length.");

                var entries = new BinaryReaderEx(fragment[..^12]);
                while (entries.Remaining >= 8)
                {
                    VisitNode();
                    var entry = entries.ReadMemory(8);
                    uint id = BinaryPrimitives.ReadUInt32LittleEndian(entry.Span);
                    uint count = BinaryPrimitives.ReadUInt32LittleEndian(entry.Span[4..]);
                    if (id == 1)
                    {
                        runningChecksum &= count == FinishCrc(crc);
                        individualChecksum &= count == FinishCrc(transactionCrc);
                        if (!runningChecksum && !individualChecksum) throw Invalid("Invalid OneNote transaction checksum.");
                        if (--transactions == 0) return;
                        transactionCrc = InitialCrc;
                    }
                    else
                    {
                        // Desktop first commits some newly allocated lists at zero nodes.
                        if (id < 16 || count > limits.MaxObjectVisits ||
                            (_nodeCounts.TryGetValue(id, out uint previous) && count <= previous))
                            throw Invalid("Invalid OneNote committed file node count.");
                        _nodeCounts[id] = count;
                        if (individualChecksum) transactionCrc = UpdateCrc(transactionCrc, entry.Span);
                    }
                    if (runningChecksum) crc = UpdateCrc(crc, entry.Span);
                }
                // Desktop can allocate the fragment on an 8-byte boundary.
                if (entries.Remaining != 0 &&
                    (entries.Remaining != 4 || entries.ReadUInt32() != 0))
                    throw Invalid("Invalid OneNote transaction fragment padding.");
                chunk = ReadChunk(new(fragment[^12..]));
            }
        }

        private void ReadHashedChunks(Chunk chunk)
        {
            foreach (var node in ReadList(chunk))
            {
                Expect(node, 0x0C2, 1, 16);
                var hash = ReadGuid(new(node.Body));
                if (hash != HashPropertyChunk(node.Reference) || !_hashedChunks.Add(node.Reference))
                    throw Invalid("Invalid or duplicate OneNote hashed chunk descriptor.");
            }
        }

        // MS-ONESTORE 2.4. The latest committed size bounds the file node list,
        // even if a writer had already appended more nodes or linked another fragment.
        private IEnumerable<Node> ReadList(Chunk chunk)
        {
            uint listId = 0, sequence = 0, remaining = 0;
            while (true)
            {
                var fragment = Register(chunk, RegionKind.NodeFragment);
                if (fragment.Length < 36)
                    throw Invalid("Truncated OneNote file node list fragment.");
                var header = new BinaryReaderEx(fragment[..16]);
                if (header.ReadUInt64() != 0xA4567AB1F5F7F4C4ul ||
                    BinaryPrimitives.ReadUInt64LittleEndian(fragment.Span[^8..]) != 0x8BC215C38233BA4Bul)
                    throw Invalid("Invalid OneNote file node list signature.");
                uint currentId = header.ReadUInt32();
                if (sequence == 0)
                {
                    if (!_listIds.Add(currentId) || !_nodeCounts.TryGetValue(currentId, out remaining) || remaining == 0)
                        throw Invalid("Duplicate or uncommitted OneNote file node list.");
                    listId = currentId;
                }
                if (currentId != listId || header.ReadUInt32() != sequence++)
                    throw Invalid("Invalid OneNote file node list sequence.");

                var nodes = new BinaryReaderEx(fragment[16..^20]);
                while (nodes.Remaining >= 4)
                {
                    uint tag = nodes.ReadUInt32();
                    int size = (int)((tag >> 10) & 0x1FFF);
                    int id = (int)(tag & 0x3FF);
                    int baseType = (int)((tag >> 27) & 0xF);
                    if (size < 4 || (tag & 0x80000000) == 0 || baseType > 2)
                        throw Invalid("Invalid OneNote file node header.");
                    var body = nodes.ReadMemory(size - 4);
                    if (id == 0xFF)
                    {
                        if (baseType != 0 || !body.IsEmpty)
                            throw Invalid("Invalid OneNote file node list terminator.");
                        break;
                    }
                    VisitNode();
                    var payload = new BinaryReaderEx(body);
                    var reference = baseType == 0 ? default : ReadNodeChunk(payload, tag);
                    yield return new(id, baseType, reference, body[payload.Position..]);
                    if (--remaining == 0) yield break;
                }
                chunk = ReadChunk(new(fragment[^20..^8]));
            }
        }

        private static Chunk ReadNodeChunk(BinaryReaderEx reader, uint tag)
        {
            uint stpFormat = (tag >> 23) & 3;
            ulong offset = stpFormat switch
            {
                0 => reader.ReadUInt64(),
                2 => reader.ReadUInt16(),
                _ => reader.ReadUInt32(),
            };
            ulong nil = stpFormat switch { 0 => ulong.MaxValue, 2 => ushort.MaxValue, _ => uint.MaxValue };
            uint cbFormat = (tag >> 25) & 3;
            ulong length = cbFormat switch
            {
                0 => reader.ReadUInt32(),
                1 => reader.ReadUInt64(),
                2 => (ulong)reader.ReadByte() * 8,
                _ => (ulong)reader.ReadUInt16() * 8,
            };
            if (offset == nil && length == 0) return new(ulong.MaxValue, 0);
            return new(stpFormat >= 2 ? offset * 8 : offset, length);
        }

        private ReadOnlyMemory<byte> Slice(Chunk chunk)
        {
            if (chunk.Offset < HeaderSize || chunk.Offset >= (ulong)file.Length ||
                chunk.Length == 0 || chunk.Length > (ulong)file.Length - chunk.Offset)
                throw Invalid("Standalone OneNote chunk is outside the file.");
            return file.Slice((int)chunk.Offset, (int)chunk.Length);
        }

        private ReadOnlyMemory<byte> Register(Chunk chunk, RegionKind kind)
        {
            var data = Slice(chunk);
            int start = (int)chunk.Offset;
            var region = new Region(start, start + data.Length, kind);
            if (!_regions.TryAdd(start, region) && (kind != RegionKind.Property || _regions[start] != region))
                throw Invalid("Repeated or conflicting standalone OneNote chunk.");
            return data;
        }

        private void CheckRegionOverlaps()
        {
            int end = HeaderSize;
            foreach (var region in _regions.Values.OrderBy(region => region.Start))
            {
                if (region.Start < end) throw Invalid("Overlapping standalone OneNote chunks.");
                end = region.End;
            }
        }

        private Guid HashPropertyChunk(Chunk chunk)
        {
            if (_computedHashes.TryGetValue(chunk, out var hash)) return hash;
            var data = Register(chunk, RegionKind.Property);
            InspectBytes(data.Length);
            hash = new Guid(MD5.HashData(data.Span)); // MS-ONESTORE wire checksum.
            _computedHashes.Add(chunk, hash);
            return hash;
        }

        private uint InitialCrc => isToc ? 0 : uint.MaxValue;
        private uint FinishCrc(uint crc) => isToc ? crc : ~crc;

        private uint UpdateCrc(uint crc, ReadOnlySpan<byte> bytes)
        {
            foreach (byte value in bytes)
            {
                crc ^= isToc ? (uint)value << 24 : value;
                for (int bit = 0; bit < 8; bit++)
                    crc = isToc ? (crc << 1) ^ ((crc & 0x80000000) == 0 ? 0u : 0xAFu)
                        : (crc >> 1) ^ ((crc & 1) == 0 ? 0u : 0xEDB88320u);
            }
            return crc;
        }

        private void VisitNode()
        {
            if (_nodeVisits >= limits.MaxObjectVisits)
                throw Invalid("Standalone OneNote node and object traversal budget exceeded.");
            _nodeVisits++;
        }

        private void VisitReferences(int count = 1)
        {
            if (count > limits.MaxReferenceVisits - _referenceVisits)
                throw Invalid("Standalone OneNote reference traversal budget exceeded.");
            _referenceVisits += count;
        }
    }

    private static Guid ReadGuid(BinaryReaderEx reader) => new(reader.ReadMemory(16).Span);

    private static ExGuid ReadId(BinaryReaderEx reader, bool allowNull = false)
    {
        var guid = ReadGuid(reader);
        uint value = reader.ReadUInt32();
        if (guid == Guid.Empty && (!allowNull || value != 0))
            throw Invalid("Invalid standalone OneNote extended GUID.");
        return new(value, guid);
    }

    private static Chunk ReadChunk(BinaryReaderEx reader) => new(reader.ReadUInt64(), reader.ReadUInt32());

    private static void Expect(Node node, int id, int baseType, int length)
    {
        if (node.Id != id) throw Invalid($"Expected standalone OneNote file node 0x{id:X3}.");
        node.Require(baseType, length);
    }

    private static InvalidDataException Invalid(string message) => new(message);
    private static NotSupportedException Unsupported(string message) => new(message);
    private static NotSupportedException UnsupportedNode(int id) => Unsupported($"Unsupported standalone OneNote file node 0x{id:X3}.");

    private readonly record struct Chunk(ulong Offset, ulong Length)
    {
        internal bool Nil => Offset == ulong.MaxValue && Length == 0;
        internal bool Absent => Nil || (Offset == 0 && Length == 0);
    }

    private enum RegionKind { Transaction, NodeFragment, Property, RefCounts, FileData }
    private readonly record struct Region(int Start, int End, RegionKind Kind);

    private readonly record struct Node(int Id, int BaseType, Chunk Reference, ReadOnlyMemory<byte> Body)
    {
        internal void Require(int baseType, int length)
        {
            if (BaseType != baseType || Body.Length != length)
                throw Invalid($"Invalid standalone OneNote file node 0x{Id:X3} layout.");
        }
    }
}
