using System.Buffers;
using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;
using DeferredBlobInfo = CellBridge.FssHttpB.GenericPartitionGraphSnapshot.DeferredBlobInfo;

namespace CellBridge.FssHttpB;

public static partial class OneNoteStandaloneWriter
{
    private sealed class RevisionStoreOutput(bool isToc, Guid versionSeed, Stream? deferredSource = null) : IDisposable
    {
        private const int HeaderSize = 1024, MaximumSize = 128 * 1024 * 1024;
        private const int FragmentOverhead = 36, FragmentNodeBytes = 4096 - FragmentOverhead - 4;
        private const int FileDataHeaderSize = 36;
        private const uint OsidStreamNotPresent = 0x80000000, ExtendedStreamsPresent = 0x40000000;
        private static readonly Guid SectionFileType = new("7B5C52E4-D88C-4DA7-AEB1-5378D02996D3");
        private static readonly Guid TocFileType = new("43FF2FA1-EFD9-4C76-9EE2-10EA5722765F");
        private static readonly Guid RevisionStoreFormat = new("109ADD3F-911B-49F5-A5D0-1791EDC8AED8");
        private static readonly Guid FileDataHeader = new("BDE316E7-2665-4511-A4C4-8D4D0B7A9EAC");
        private static readonly Guid FileDataFooter = new("71FBA722-0F79-4A0B-BB13-899256426B24");
        private static readonly Chunk Nil = new(ulong.MaxValue, 0);

        private readonly MemoryStream _metadata = new();
        private readonly List<OneNoteStandaloneDocument.Segment> _payloads = [];
        private readonly Dictionary<ExGuid, ObjectSpace> _spaces = [];
        private readonly Dictionary<Guid, uint> _guidIndices = [];
        private readonly Dictionary<Guid, (Chunk Location, FileContent Content)> _fileData = [];
        private readonly HashSet<(Guid Id, FileContent Content)> _seenFileData = [];
        private readonly HashSet<FileContent> _pendingEnvelopeVerifications = [];
        private readonly List<(FileContent Left, FileContent Right)> _pendingFileComparisons = [];
        private readonly Dictionary<long, List<DeferredBlobInfo>> _duplicateEnvelopes = [];
        private readonly List<uint> _nodeCounts = [];
        private long _position = HeaderSize;
        private uint _idOrdinal;

        internal void AddRevision(CellId cell, Revision revision)
        {
            if (!_spaces.TryGetValue(cell.ShortId, out var space))
            {
                space = new();
                _spaces.Add(cell.ShortId, space);
                space.Nodes.Add(Node(0x014, w => { WriteId(w, cell.ShortId); w.Write(0u); }));
            }
            bool isDefault = cell.LongId.Equals(DefaultContext);
            if (!space.Revisions.Add(revision.Id))
            {
                space.Nodes.Add(Node(isDefault ? 0x05Cu : 0x05Du, w =>
                {
                    WriteId(w, revision.Id);
                    w.Write(1u);
                    if (!isDefault) WriteId(w, cell.LongId);
                }));
                return;
            }

            // MS-ONESTORE 2.5.6–8. Each emitted revision contains its resolved snapshot.
            space.Nodes.Add(Node(isToc ? 0x01Bu : isDefault ? 0x01Eu : 0x01Fu, w =>
            {
                WriteId(w, revision.Id);
                WriteId(w, ExGuid.Null);
                if (isToc) w.Write(0ul); // Reserved creation time in RevisionManifestStart4FND.
                w.Write(1u); // Active revision role.
                w.Write((ushort)0); // Unencrypted.
                if (!isDefault) WriteId(w, cell.LongId);
            }));

            var table = new Dictionary<Guid, uint>();
            var declarations = new List<byte[]>(revision.Objects.Count);
            uint refCountCrc = uint.MaxValue;
            Span<byte> countBytes = stackalloc byte[sizeof(uint)];
            foreach (var obj in revision.Objects)
            {
                uint count = revision.ReferenceCounts[obj.Data.ObjectGuid];
                Chunk chunk = default;
                if (obj.File is { } file)
                {
                    declarations.Add(DeclareFileData(obj.Jcid, CompactId(obj.Data.ObjectGuid, table), count, file));
                    WriteFileData(file);
                }
                else
                {
                    var (location, hasOids, hasSpaces) = WritePropertySet(cell, obj.Data, table);
                    chunk = location;
                    // Wire checksum, MS-ONESTORE 2.5.29–30.
                    byte[]? hash = (obj.Jcid & IsReadOnly) == 0 ? null : MD5.HashData(Bytes(chunk));
                    declarations.Add(DeclareObject(obj.Jcid, CompactId(obj.Data.ObjectGuid, table), chunk, count, hasOids, hasSpaces, hash));
                }
                CheckDeclaration(space, obj, chunk);

                BinaryPrimitives.WriteUInt32LittleEndian(countBytes, count);
                if (!isToc) refCountCrc = UpdateCrc(refCountCrc, countBytes, isToc: false);
            }

            if (isToc)
            {
                AddGlobalIdTable(space.Nodes, table);
                space.Nodes.AddRange(declarations);
            }
            else
            {
                // MS-ONESTORE 2.1.9 and 2.1.13. A group reference is followed by
                // its reference count checksum, with no overrides for a base revision.
                var group = new ExGuid(1, NextId());
                var nodes = new List<byte[]> { Node(0x0B4, w => WriteId(w, group)) };
                AddGlobalIdTable(nodes, table);
                nodes.AddRange(declarations);
                nodes.Add(Node(0x0B8));
                var groupList = WriteList(nodes);
                space.Nodes.Add(Node(0x0B0, w => { WriteChunkRef(w, groupList); WriteId(w, group); }, baseType: 2));
                space.Nodes.Add(Node(0x084, w =>
                {
                    WriteChunkRef(w, Nil);
                    w.Write(0u);
                    w.Write(0u);
                    w.Write(~refCountCrc);
                }, baseType: 1));
            }

            foreach (var (role, id) in revision.Roots)
                space.Nodes.Add(Node(isToc ? 0x059u : 0x05Au, w =>
                {
                    if (isToc) w.Write(CompactId(id, table));
                    else WriteId(w, id);
                    w.Write(role);
                }));
            space.Nodes.Add(Node(0x01C));
        }

        internal OneNoteStandaloneDocument Finish(OneNoteOnlineHeader header, ExGuid rootSpace)
        {
            using var writer = new BinaryWriter(_metadata, Encoding.UTF8, leaveOpen: true);
            var rootNodes = new List<byte[]> { SpaceReference(rootSpace), Node(0x004, w => WriteId(w, rootSpace)) };
            foreach (var id in _spaces.Keys)
                if (!id.Equals(rootSpace)) rootNodes.Add(SpaceReference(id));
            if (_fileData.Count != 0)
            {
                var dataList = WriteList(_fileData.Select(item => Node(0x094, w =>
                {
                    WriteChunkRef(w, item.Value.Location);
                    WriteGuid(w, item.Key);
                }, baseType: 1)).ToList());
                rootNodes.Add(Node(0x090, w => WriteChunkRef(w, dataList), baseType: 2));
            }
            var root = WriteList(rootNodes);

            // MS-ONESTORE 2.3.3. Commit every node list in a single transaction.
            var transaction = BeginChunk(8L * (_nodeCounts.Count + 1) + 12);
            for (int i = 0; i < _nodeCounts.Count; i++)
            {
                writer.Write((uint)i + 16);
                writer.Write(_nodeCounts[i]);
            }
            var entries = Bytes(transaction with { Length = checked((uint)_nodeCounts.Count * 8) });
            uint crc = UpdateCrc(isToc ? 0 : uint.MaxValue, entries, isToc);
            writer.Write(1u); // Transaction sentinel.
            writer.Write(isToc ? crc : ~crc);
            WriteChunkRef(writer, Nil);

            var headerBytes = new byte[HeaderSize];
            using var headerStream = new MemoryStream(headerBytes, writable: true);
            using var headerWriter = new BinaryWriter(headerStream);
            // MS-ONESTORE 2.3.1. Version fields describe the standalone layout.
            WriteGuid(headerWriter, isToc ? TocFileType : SectionFileType);
            WriteGuid(headerWriter, header.FileId);
            WriteGuid(headerWriter, Guid.Empty); // Legacy file version.
            WriteGuid(headerWriter, RevisionStoreFormat);
            for (int i = 0; i < 4; i++) headerWriter.Write(isToc ? 0x1Bu : 0x2Au);
            headerWriter.Write(0ul); // Legacy free chunk list.
            headerWriter.Write(uint.MaxValue); headerWriter.Write(0u); // Legacy transaction log, fcrNil.
            headerWriter.Write(1u); // cTransactionsInLog.
            headerWriter.Write(0u); headerWriter.Write(0ul); // Legacy file length and placeholder.
            headerWriter.Write(uint.MaxValue); headerWriter.Write(0u); // Legacy root, fcrNil.
            headerWriter.Write(0ul); // Legacy free space plus four flags.
            WriteGuid(headerWriter, header.AncestorFileId);
            headerWriter.Write(header.NameCrc);
            WriteChunkRef(headerWriter, Nil); // No optional hashed chunk list.
            WriteChunkRef(headerWriter, transaction);
            WriteChunkRef(headerWriter, root);
            WriteChunkRef(headerWriter, Nil); // No unallocated chunks.
            headerWriter.Write((ulong)_position);
            headerWriter.Write(0ul); // Free space.
            WriteGuid(headerWriter, NextId()); // New file version for this transaction.
            headerWriter.Write(1ul); // File version generation.
            WriteGuid(headerWriter, NextId()); // Deny-read version.

            // Metadata fills each gap between payloads, including file data framing.
            var segments = new OneNoteStandaloneDocument.Segment[2 + 2 * _payloads.Count];
            segments[0] = new(0, headerBytes);
            var metadata = _metadata.GetBuffer().AsMemory(0, (int)_metadata.Length);
            long offset = HeaderSize;
            for (int i = 0; i < _payloads.Count; i++)
            {
                var payload = _payloads[i];
                int length = (int)(payload.Offset - offset);
                segments[2 * i + 1] = new(offset, metadata[..length]);
                segments[2 * i + 2] = _duplicateEnvelopes.TryGetValue(payload.Offset, out var duplicates)
                    ? payload with { DuplicateEnvelopes = duplicates.ToArray() }
                    : payload;
                metadata = metadata[length..];
                offset = payload.End;
            }
            segments[^1] = new(offset, metadata);
            return new(segments, _position, deferredSource);

            byte[] SpaceReference(ExGuid id)
            {
                var revisions = WriteList(_spaces[id].Nodes);
                var manifest = WriteList([
                    Node(0x00C, w => WriteId(w, id)),
                    Node(0x010, w => WriteChunkRef(w, revisions), baseType: 2),
                ]);
                return Node(0x008, w => { WriteChunkRef(w, manifest); WriteId(w, id); }, baseType: 2);
            }
        }

        private void CheckDeclaration(ObjectSpace space, SnapshotObject obj, Chunk chunk)
        {
            if (space.Declarations.TryGetValue(obj.Data.ObjectGuid, out var previous))
            {
                if (previous.Jcid != obj.Jcid ||
                    ((obj.Jcid & IsReadOnly) != 0 && !Bytes(previous.Chunk).SequenceEqual(Bytes(chunk))) ||
                    (obj.File is { } file && (previous.File!.Id != file.Id ||
                        !previous.File.Extension.Span.SequenceEqual(file.Extension.Span))))
                    throw new NotSupportedException("OneNote object declarations disagree across exported contexts.");
            }
            else space.Declarations.Add(obj.Data.ObjectGuid, (obj.Jcid, chunk, obj.File));
        }

        private static byte[] DeclareFileData(uint jcid, uint id, uint count, FileData file)
        {
            byte[] target = Encoding.Unicode.GetBytes($"<ifndf>{file.Id:B}");
            bool large = count > byte.MaxValue;
            int fixedSize = 4 + 8 + (large ? 4 : 1) + 8 + target.Length;
            if (file.Extension.Length > 0x1FFF - fixedSize)
                throw new NotSupportedException("The OneNote file data extension exceeds the standalone FileNode size.");

            // MS-ONESTORE 2.5.27/28 and 2.2.3. The declaration holds counted
            // UTF-16 strings. The target GUID addresses an inline store object.
            return Node(large ? 0x073u : 0x072u, w =>
            {
                w.Write(id);
                w.Write(jcid);
                if (large) w.Write(count);
                else w.Write((byte)count);
                w.Write((uint)target.Length / 2);
                w.Write(target);
                w.Write((uint)file.Extension.Length / 2);
                w.Write(file.Extension.Span);
            });
        }

        private void WriteFileData(FileData file)
        {
            // Compare only once per distinct graph BLOB slice that claims this GUID.
            if (!_seenFileData.Add((file.Id, file.Content))) return;
            if (_fileData.TryGetValue(file.Id, out var existing))
            {
                var previous = existing.Content;
                var current = file.Content;
                if (previous.Length != current.Length) throw ConflictingFileData();
                if (!previous.OffsetVerified) _pendingEnvelopeVerifications.Add(previous);
                if (!current.OffsetVerified) _pendingEnvelopeVerifications.Add(current);

                if (current.Envelope is { } duplicate &&
                    (previous.Envelope is not { } primary || !primary.Id.Equals(duplicate.Id)))
                {
                    long offset = (long)existing.Location.Offset + FileDataHeaderSize;
                    if (!_duplicateEnvelopes.TryGetValue(offset, out var duplicates))
                        _duplicateEnvelopes.Add(offset, duplicates = []);
                    duplicates.Add(duplicate);
                }

                if (previous.Envelope is null && current.Envelope is null)
                {
                    if (!previous.Memory.Span.SequenceEqual(current.Memory.Span)) throw ConflictingFileData();
                }
                else if (previous.Length != 0 && (previous.Envelope is not { } left || current.Envelope is not { } right ||
                    left.PayloadLength != right.PayloadLength || !left.Sha256.AsSpan().SequenceEqual(right.Sha256)))
                {
                    // Different wire encodings can contain byte-identical file data.
                    _pendingFileComparisons.Add((previous, current));
                }
                return;
            }

            // MS-ONESTORE 2.6.13. The stored length excludes padding and the
            // chunk ends on an 8-byte boundary.
            int alignment = (int)(-_position & 7);
            long unpadded = FileDataHeaderSize + (long)file.Content.Length + 16;
            int padding = (int)(-unpadded & 7);
            var reservation = BeginChunk(alignment + unpadded + padding);
            using var writer = new BinaryWriter(_metadata, Encoding.UTF8, leaveOpen: true);
            for (int i = 0; i < alignment; i++) writer.Write((byte)0);
            var chunk = new Chunk(reservation.Offset + (uint)alignment, reservation.Length - (uint)alignment);
            WriteGuid(writer, FileDataHeader);
            writer.Write((ulong)file.Content.Length);
            writer.Write(0u);
            writer.Write(0ul);
            var content = file.Content;
            // An empty payload can still have a primary or duplicate deferred envelope to verify.
            if (content.Length != 0 || deferredSource is not null)
                _payloads.Add(new((long)chunk.Offset + FileDataHeaderSize, content.Length,
                    content.Memory, content.StreamOffset, content.Envelope, content.OffsetVerified));
            for (int i = 0; i < padding; i++) writer.Write((byte)0);
            WriteGuid(writer, FileDataFooter);
            _fileData.Add(file.Id, (chunk, file.Content));
        }

        internal async ValueTask VerifyFileDataAsync(CancellationToken cancellationToken)
        {
            if (_pendingEnvelopeVerifications.Count != 0)
            {
                var prefixBuffer = new byte[DeferredBlobProbeSize];
                foreach (var content in _pendingEnvelopeVerifications)
                {
                    var envelope = content.Envelope!;
                    var prefix = prefixBuffer.AsMemory(0, Math.Min(prefixBuffer.Length, envelope.PayloadLength));
                    deferredSource!.Position = envelope.PayloadOffset;
                    try { await deferredSource.ReadExactlyAsync(prefix, cancellationToken).ConfigureAwait(false); }
                    catch (EndOfStreamException ex) { throw new InvalidDataException("Incomplete OneNote BLOB envelope.", ex); }
                    VerifyDeferredBlobFileDataOffset(prefix, envelope, content.StreamOffset, content.Length);
                }
            }
            if (_pendingFileComparisons.Count == 0) return;

            const int chunkSize = 64 * 1024;
            var buffer = ArrayPool<byte>.Shared.Rent(2 * chunkSize);
            try
            {
                foreach (var (left, right) in _pendingFileComparisons)
                {
                    for (int offset = 0; offset < left.Length;)
                    {
                        int count = Math.Min(left.Length - offset, chunkSize);
                        var a = await ReadPartAsync(left, offset, buffer.AsMemory(0, count)).ConfigureAwait(false);
                        var b = await ReadPartAsync(right, offset, buffer.AsMemory(chunkSize, count)).ConfigureAwait(false);
                        if (!a.Span.SequenceEqual(b.Span)) throw ConflictingFileData();
                        offset += count;
                    }
                }
            }
            finally
            {
                ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
            }

            async ValueTask<ReadOnlyMemory<byte>> ReadPartAsync(FileContent content, int offset, Memory<byte> slice)
            {
                if (content.StreamOffset < 0) return content.Memory.Slice(offset, slice.Length);
                deferredSource!.Position = content.StreamOffset + offset;
                await deferredSource.ReadExactlyAsync(slice, cancellationToken).ConfigureAwait(false);
                return slice;
            }
        }

        private static InvalidDataException ConflictingFileData() =>
            new("OneNote file data GUID identifies conflicting payloads.");

        private (Chunk Location, bool HasOids, bool HasSpaces) WritePropertySet(CellId cell, ObjectGroupObject obj,
            Dictionary<Guid, uint> table)
        {
            using var writer = new BinaryWriter(_metadata, Encoding.UTF8, leaveOpen: true);
            var input = new BinaryReaderEx(obj.Content);
            // MS-ONESTORE 2.6.1 and 2.7.8. The inline property body is already in
            // offline format. Rebase the ordered references onto this offline GUID table.
            var chunk = BeginChunk((obj.Content.LongLength + 7) & ~7L);
            int oidCount = WriteStream(input, writer, obj.ObjectReferences, table, skipNullSlots: false, out uint flags);
            int cellCount = 0;
            if ((flags & OsidStreamNotPresent) == 0)
            {
                cellCount = WriteStream(input, writer, CellIds(sameSpace: false), table, skipNullSlots: true, out _);
                if ((flags & ExtendedStreamsPresent) != 0)
                    cellCount += WriteStream(input, writer, CellIds(sameSpace: true), table, skipNullSlots: true, out _);
            }
            if (isToc && cellCount != 0)
                throw new NotSupportedException("Standalone OneNote TOC objects cannot contain cell reference slots.");

            writer.Write(input.RemainingSpan);
            for (int i = obj.Content.Length; i % 8 != 0; i++) writer.Write((byte)0);
            return (chunk, oidCount != 0, cellCount != 0);

            IEnumerable<ExGuid> CellIds(bool sameSpace)
            {
                foreach (var reference in obj.CellReferences)
                {
                    if (reference.LongId.IsNull || reference.ShortId.Equals(cell.ShortId) != sameSpace) continue;
                    if (sameSpace && reference.LongId.Equals(DefaultContext))
                        throw new NotSupportedException("A standalone relative context reference cannot target the default context.");
                    yield return sameSpace ? reference.LongId : reference.ShortId;
                }
            }
        }

        private int WriteStream(BinaryReaderEx input, BinaryWriter writer, IEnumerable<ExGuid> ids,
            Dictionary<Guid, uint> table, bool skipNullSlots, out uint flags)
        {
            uint header = input.ReadUInt32() & 0xC0FFFFFF;
            flags = header & 0xC0000000;
            int count = (int)(header & 0x00FFFFFF);
            writer.Write(header);
            using var references = ids.GetEnumerator();
            for (int i = 0; i < count; i++)
            {
                bool isNull = input.ReadUInt32() == 0;
                if (skipNullSlots && isNull) { writer.Write(0u); continue; }
                if (!references.MoveNext() || references.Current.IsNull != isNull)
                    throw new InvalidDataException("OneNote CompactID stream disagrees with its reference array.");
                writer.Write(CompactId(references.Current, table));
            }
            if (references.MoveNext())
                throw new InvalidDataException("OneNote CompactID stream has unused references.");
            return count;
        }

        private byte[] DeclareObject(uint jcid, uint id, Chunk location, uint count, bool hasOids, bool hasSpaces, byte[]? hash)
        {
            uint kind = isToc ? 0x02Du : hash is null ? 0x0A4u : 0x0C4u;
            bool large = count > byte.MaxValue;
            return Node(large ? kind + 1 : kind, w =>
            {
                WriteChunkRef(w, location);
                w.Write(id);
                if (isToc)
                {
                    w.Write((ushort)1); // JCID index 1.
                    w.Write(hasOids ? 1u : 0u); // fHasOidReferences and remaining flags.
                }
                else
                {
                    w.Write(jcid);
                    w.Write((byte)((hasOids ? 1 : 0) | (hasSpaces ? 2 : 0)));
                }
                if (large) w.Write(count);
                else w.Write((byte)count);
                if (hash is not null) w.Write(hash);
            }, baseType: 1);
        }

        private uint CompactId(ExGuid id, Dictionary<Guid, uint> table)
        {
            if (id.IsNull) return 0;
            if (id.Value > byte.MaxValue)
                throw new NotSupportedException("A OneNote identifier exceeds the standalone CompactID range.");
            if (!table.TryGetValue(id.Guid, out uint index))
            {
                // Stable indices keep shared read-only property bytes identical
                // when the same object is declared by different revisions.
                if (!_guidIndices.TryGetValue(id.Guid, out index))
                {
                    index = (uint)_guidIndices.Count + 1;
                    if (index >= 0xFFFFFF) throw new InvalidDataException("OneNote GUID table budget exceeded.");
                    _guidIndices.Add(id.Guid, index);
                }
                table.Add(id.Guid, index);
            }
            return (index << 8) | id.Value;
        }

        private void AddGlobalIdTable(List<byte[]> nodes, Dictionary<Guid, uint> table)
        {
            nodes.Add(isToc ? Node(0x021, w => w.Write((byte)0)) : Node(0x022));
            foreach (var (guid, index) in table)
                nodes.Add(Node(0x024, w => { w.Write(index); WriteGuid(w, guid); }));
            nodes.Add(Node(0x028));
        }

        private Chunk WriteList(List<byte[]> nodes)
        {
            // MS-ONESTORE 2.4. No padding in these fragments. A terminator has
            // its own header and does not count toward the list's transaction size.
            uint id = (uint)_nodeCounts.Count + 16;
            _nodeCounts.Add((uint)nodes.Count);
            var fragments = new List<(int Start, int End, int NodeBytes)>();
            int start = 0, length = 0;
            for (int i = 0; i < nodes.Count; i++)
            {
                if (length != 0 && length + nodes[i].Length > FragmentNodeBytes)
                {
                    fragments.Add((start, i, length));
                    start = i;
                    length = 0;
                }
                length += nodes[i].Length;
            }
            fragments.Add((start, nodes.Count, length));

            using var writer = new BinaryWriter(_metadata, Encoding.UTF8, leaveOpen: true);
            Chunk next = Nil;
            for (int i = fragments.Count - 1; i >= 0; i--)
            {
                var fragment = fragments[i];
                bool hasNext = next != Nil;
                var current = BeginChunk(fragment.NodeBytes + FragmentOverhead + (hasNext ? 4 : 0));
                writer.Write(0xA4567AB1F5F7F4C4ul);
                writer.Write(id);
                writer.Write((uint)i);
                for (int n = fragment.Start; n < fragment.End; n++) writer.Write(nodes[n]);
                if (hasNext) writer.Write(0x800010FFu); // ChunkTerminatorFND.
                WriteChunkRef(writer, next);
                writer.Write(0x8BC215C38233BA4Bul);
                next = current;
            }
            return next;
        }

        private Chunk BeginChunk(long length)
        {
            if (_position + length > MaximumSize)
                throw new InvalidDataException("Standalone OneNote output exceeds 128 MiB.");
            var chunk = new Chunk((ulong)_position, (uint)length, (int)_metadata.Position);
            _position += length;
            return chunk;
        }

        private ReadOnlySpan<byte> Bytes(Chunk chunk) => _metadata.GetBuffer().AsSpan(chunk.MetadataOffset, (int)chunk.Length);

        private Guid NextId()
        {
            // RFC 9562 UUIDv5, using the seed as the namespace and a four-byte
            // big-endian ordinal as the name. These are format identities.
            Span<byte> name = stackalloc byte[20];
            versionSeed.TryWriteBytes(name, bigEndian: true, out _);
            BinaryPrimitives.WriteUInt32BigEndian(name[16..], ++_idOrdinal);
            Span<byte> hash = stackalloc byte[20];
            SHA1.HashData(name, hash);
            hash[6] = (byte)((hash[6] & 0x0F) | 0x50);
            hash[8] = (byte)((hash[8] & 0x3F) | 0x80);
            return new Guid(hash[..16], bigEndian: true);
        }

        private static byte[] Node(uint id, Action<BinaryWriter>? payload = null, uint baseType = 0)
        {
            using var buffer = new MemoryStream();
            using var writer = new BinaryWriter(buffer);
            buffer.Position = 4;
            payload?.Invoke(writer);
            uint size = (uint)buffer.Position;
            buffer.Position = 0;
            // Always use uncompressed 64-bit offsets and 32-bit sizes (section 2.4.3).
            writer.Write(0x80000000u | (baseType << 27) | (size << 10) | id);
            return buffer.ToArray();
        }

        private static void WriteChunkRef(BinaryWriter writer, Chunk chunk)
        {
            writer.Write(chunk.Offset);
            writer.Write(chunk.Length);
        }

        private static void WriteGuid(BinaryWriter writer, Guid id)
        {
            Span<byte> bytes = stackalloc byte[16];
            id.TryWriteBytes(bytes);
            writer.Write(bytes);
        }

        private static void WriteId(BinaryWriter writer, ExGuid id)
        {
            WriteGuid(writer, id.Guid);
            writer.Write(id.Value);
        }

        private static uint UpdateCrc(uint crc, ReadOnlySpan<byte> bytes, bool isToc)
        {
            // MS-ONESTORE 2.1.2. The TOC uses the MS-OSHARED 2.4.3 MSB-first CRC.
            foreach (byte value in bytes)
            {
                crc ^= isToc ? (uint)value << 24 : value;
                for (int bit = 0; bit < 8; bit++)
                    crc = isToc ? (crc << 1) ^ ((crc & 0x80000000) == 0 ? 0u : 0xAFu)
                        : (crc >> 1) ^ ((crc & 1) == 0 ? 0u : 0xEDB88320u);
            }
            return crc;
        }

        public void Dispose() => _metadata.Dispose();

        // MetadataOffset is used for metadata lookups. Only Offset and Length are serialized.
        private readonly record struct Chunk(ulong Offset, uint Length, int MetadataOffset = 0);

        private sealed class ObjectSpace
        {
            internal readonly List<byte[]> Nodes = [];
            internal readonly HashSet<ExGuid> Revisions = [];
            internal readonly Dictionary<ExGuid, (uint Jcid, Chunk Chunk, FileData? File)> Declarations = [];
        }
    }
}
