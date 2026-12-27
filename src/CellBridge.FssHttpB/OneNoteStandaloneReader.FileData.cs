using System.Text;

namespace CellBridge.FssHttpB;

public static partial class OneNoteStandaloneReader
{
    private sealed partial class RevisionStoreInput
    {
        private static readonly Guid FileDataHeader = new("BDE316E7-2665-4511-A4C4-8D4D0B7A9EAC");
        private static readonly Guid FileDataFooter = new("71FBA722-0F79-4A0B-BB13-899256426B24");
        private static readonly UnicodeEncoding Utf16 = new(false, false, true);
        private readonly Dictionary<Guid, ReadOnlyMemory<byte>> _inlineFiles = [];

        // MS-ONESTORE 2.5.21–22 and 2.6.13. Only the bytes inside the
        // standalone store are candidates for the online File Data partition.
        private void ReadFileDataStore(Chunk location)
        {
            foreach (var node in ReadList(location))
            {
                Expect(node, 0x094, 1, 16);
                var identity = ReadGuid(new(node.Body));
                if (identity == Guid.Empty || _inlineFiles.ContainsKey(identity))
                    throw Invalid("Invalid or duplicate standalone OneNote file data identity.");

                var reader = new BinaryReaderEx(Register(node.Reference, RegionKind.FileData));
                if (ReadGuid(reader) != FileDataHeader)
                    throw Invalid("Invalid standalone OneNote file data header.");
                ulong length = reader.ReadUInt64();
                reader.Skip(12); // Unused and reserved.
                const int overhead = 52; // Header fields and footer GUID.
                if (reader.Remaining < 16 || length > (ulong)(reader.Remaining - 16))
                    throw Invalid("Invalid standalone OneNote file data length.");
                var bytes = reader.ReadMemory((int)length);
                int padding = (8 - (overhead + (int)length) % 8) % 8;
                if (reader.Remaining != padding + 16)
                    throw Invalid("Invalid standalone OneNote file data padding length.");
                reader.Skip(padding);
                if (ReadGuid(reader) != FileDataFooter)
                    throw Invalid("Invalid standalone OneNote file data footer.");
                _inlineFiles.Add(identity, bytes);
            }
        }

        // MS-ONESTORE 2.5.27–28 and MS-ONE 2.1.5. The reference prefix governs
        // how to resolve the payload. This reader only supports <ifndf>.
        private uint ReadFileDataDeclaration(Node node, Dictionary<uint, Guid> table, ObjectSpace space, Revision revision)
        {
            if (node.BaseType != 0) throw Invalid("Invalid standalone OneNote file data declaration.");
            var reader = new BinaryReaderEx(node.Body);
            var id = ResolveRequired(reader.ReadUInt32(), table);
            uint jcid = reader.ReadUInt32();
            if (jcid is not (0x00080036 or 0x00080039))
                throw Unsupported("Unsupported standalone OneNote file data object class.");
            uint count = node.Id == 0x072 ? reader.ReadByte() : reader.ReadUInt32();

            var reference = ReadStorageString(reader);
            if (!reference.StartsWith("<ifndf>", StringComparison.Ordinal))
                throw Unsupported("Only inline standalone OneNote file data references are supported.");
            if (reference.Length != 45 || !Guid.TryParseExact(reference.AsSpan(7), "B", out var identity) || identity == Guid.Empty ||
                !_inlineFiles.ContainsKey(identity))
                throw Invalid("Unresolved standalone OneNote inline file data reference.");

            var extension = ReadStorageString(reader);
            if (reader.Remaining != 0 || (extension.Length != 0 && extension[0] != '.') ||
                extension.IndexOfAny(['/', '\\', ':', '*', '?', '"', '<', '>', '|']) >= 0 ||
                extension.Any(char.IsControl))
                throw Invalid("Invalid standalone OneNote file data extension.");
            var file = new InlineFile(identity, extension);
            if ((space.Classes.TryGetValue(id, out uint priorClass) && priorClass != jcid) ||
                (space.InlineFiles.TryGetValue(id, out var previous) && previous != file))
                throw Invalid("Conflicting standalone OneNote file data declarations.");
            space.Classes.TryAdd(id, jcid);
            space.InlineFiles.TryAdd(id, file);
            if (!revision.Objects.TryAdd(id, new(jcid, WriteFileProperties(file), 0, table, UpdatesObject: false, File: file)))
                throw Invalid("Duplicate OneNote object declaration within one revision.");
            return count;
        }

        private static string ReadStorageString(BinaryReaderEx reader)
        {
            uint characters = reader.ReadUInt32();
            if (characters > (uint)(reader.Remaining / 2))
                throw Invalid("Invalid standalone OneNote file data string length.");
            var bytes = reader.ReadMemory((int)characters * 2);
            try
            {
                var value = Utf16.GetString(bytes.Span);
                return value.EndsWith('\0') ? value[..^1] : value;
            }
            catch (DecoderFallbackException error)
            {
                throw new InvalidDataException("Invalid standalone OneNote file data UTF-16.", error);
            }
        }

        private static byte[] WriteFileProperties(InlineFile file)
        {
            byte[] extension = Utf16.GetBytes(file.Extension + '\0');
            var writer = new BinaryWriterEx();
            writer.WriteUInt32(OsidStreamNotPresent);
            writer.WriteUInt16(3);
            writer.WriteUInt32(0x1C00343E); // FileDataObject_GUID.
            writer.WriteUInt32(0x0800343D); // FileDataObject_InvalidData = false.
            writer.WriteUInt32(0x1C003424); // FileDataObject_Extension.
            writer.WriteUInt32(16);
            writer.WriteGuid(file.Id);
            writer.WriteUInt32((uint)extension.Length);
            writer.WriteBytes(extension);
            return writer.MoveToArray();
        }
    }

    private sealed record InlineFile(Guid Id, string Extension);
}
