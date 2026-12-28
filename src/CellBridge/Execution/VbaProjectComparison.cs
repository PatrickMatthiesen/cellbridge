using System.Buffers.Binary;
using System.Globalization;
using System.Numerics;
using System.Text;
using OpenMcdf;
using CompoundStorage = OpenMcdf.Storage;

namespace CellBridge.AspNetCore;

internal static class VbaProjectComparison
{
    private const int MaxProjectBytes = 4 * 1024 * 1024;
    private const int MaxMetadataBytes = 256 * 1024;
    private const int MaxModuleBytes = 1024 * 1024;
    private const int MaxSourceBytes = 4 * 1024 * 1024;
    private const int MaxModules = 128;
    private const int ChunkSize = 4096;
    private static readonly Encoding Utf16 = new UnicodeEncoding(false, false, true);

    private const string NormalLibraryId = @"*\CNormal";
    private const string WordDocumentDefaults =
        "Attribute VB_Name = \"ThisDocument\"\r\n" +
        "Attribute VB_Base = \"1Normal.ThisDocument\"\r\n" +
        "Attribute VB_GlobalNameSpace = False\r\n" +
        "Attribute VB_Creatable = False\r\n" +
        "Attribute VB_PredeclaredId = True\r\n" +
        "Attribute VB_Exposed = True\r\n" +
        "Attribute VB_TemplateDerived = True\r\n" +
        "Attribute VB_Customizable = True\r\n";

    // A successful comparison permits restoring the original project bytes only.
    internal static bool HaveSameSource(byte[] original, byte[] candidate, bool isWordDocument, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        try
        {
            var before = ReadProject(original, isWordDocument, cancellationToken);
            var after = ReadProject(candidate, isWordDocument, cancellationToken);
            bool firstWordSave = isWordDocument && before.Uncompiled && !after.Uncompiled && before.References.Length == 0 &&
                before.HasWordDocument("") && after.HasWordDocument(WordDocumentDefaults) &&
                !before.HasNameMap && after.HasNameMap && after.NormalReferenceVersion.HasValue &&
                (before.SystemKind == after.SystemKind || before.SystemKind == 1 && after.SystemKind == 3);
            bool nativeWordSave = isWordDocument && after.NormalReferenceVersion.HasValue &&
                (before.NormalReferenceVersion.HasValue || firstWordSave) &&
                before.Modules.TryGetValue("ThisDocument", out var document) && document.Kind == "Document";
            bool sameReferences = before.References.AsSpan().SequenceEqual(after.References) ||
                nativeWordSave && before.NormalReferenceVersion == after.NormalReferenceVersion;

            if (before.Modules.Count != after.Modules.Count || before.Settings != after.Settings ||
                (!firstWordSave && (before.SystemKind != after.SystemKind || before.CodePage != after.CodePage ||
                    before.HasNameMap != after.HasNameMap || !sameReferences)) ||
                !(nativeWordSave ? before.WordProperties.SequenceEqual(after.WordProperties) :
                    before.Properties.SequenceEqual(after.Properties)))
                return false;

            foreach (var (name, module) in before.Modules)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!after.Modules.TryGetValue(name, out var saved) || module with { Source = "" } != saved with { Source = "" })
                    return false;
                if (module.Source != saved.Source && !(firstWordSave && MatchesWordDefaults(name, module, saved.Source)))
                    return false;
            }
            return true;
        }
        catch (Exception exception) when (exception is InvalidDataException or IOException or
            OpenMcdf.FileFormatException or ArgumentException or NotSupportedException or OverflowException)
        {
            cancellationToken.ThrowIfCancellationRequested();
            return false;
        }
    }

    private static bool MatchesWordDefaults(string name, Module module, string savedSource) =>
        name == "ThisDocument" && module.Kind == "Document" && module.Source.Length == 0 && savedSource == WordDocumentDefaults ||
        module.Kind == "Module" && !module.Source.Contains("Attribute ", StringComparison.OrdinalIgnoreCase) &&
        savedSource == NameAttribute(name) + module.Source;

    private static string NameAttribute(string name) => $"Attribute VB_Name = \"{name}\"\r\n";

    private static Project ReadProject(byte[] bytes, bool isWordDocument, CancellationToken cancellationToken)
    {
        Require(bytes.Length is >= 512 and <= MaxProjectBytes);
        using var input = new BoundedCompoundInput(bytes, cancellationToken);
        using var root = RootStorage.Open(input, StorageModeFlags.StrictValidation);
        var rootEntries = ReadEntries(root, 3, bytes.Length, cancellationToken);
        Require(rootEntries.Remove("VBA", out var storage) && storage.Type == EntryType.Storage);
        Require(rootEntries.Remove("PROJECT", out var properties) && properties.Type == EntryType.Stream);
        bool hasNameMap = rootEntries.Remove("PROJECTwm", out var nameMap);
        Require(rootEntries.Count == 0 && (!hasNameMap || nameMap.Type == EntryType.Stream));

        var vba = root.OpenStorage(storage.Name);
        var streams = ReadEntries(vba, MaxModules + 34, bytes.Length, cancellationToken);
        var dir = new RecordReader(Decompress(
            ReadStream(vba, RemoveStream(streams, "dir"), MaxMetadataBytes), MaxMetadataBytes, isWordDocument, cancellationToken));
        using var cache = vba.OpenStream(RemoveStream(streams, "_VBA_PROJECT").Name);
        Span<byte> header = stackalloc byte[7];
        cache.ReadExactly(header);
        Require(BinaryPrimitives.ReadUInt16LittleEndian(header) == 0x61CC && header[4] == 0);
        bool uncompiled = cache.Length == header.Length && BinaryPrimitives.ReadUInt16LittleEndian(header[2..]) == 0xFFFF;

        // MS-OVBA 2.3.4.2.1: version-independent project settings.
        uint platform = dir.ReadUInt32Record(0x0001);
        Require(platform <= 3);
        uint? compatibility = dir.NextId == 0x004A ? dir.ReadUInt32Record(0x004A) : null;
        uint lcid = dir.ReadUInt32Record(0x0002);
        uint invokeLcid = dir.ReadUInt32Record(0x0014);
        int codePage = BinaryPrimitives.ReadUInt16LittleEndian(dir.Record(0x0003, 2));
        Require(codePage is 874 or 932 or 936 or 949 or 950 or >= 1250 and <= 1258);
        var encoding = CodePagesEncodingProvider.Instance.GetEncoding(codePage,
            EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback)!;
        string projectName = Text(encoding, dir.Record(0x0004));
        Require(projectName.Length > 0);
        string description = ReadPairedText(ref dir, encoding, 0x0005, 0x0040);
        string helpFile = Text(encoding, dir.Record(0x0006));
        Require(helpFile == Text(encoding, dir.Record(0x003D)));
        uint helpContext = dir.ReadUInt32Record(0x0007);
        uint flags = dir.ReadUInt32Record(0x0008);
        dir.Record(0x0009, 4); // Version and minor version change on Office saves.
        dir.Take(2);
        string constants = dir.NextId == 0x000C ? ReadPairedText(ref dir, encoding, 0x000C, 0x003C) : "";
        var settings = new ProjectSettings(compatibility, lcid, invokeLcid, projectName, description, helpFile, helpContext, flags, constants);

        // MS-OVBA 2.3.4.2.2: preserve references. Control and designer records are outside this subset.
        int referenceStart = dir.Position;
        int referenceCount = 0;
        ReferenceVersion? normalReferenceVersion = null;
        while (dir.NextId != 0x000F)
        {
            cancellationToken.ThrowIfCancellationRequested();
            Require(++referenceCount <= MaxModules);
            string? referenceName = dir.NextId == 0x0016 ? ReadPairedText(ref dir, encoding, 0x0016, 0x003E) : null;
            if (dir.NextId == 0x000D)
            {
                var reference = new RecordReader(dir.Record(0x000D));
                Require(Text(encoding, reference.Sized()).Length > 0);
                Require(reference.Take(6).IndexOfAnyExcept((byte)0) < 0 && reference.AtEnd);
            }
            else
            {
                var reference = new RecordReader(dir.Record(0x000E));
                string absolute = Text(encoding, reference.Sized());
                string relative = Text(encoding, reference.Sized());
                Require(absolute.Length > 0 && relative.Length > 0);
                uint major = BinaryPrimitives.ReadUInt32LittleEndian(reference.Take(4));
                ushort minor = reference.ReadUInt16();
                Require(reference.AtEnd);
                // Word can rewrite Normal's relative library ID when saving a document over HTTPS.
                if (referenceName == "Normal" && absolute == NormalLibraryId && relative is NormalLibraryId or @"*\C..\Normal")
                    normalReferenceVersion = new ReferenceVersion(major, minor);
            }
        }
        byte[] references = dir.SliceFrom(referenceStart).ToArray();

        int moduleCount = BinaryPrimitives.ReadUInt16LittleEndian(dir.Record(0x000F, 2));
        Require(moduleCount is > 0 and <= MaxModules);
        dir.Record(0x0013, 2); // Project cookie.
        var (declarations, otherProperties, wordProperties) = ReadProperties(
            Text(encoding, ReadStream(root, properties, MaxMetadataBytes)), projectName, helpContext, moduleCount);
        var modules = new Dictionary<string, Module>(StringComparer.Ordinal);
        var moduleNames = new List<string>(moduleCount);
        int sourceBytesLeft = MaxSourceBytes;

        for (int i = 0; i < moduleCount; i++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            string name = Text(encoding, dir.Record(0x0019));
            if (dir.NextId == 0x0047)
                Require(name == Text(Utf16, dir.Record(0x0047)));
            Require(declarations.Remove(name, out var declaration));
            string stream = ReadPairedText(ref dir, encoding, 0x001A, 0x0032);
            string moduleDescription = ReadPairedText(ref dir, encoding, 0x001C, 0x0048);
            uint offset = dir.ReadUInt32Record(0x0031);
            uint moduleHelp = dir.ReadUInt32Record(0x001E);
            dir.Record(0x002C, 2); // Module cookie.
            dir.Record(declaration.Kind == "Module" ? (ushort)0x0021 : (ushort)0x0022, 0);
            bool readOnly = dir.OptionalEmptyRecord(0x0025);
            bool isPrivate = dir.OptionalEmptyRecord(0x0028);
            dir.Record(0x002B, 0);

            Require(!IsCacheStream(stream) && !stream.Equals("dir", StringComparison.OrdinalIgnoreCase) &&
                !stream.Equals("_VBA_PROJECT", StringComparison.OrdinalIgnoreCase));
            var sourceStream = RemoveStream(streams, stream);
            Require(offset < sourceStream.Length);
            using var moduleStream = vba.OpenStream(sourceStream.Name);
            moduleStream.Position = offset; // MODULEOFFSET skips the version-dependent performance cache.
            var source = Decompress(ReadRemaining(moduleStream, MaxModuleBytes), Math.Min(MaxModuleBytes, sourceBytesLeft),
                isWordDocument, cancellationToken);
            sourceBytesLeft -= source.Length;
            string sourceText = encoding.GetString(source);
            int terminator = sourceText.IndexOf('\0');
            // Some PowerPoint projects include a single terminal NUL after the last line.
            Require(terminator < 0 || terminator == sourceText.Length - 1 &&
                sourceText.AsSpan(0, terminator).EndsWith("\r\n", StringComparison.Ordinal));
            if (sourceText.StartsWith("Attribute VB_Name", StringComparison.OrdinalIgnoreCase))
                Require(sourceText.StartsWith(NameAttribute(name), StringComparison.Ordinal));
            modules.Add(name, new Module(declaration.Kind, declaration.DocumentVersion, stream,
                moduleDescription, moduleHelp, readOnly, isPrivate, sourceText));
            moduleNames.Add(name);
        }

        dir.Record(0x0010, 0);
        Require(dir.AtEnd && declarations.Count == 0 && streams.Keys.All(IsCacheStream));
        if (hasNameMap)
            ValidateNameMap(ReadStream(root, nameMap, MaxMetadataBytes), encoding, moduleNames);

        return new Project(settings, platform, codePage, uncompiled, hasNameMap, referenceCount == 1 ? normalReferenceVersion : null,
            references, otherProperties, wordProperties, modules);
    }

    private static (Dictionary<string, Declaration>, List<string>, List<string>) ReadProperties(
        string text, string projectName, uint helpContext, int moduleCount)
    {
        // PROJECT distinguishes a class module from a document module (both use type 0x22 in dir).
        var declarations = new Dictionary<string, Declaration>(StringComparer.Ordinal);
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var properties = new List<string>();
        var wordProperties = new List<string>();
        var keys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        bool inSection = false;
        bool hasName = false;
        foreach (var line in text.Split("\r\n"))
        {
            if (line.Length == 0)
                continue;
            if (line is "[Host Extender Info]" or "[Workspace]")
                inSection = true;
            if (inSection)
            {
                properties.Add(line);
                wordProperties.Add(line);
                continue;
            }

            var (key, value) = SplitProperty(line);
            if (key is "Module" or "Document" or "Class")
            {
                string name = value;
                uint documentVersion = 0;
                int slash = value.IndexOf('/');
                if (key == "Document" && slash >= 0)
                {
                    name = value[..slash];
                    Require(value.Length - slash == 11 && value.AsSpan(slash + 1).StartsWith("&H", StringComparison.Ordinal) &&
                        uint.TryParse(value.AsSpan(slash + 3), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out documentVersion));
                }
                else if (key == "Document")
                {
                    Require(name == "ThisDocument"); // The uncompiled Word fixture omits the zero version.
                }
                Require(name.Length is > 0 and <= 255 && char.IsLetter(name[0]) &&
                    name.All(static c => char.IsLetterOrDigit(c) || c == '_') &&
                    names.Add(name) && declarations.Count < moduleCount);
                declarations.Add(name, new Declaration(key, documentVersion));
                continue;
            }

            Require(keys.Add(key));
            string unquoted = value.Length >= 2 && value[0] == '"' && value[^1] == '"' ? value[1..^1] : value;
            switch (key)
            {
                case "Name":
                    Require(unquoted == projectName);
                    hasName = true;
                    break;
                case "HelpContextID":
                    Require(uint.TryParse(unquoted, NumberStyles.None, CultureInfo.InvariantCulture, out uint id) && id == helpContext);
                    break;
                case "ID" or "CMG" or "DPB" or "GC" or "Description" or "HelpFile" or "VersionCompatible32" or "ExeName":
                    break;
                default:
                    throw new InvalidDataException();
            }
            properties.Add(line);
            // Word regenerates these opaque fields. The caller restores the original values and bytes.
            if (key is not ("ID" or "CMG" or "DPB" or "GC") && (key != "HelpContextID" || helpContext != 0))
                wordProperties.Add(line);
        }
        Require(hasName && declarations.Count == moduleCount);
        return (declarations, properties, wordProperties);
    }

    private static (string Key, string Value) SplitProperty(string line)
    {
        int equals = line.IndexOf('=');
        Require(equals > 0 && !line.Contains('\r') && !line.Contains('\n'));
        return (line[..equals], line[(equals + 1)..]);
    }

    private static void ValidateNameMap(byte[] bytes, Encoding encoding, List<string> names)
    {
        var reader = new RecordReader(bytes);
        foreach (var name in names)
        {
            int length = reader.Remaining.IndexOf((byte)0);
            Require(length > 0 && Text(encoding, reader.Take(length)) == name);
            reader.Take(1);
            Require(Text(Utf16, reader.Take(name.Length * 2)) == name && reader.ReadUInt16() == 0);
        }
        Require(reader.ReadUInt16() == 0 && reader.AtEnd);
    }

    private static Dictionary<string, EntryInfo> ReadEntries(CompoundStorage storage, int maxEntries, int fileLength, CancellationToken token)
    {
        var entries = new Dictionary<string, EntryInfo>(StringComparer.OrdinalIgnoreCase);
        foreach (var entry in storage.EnumerateEntries())
        {
            token.ThrowIfCancellationRequested();
            Require(entries.Count < maxEntries && entry.Length >= 0 && entry.Length <= fileLength &&
                entries.TryAdd(entry.Name, entry));
        }
        return entries;
    }

    private static EntryInfo RemoveStream(Dictionary<string, EntryInfo> entries, string name)
    {
        Require(entries.Remove(name, out var entry) && entry.Type == EntryType.Stream);
        return entry;
    }

    private static bool IsCacheStream(string name) =>
        name.StartsWith("__SRP_", StringComparison.OrdinalIgnoreCase) && name.Length is > 6 and <= 14 &&
        name.AsSpan(6).IndexOfAnyExcept("0123456789ABCDEFabcdef") < 0;

    private static byte[] ReadStream(CompoundStorage storage, EntryInfo entry, int limit)
    {
        using var stream = storage.OpenStream(entry.Name);
        return ReadRemaining(stream, limit);
    }

    private static byte[] ReadRemaining(Stream stream, int limit)
    {
        long count = stream.Length - stream.Position;
        Require(count is > 0 && count <= limit);
        byte[] bytes = new byte[(int)count];
        stream.ReadExactly(bytes);
        return bytes;
    }

    private static string ReadPairedText(ref RecordReader reader, Encoding encoding, ushort id, ushort unicodeId)
    {
        string text = Text(encoding, reader.Record(id));
        Require(text == Text(Utf16, reader.Record(unicodeId)));
        return text;
    }

    private static string Text(Encoding encoding, ReadOnlySpan<byte> bytes)
    {
        string text = encoding.GetString(bytes);
        Require(!text.Contains('\0'));
        return text;
    }

    // MS-OVBA 2.4.1: each chunk has its own 4096-byte copy window.
    private static byte[] Decompress(ReadOnlySpan<byte> compressed, int limit, bool isWordDocument, CancellationToken cancellationToken)
    {
        var input = new RecordReader(compressed);
        Require(input.Take(1)[0] == 1);
        using var output = new MemoryStream();
        Span<byte> chunk = stackalloc byte[ChunkSize];
        while (!input.AtEnd)
        {
            cancellationToken.ThrowIfCancellationRequested();
            ushort header = input.ReadUInt16();
            Require((header & 0x7000) == 0x3000);
            scoped ReadOnlySpan<byte> payload = input.Take((header & 0x0FFF) + 1);
            if ((header & 0x8000) == 0)
                Require(payload.Length == ChunkSize);
            else
                payload = DecodeChunk(payload, chunk, isWordDocument);
            Require((input.AtEnd || payload.Length == ChunkSize) && payload.Length <= limit - output.Length);
            output.Write(payload);
        }
        return output.ToArray();
    }

    private static ReadOnlySpan<byte> DecodeChunk(ReadOnlySpan<byte> payload, Span<byte> chunk, bool isWordDocument)
    {
        var input = new RecordReader(payload);
        int written = 0;
        while (!input.AtEnd)
        {
            byte flags = input.Take(1)[0];
            Require(!input.AtEnd);
            for (int bit = 0; bit < 8 && !input.AtEnd; bit++)
            {
                Require(written < ChunkSize);
                if ((flags & (1 << bit)) == 0)
                {
                    chunk[written++] = input.Take(1)[0];
                    continue;
                }

                int copy = input.ReadUInt16();
                Require(written > 0);
                int lengthBits = 16 - Math.Max(4, BitOperations.Log2((uint)(written - 1)) + 1);
                int distance = (copy >> lengthBits) + 1;
                int length = (copy & ((1 << lengthBits) - 1)) + 3;
                Require(distance <= written && length <= ChunkSize - written);
                for (int end = written + length; written < end; written++)
                    chunk[written] = chunk[written - distance];
            }

            // Word can end a chunk with an unused zero flags byte after eight tokens (MS-OVBA 2.4.1.3.4).
            if (isWordDocument && input.Remaining is [0])
                break;
        }
        return chunk[..written];
    }

    private static void Require(bool valid)
    {
        if (!valid)
            throw new InvalidDataException();
    }

    // Bound the work performed by the compound reader even when streams overlap or repeat sectors.
    private sealed class BoundedCompoundInput(byte[] bytes, CancellationToken token) : MemoryStream(bytes, writable: false)
    {
        private readonly byte[] contents = bytes;
        private int bytesLeft = 32 * 1024 * 1024;
        private int readsLeft = 128 * 1024;

        public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));

        public override int Read(Span<byte> buffer)
        {
            CheckBudget(buffer.Length);
            int start = (int)Math.Min(Position, contents.Length);
            int count = Math.Min(buffer.Length, contents.Length - start);
            contents.AsSpan(start, count).CopyTo(buffer);
            Position += count;
            return count;
        }

        public override int ReadByte()
        {
            CheckBudget(1);
            return base.ReadByte();
        }

        private void CheckBudget(int count)
        {
            token.ThrowIfCancellationRequested();
            bytesLeft -= count;
            Require(bytesLeft >= 0 && --readsLeft >= 0);
        }
    }

    private ref struct RecordReader(ReadOnlySpan<byte> data)
    {
        private readonly ReadOnlySpan<byte> data = data;

        public int Position { get; private set; }
        public bool AtEnd => Position == data.Length;
        public ReadOnlySpan<byte> Remaining => data[Position..];
        public ushort NextId => Remaining.Length >= 2 ? BinaryPrimitives.ReadUInt16LittleEndian(Remaining) : ushort.MaxValue;
        public ReadOnlySpan<byte> SliceFrom(int start) => data[start..Position];

        public ReadOnlySpan<byte> Take(int length)
        {
            Require(length >= 0 && length <= Remaining.Length);
            var result = data.Slice(Position, length);
            Position += length;
            return result;
        }

        public ushort ReadUInt16() => BinaryPrimitives.ReadUInt16LittleEndian(Take(2));
        public ReadOnlySpan<byte> Sized() => Take(checked((int)BinaryPrimitives.ReadUInt32LittleEndian(Take(4))));

        public ReadOnlySpan<byte> Record(ushort id, int? size = null)
        {
            Require(ReadUInt16() == id);
            var bytes = Sized();
            Require(size is null || bytes.Length == size);
            return bytes;
        }

        public uint ReadUInt32Record(ushort id) => BinaryPrimitives.ReadUInt32LittleEndian(Record(id, 4));

        public bool OptionalEmptyRecord(ushort id)
        {
            if (NextId != id)
                return false;
            Record(id, 0);
            return true;
        }
    }

    private sealed record ProjectSettings(uint? Compatibility, uint Lcid, uint InvokeLcid, string Name, string Description,
        string HelpFile, uint HelpContext, uint Flags, string Constants);
    private sealed record Module(string Kind, uint DocumentVersion, string Stream, string Description, uint HelpContext,
        bool ReadOnly, bool IsPrivate, string Source);
    private readonly record struct Declaration(string Kind, uint DocumentVersion);
    private readonly record struct ReferenceVersion(uint Major, ushort Minor);
    private sealed record Project(ProjectSettings Settings, uint SystemKind, int CodePage, bool Uncompiled, bool HasNameMap,
        ReferenceVersion? NormalReferenceVersion, byte[] References, List<string> Properties, List<string> WordProperties,
        Dictionary<string, Module> Modules)
    {
        public bool HasWordDocument(string source) =>
            Modules.TryGetValue("ThisDocument", out var module) && module.Kind == "Document" && module.Source == source;
    }
}
