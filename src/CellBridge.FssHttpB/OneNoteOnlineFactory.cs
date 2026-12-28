using System.Text;

namespace CellBridge.FssHttpB;

/// <summary>A section file to list in a new notebook's table of contents.</summary>
/// <param name="FileName">The section's leaf filename, including .one.</param>
/// <param name="FileId">The section's OneNote header file identity.</param>
public sealed record OneNoteOnlineSectionEntry(string FileName, Guid FileId);

/// <summary>Creates initial MS-ONESTORE 2.7 cell graphs for unencrypted OneNote files.</summary>
/// <remarks>Each call creates a new graph. Persist its elements and storage index together.</remarks>
public static class OneNoteOnlineFactory
{
    private static readonly Guid Context = new("84DEFAB9-AAA3-4A0D-A3A8-520C77AC7073");
    private static readonly Guid HeaderStorageRoot = new("1A5A319C-C26B-41AA-B9C5-9BD8C44E07D4");
    private static readonly Guid HeaderSpace = new("111E4CF3-7FEF-4087-AF6A-B9544ACD334D");
    private static readonly Guid HeaderObject = new("B4760B1A-FBDF-4AE3-9D08-53219D8A8D21");
    private static readonly Guid HeaderRevisionMask = new("F5367D2F-F167-4830-A9C3-68F8336A2A09");
    private static readonly Guid HeaderGroupMask = new("26402DF1-68C7-43C0-A37C-04B9100893CE");
    private static readonly Guid RevisionRole = new("4A3717F8-1C14-49E7-9526-81D942DE1741");
    private static readonly UnicodeEncoding Utf16 = new(false, false, true);

    private const uint SectionNode = 0x00060007, SectionMetadata = 0x00020031, TocContainer = 0x00020001;
    private const uint FileIdentity = 0x1C001D94, FileAncestor = 0x1C001D95, FileVersion = 0x14001D99, FileNameCrc = 0x14001D93;
    private const uint SectionChildren = 0x24001C20, ManagementIdentity = 0x1C001C30, CreationTime = 0x18001C65;
    private const uint SchemaRead = 0x14001D82, SchemaWrite = 0x1400348B, NotebookColor = 0x14001CBE;
    private const uint TocEntries = 0x24001CF6, FolderChildFilename = 0x1C001D6B, SectionOrdering = 0x14001CB9;
    private const uint UndefinedColor = uint.MaxValue;
    private const ulong StaticMetadataPartition = 4, DataPartition = 1;

    /// <summary>Creates a .one section with no pages in its default context.</summary>
    /// <param name="fileName">The section's leaf filename, including .one.</param>
    /// <param name="fileId">The section's persistent identity. Omit to generate a new GUID.</param>
    /// <param name="ancestorFileId">The owning TOC's file identity, or an empty GUID if the section has no owning TOC.</param>
    public static GenericPartitionGraphSnapshot CreateSection(string fileName, Guid? fileId = null, Guid ancestorFileId = default)
    {
        byte[] name = EncodeFileName(fileName, ".one", nameof(fileName));
        Guid identity = GetFileIdentity(fileId);
        if (identity == ancestorFileId) throw new ArgumentException("The ancestor must be a different file.", nameof(ancestorFileId));

        var root = NewId();
        var metadata = NewId();
        // MS-ONE 2.1.14 and 2.2.17/31. The display name defaults to the filename.
        return BuildGraph(OneNoteOnlineStore.SectionSchema, identity, ancestorFileId, 0x2A, NameCrc(name),
            [(1, root), (2, metadata)],
            [
                Jcid(root, SectionNode),
                Data(root, [],
                    (ManagementIdentity, Atom(Guid.NewGuid().ToByteArray())),
                    (SectionChildren, w => w.WriteUInt32(0)),
                    (CreationTime, w => w.WriteInt64(DateTime.UtcNow.ToFileTimeUtc()))),
                Jcid(metadata, SectionMetadata),
                Data(metadata, [],
                    (SchemaRead, w => w.WriteUInt32(0x28)),
                    (SchemaWrite, w => w.WriteUInt32(0x28)),
                    (NotebookColor, w => w.WriteUInt32(UndefinedColor))),
            ]);
    }

    /// <summary>Creates a root .onetoc2 with optional entries for its immediate .one children.</summary>
    /// <param name="fileName">The TOC's leaf filename, including .onetoc2.</param>
    /// <param name="sections">Sections in notebook order, with the same filenames and file identities used to create their graphs.</param>
    /// <param name="fileId">The TOC's persistent identity. Omit to generate a new GUID.</param>
    public static GenericPartitionGraphSnapshot CreateTableOfContents(string fileName,
        IReadOnlyList<OneNoteOnlineSectionEntry>? sections = null, Guid? fileId = null)
    {
        byte[] name = EncodeFileName(fileName, ".onetoc2", nameof(fileName));
        Guid identity = GetFileIdentity(fileId);
        sections ??= [];
        var seenNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var seenIds = new HashSet<Guid> { Guid.Empty, identity };
        var children = new List<ExGuid>();
        var root = NewId();
        // MS-ONE 2.2.14/15. The array refers to local TOC objects, which name the external files.
        var partitions = new List<Partition> { Jcid(root, TocContainer) };
        foreach (var section in sections)
        {
            ArgumentNullException.ThrowIfNull(section, nameof(sections));
            byte[] sectionName = EncodeFileName(section.FileName, ".one", nameof(sections));
            if (!seenNames.Add(section.FileName) || !seenIds.Add(section.FileId))
                throw new ArgumentException("Each TOC section requires a unique leaf filename and file identity.", nameof(sections));

            var child = NewId();
            children.Add(child);
            uint order = (uint)children.Count;
            partitions.Add(Jcid(child, TocContainer));
            partitions.Add(Data(child, [],
                (FileIdentity, Atom(section.FileId.ToByteArray())),
                (SectionOrdering, w => w.WriteUInt32(order)),
                (FolderChildFilename, Atom(sectionName))));
        }
        partitions.Insert(1, Data(root, children, (TocEntries, w => w.WriteUInt32((uint)children.Count))));
        return BuildGraph(OneNoteOnlineStore.TableOfContentsSchema, identity, Guid.Empty, 0x1B, NameCrc(name),
            [(1, root)], partitions);
    }

    private static GenericPartitionGraphSnapshot BuildGraph(Guid schema, Guid fileId, Guid ancestorFileId,
        uint version, uint nameCrc, IReadOnlyList<(uint Role, ExGuid Id)> roots, IReadOnlyList<Partition> partitions)
    {
        // MS-ONESTORE 2.7.1/2. The header has its own fixed cell and object identity.
        var headerCell = new CellId(new(1, Context), new(1, HeaderSpace));
        var dataCell = new CellId(new(1, Context), NewId());
        var headerRevision = new ExGuid(nameCrc ^ version, Xor(Xor(fileId, ancestorFileId), HeaderRevisionMask));
        var headerGroup = new ExGuid(headerRevision.Value ^ 0x80000000u, Xor(headerRevision.Guid, HeaderGroupMask));
        if (headerRevision.IsNull || headerGroup.IsNull)
            throw new ArgumentException("The file and ancestor identities produce a reserved header identifier.");

        var headerObject = new ExGuid(1, HeaderObject);
        var index = NewId();
        var manifest = NewId();
        var serialGuid = Guid.NewGuid();
        ulong serialValue = 0;
        SerialNumber NextSerial() => new(serialGuid, ++serialValue);

        var storage = new BinaryWriterEx();
        WriteRecord(storage, StreamObjectTypeHeaderStart.StorageManifestSchemaGUID, w => w.WriteGuid(schema));
        WriteRecord(storage, StreamObjectTypeHeaderStart.StorageManifestRootDeclare, w =>
        {
            new ExGuid(1, HeaderStorageRoot).Serialize(w);
            headerCell.Serialize(w);
        });
        WriteRecord(storage, StreamObjectTypeHeaderStart.StorageManifestRootDeclare, w =>
        {
            new ExGuid(2, Context).Serialize(w);
            dataCell.Serialize(w);
        });

        var elements = new List<DataElement>
        {
            new(DataElementType.StorageManifestDataElementData, manifest, NextSerial()) { Data = storage.MoveToArray() },
        };
        var manifestMapping = new StorageIndexMapping(StreamObjectTypeHeaderStart.StorageIndexManifestMapping,
            null, null, manifest, NextSerial());
        var cellMappings = new List<StorageIndexMapping>();
        var revisionMappings = new List<StorageIndexMapping>();
        AddCell(headerCell, headerRevision, headerGroup, [(1, headerObject)],
            [Data(headerObject, [],
                (FileIdentity, Atom(fileId.ToByteArray())),
                (FileAncestor, Atom(ancestorFileId.ToByteArray())),
                (FileVersion, w => w.WriteUInt32(version)),
                (FileNameCrc, w => w.WriteUInt32(nameCrc)))]);
        AddCell(dataCell, NewId(), NewId(), roots, partitions);
        elements.Add(new(DataElementType.StorageIndexDataElementData, index, NextSerial())
        {
            Data = StorageIndexPatch.Serialize([manifestMapping, .. cellMappings, .. revisionMappings]),
        });
        return GenericPartitionGraphSnapshot.Create(elements, index);

        void AddCell(CellId cell, ExGuid revision, ExGuid group, IReadOnlyList<(uint Role, ExGuid Id)> cellRoots,
            IReadOnlyList<Partition> objects)
        {
            var cellManifest = NewId();
            var revisionManifest = NewId();
            elements.Add(StorageManifestBuilder.BuildCellManifestDataElement(cellManifest, NextSerial(), revision));
            elements.Add(new(DataElementType.RevisionManifestDataElementData, revisionManifest, NextSerial())
            {
                Data = BuildRevision(revision, group, cellRoots),
            });
            elements.Add(new(DataElementType.ObjectGroupDataElementData, group, NextSerial()) { Data = BuildObjectGroup(objects) });

            cellMappings.Add(new(StreamObjectTypeHeaderStart.StorageIndexCellMapping, null, cell, cellManifest, NextSerial()));
            revisionMappings.Add(new(StreamObjectTypeHeaderStart.StorageIndexRevisionMapping, revision, null, revisionManifest, NextSerial()));
        }
    }

    private static byte[] BuildRevision(ExGuid revision, ExGuid group, IReadOnlyList<(uint Role, ExGuid Id)> roots)
    {
        var writer = new BinaryWriterEx();
        WriteRecord(writer, StreamObjectTypeHeaderStart.RevisionManifest, w =>
        {
            revision.Serialize(w);
            ExGuid.Null.Serialize(w);
        });
        foreach (var (role, id) in roots)
        {
            WriteRecord(writer, StreamObjectTypeHeaderStart.RevisionManifestRootDeclare, w =>
            {
                new ExGuid(role, RevisionRole).Serialize(w);
                id.Serialize(w);
            });
        }
        WriteRecord(writer, StreamObjectTypeHeaderStart.RevisionManifestObjectGroupReferences, group.Serialize);
        return writer.MoveToArray();
    }

    private static byte[] BuildObjectGroup(IReadOnlyList<Partition> objects)
    {
        var writer = new BinaryWriterEx();
        StreamObjectHeaderStart.WriteStart16Bit(writer, StreamObjectTypeHeaderStart.ObjectGroupDeclarations, 0);
        foreach (var obj in objects)
        {
            WriteRecord(writer, StreamObjectTypeHeaderStart.ObjectGroupObjectDeclare, w =>
            {
                obj.Id.Serialize(w);
                Compact64bitInt.Write(w, obj.PartitionId);
                Compact64bitInt.Write(w, (ulong)obj.Content.Length);
                Compact64bitInt.Write(w, (ulong)obj.References.Count);
                Compact64bitInt.Write(w, 0); // No cell references.
            });
        }
        StreamObjectHeaderEnd.WriteEnd8Bit(writer, StreamObjectTypeHeaderEnd.ObjectGroupDeclarations);
        StreamObjectHeaderStart.WriteStart16Bit(writer, StreamObjectTypeHeaderStart.ObjectGroupData, 0);
        foreach (var obj in objects)
        {
            ulong referenceCount = (ulong)obj.References.Count;
            ulong contentLength = (ulong)obj.Content.Length;
            int length = checked(Compact64bitInt.GetSerializedLength(referenceCount) +
                obj.References.Sum(id => id.GetSerializedLength()) + 1 +
                Compact64bitInt.GetSerializedLength(contentLength) + obj.Content.Length);
            StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.ObjectGroupObjectData, length);
            Compact64bitInt.Write(writer, referenceCount);
            foreach (var reference in obj.References) reference.Serialize(writer);
            Compact64bitInt.Write(writer, 0);
            Compact64bitInt.Write(writer, contentLength);
            writer.WriteBytes(obj.Content);
        }
        StreamObjectHeaderEnd.WriteEnd8Bit(writer, StreamObjectTypeHeaderEnd.ObjectGroupData);
        return writer.MoveToArray();
    }

    private static Partition Jcid(ExGuid id, uint jcid)
    {
        var writer = new BinaryWriterEx(sizeof(uint));
        writer.WriteUInt32(jcid);
        return new(id, StaticMetadataPartition, writer.MoveToArray(), []);
    }

    private static Partition Data(ExGuid id, IReadOnlyList<ExGuid> references,
        params (uint PropertyId, Action<BinaryWriterEx> WriteValue)[] properties)
    {
        var writer = new BinaryWriterEx();
        // MS-ONESTORE 2.6.1 and 2.7.8. Each OID has n=1 and a distinct GUID
        // index in this object's local mapping (CompactID n is the low byte).
        writer.WriteUInt32(0x80000000u | (uint)references.Count); // No OSID or context stream.
        for (int i = 0; i < references.Count; i++)
            writer.WriteUInt32(((uint)(i + 1) << 8) | references[i].Value);
        writer.WriteUInt16((ushort)properties.Length);
        foreach (var property in properties) writer.WriteUInt32(property.PropertyId);
        foreach (var property in properties) property.WriteValue(writer);
        return new(id, DataPartition, writer.MoveToArray(), references);
    }

    private static Action<BinaryWriterEx> Atom(byte[] bytes) => writer =>
    {
        writer.WriteUInt32((uint)bytes.Length);
        writer.WriteBytes(bytes);
    };

    private static void WriteRecord(BinaryWriterEx writer, StreamObjectTypeHeaderStart type, Action<BinaryWriterEx> serialize)
    {
        var body = new BinaryWriterEx();
        serialize(body);
        StreamObjectHeaderStart.WriteStart16Bit(writer, type, body.Length);
        body.CopyTo(writer);
    }

    private static byte[] EncodeFileName(string fileName, string extension, string paramName)
    {
        ArgumentNullException.ThrowIfNull(fileName, paramName);
        if (!fileName.EndsWith(extension, StringComparison.OrdinalIgnoreCase) ||
            fileName.AsSpan(0, fileName.Length - extension.Length).IsWhiteSpace() ||
            fileName.IndexOfAny(['/', '\\', ':', '*', '?', '"', '<', '>', '|']) >= 0 ||
            fileName.Any(char.IsControl))
            throw new ArgumentException($"Expected a leaf filename ending in {extension}.", paramName);
        return Utf16.GetBytes(fileName + '\0');
    }

    private static Guid GetFileIdentity(Guid? fileId) =>
        fileId == Guid.Empty ? throw new ArgumentException("The file identity must be nonempty.", nameof(fileId)) : fileId ?? Guid.NewGuid();

    internal static uint SectionNameCrc(string fileName) =>
        NameCrc(EncodeFileName(fileName, ".one", nameof(fileName)));

    private static uint NameCrc(ReadOnlySpan<byte> name)
    {
        // MS-ONESTORE 2.1.2 and 2.3.1. The published Example.one vector uses
        // the reflected IEEE polynomial, including the UTF-16LE NUL terminator.
        uint crc = uint.MaxValue;
        foreach (byte value in name)
        {
            crc ^= value;
            for (int bit = 0; bit < 8; bit++)
                crc = (crc >> 1) ^ ((crc & 1) == 0 ? 0u : 0xEDB88320u);
        }
        return ~crc;
    }

    private static Guid Xor(Guid left, Guid right)
    {
        Span<byte> a = stackalloc byte[16], b = stackalloc byte[16];
        left.TryWriteBytes(a);
        right.TryWriteBytes(b);
        for (int i = 0; i < a.Length; i++) a[i] ^= b[i];
        return new(a);
    }

    private static ExGuid NewId() => new(1, Guid.NewGuid());

    private sealed record Partition(ExGuid Id, ulong PartitionId, byte[] Content, IReadOnlyList<ExGuid> References);
}
