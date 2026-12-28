namespace CellBridge.FssHttpB;

public static partial class OneNoteStandaloneReader
{
    private static readonly ExGuid HeaderStorageRoot = new(1, new("1A5A319C-C26B-41AA-B9C5-9BD8C44E07D4"));
    private static readonly ExGuid DataStorageRoot = new(2, DefaultContext.Guid);
    private static readonly CellId HeaderCell = new(DefaultContext, new(1, new("111E4CF3-7FEF-4087-AF6A-B9544ACD334D")));
    private static readonly ExGuid HeaderObject = new(1, new("B4760B1A-FBDF-4AE3-9D08-53219D8A8D21"));
    private static readonly Guid RevisionRole = new("4A3717F8-1C14-49E7-9526-81D942DE1741");

    private sealed partial class RevisionStoreInput
    {
        private RootedRevision ResolveRevision(ObjectSpace space, CellId cell, ExGuid head, bool isRootSpace)
        {
            var chain = new Stack<Revision>();
            for (Revision? revision = space.Revisions[head]; revision is not null; revision = revision.Dependency)
            {
                VisitNode();
                chain.Push(revision);
            }

            var declarations = new Dictionary<ExGuid, Declaration>();
            var roots = new SortedDictionary<uint, ExGuid>();
            foreach (var revision in chain)
            {
                VisitReferences(revision.Roots.Count);
                foreach (var (role, id) in revision.Roots) roots[role] = id;
                foreach (var (id, declaration) in revision.Objects)
                {
                    VisitNode();
                    if (declaration.UpdatesObject && !declarations.ContainsKey(id))
                        throw Invalid("A revised OneNote TOC object is absent from the dependency revision.");
                    declarations[id] = declaration;
                }
            }

            CheckRootClasses(cell, isRootSpace, roots, declarations);

            var pending = new Queue<ExGuid>();
            var queued = new HashSet<ExGuid>();
            foreach (var root in roots.Values) Enqueue(root);
            if (queued.Count != roots.Count) throw Invalid("OneNote object has more than one effective root role.");
            var objects = new List<ImportedObject>();
            while (pending.TryDequeue(out var id))
            {
                VisitNode();
                if (!declarations.TryGetValue(id, out var declaration))
                    throw Invalid("Unresolved standalone OneNote object reference.");
                var obj = ReadObject(cell, id, declaration);
                objects.Add(obj);
                foreach (var reference in obj.ObjectReferences) Enqueue(reference);
            }
            return new(cell, head, roots, objects);

            void Enqueue(ExGuid id)
            {
                if (!id.IsNull && queued.Add(id)) pending.Enqueue(id);
            }
        }

        // MS-ONE 2.1.10 and 2.1.14–17. An active page can point to the history
        // context and the history can point to other versions of the same page.
        private void CheckRootClasses(CellId cell, bool isRootSpace, SortedDictionary<uint, ExGuid> roots,
            Dictionary<ExGuid, Declaration> declarations)
        {
            uint Class(uint role)
            {
                if (!roots.TryGetValue(role, out var id)) return 0;
                if (!declarations.TryGetValue(id, out var declaration)) throw Invalid("Unresolved standalone OneNote revision root.");
                return declaration.Jcid;
            }

            uint content = Class(1), metadata = Class(2), version = Class(4);
            bool valid = isRootSpace
                ? isToc ? content == TocContainer && roots.Count == 1
                    : content == 0x00060007 && metadata == 0x00020031 && roots.Count == 2 && cell.LongId.Equals(DefaultContext)
                : content switch
                {
                    0x00060037 => metadata is 0x00020030 or 0x00020038 && version is 0 or 0x00020044,
                    0x0006003C => metadata == 0x00020046 && version == 0 && cell.LongId.Equals(HistoryContext),
                    _ => false,
                };
            if (!valid) throw Unsupported("Unsupported standalone OneNote object-space root classes.");
        }

        private ImportedObject ReadObject(CellId cell, ExGuid id, Declaration declaration)
        {
            // The property payload already uses the online CompactID layout
            // (MS-ONESTORE 2.7.8). Preserve its slots and supply the outer arrays.
            if (declaration.Data.Length > Math.Min(limits.MaxPayloadBytes, MaximumSize) - _rootedPropertyBytes)
                throw Invalid("Standalone OneNote rooted property byte budget exceeded.");
            _rootedPropertyBytes += declaration.Data.Length;
            var reader = new BinaryReaderEx(declaration.Data);
            var (oids, flags) = ReadStream(reader, declaration.Table);
            bool hasContexts = (flags & ExtendedStreamsPresent) != 0;
            var cellReferences = new List<CellId>();
            bool hasCellStream = (flags & OsidStreamNotPresent) == 0;
            if (hasCellStream)
            {
                var (spaces, spaceFlags) = ReadStream(reader, declaration.Table);
                if (spaceFlags != (hasContexts ? ExtendedStreamsPresent : 0))
                    throw Invalid("Inconsistent standalone OneNote object-space stream flags.");
                foreach (var space in spaces)
                {
                    if (space.Equals(cell.ShortId)) throw Invalid("OneNote OSID stream references its containing object space.");
                    cellReferences.Add(space.IsNull ? new(ExGuid.Null, ExGuid.Null) : new(DefaultContext, space));
                }
                if (hasContexts)
                {
                    var (contexts, contextFlags) = ReadStream(reader, declaration.Table);
                    if (contextFlags != 0 || contexts.Any(context => context.Equals(DefaultContext)))
                        throw Invalid("Invalid standalone OneNote context stream.");
                    foreach (var context in contexts)
                        cellReferences.Add(context.IsNull ? new(ExGuid.Null, ExGuid.Null) : new(context, cell.ShortId));
                }
            }
            else if (hasContexts)
            {
                throw Invalid("Standalone OneNote contexts require an object-space stream.");
            }

            if (isToc && cellReferences.Count != 0)
                throw Invalid("Standalone OneNote TOC objects cannot carry cell reference slots.");
            if (declaration.Flags != ((oids.Length == 0 ? 0u : 1u) | (cellReferences.Count == 0 ? 0u : 2u)))
                throw Invalid("OneNote object declaration disagrees with its reference streams.");
            return new(id, declaration.Jcid, declaration.Data, oids, cellReferences, declaration.File?.Id);
        }

        private (ExGuid[] References, uint Flags) ReadStream(BinaryReaderEx reader, Dictionary<uint, Guid> table)
        {
            uint header = reader.ReadUInt32();
            int count = (int)(header & 0x00FFFFFF);
            var ids = new BinaryReaderEx(reader.ReadMemory(count * 4));
            VisitReferences(count);
            var result = new ExGuid[count];
            for (int i = 0; i < result.Length; i++) result[i] = Resolve(ids.ReadUInt32(), table);
            return (result, header & 0xC0000000);
        }

        private GenericPartitionGraphSnapshot BuildGraph(OneNoteOnlineHeader header, ExGuid rootSpace,
            IEnumerable<RootedRevision> revisions)
        {
            var elements = new List<DataElement>();
            var mappings = new List<StorageIndexMapping>();
            var emittedRevisions = new HashSet<ExGuid>();
            var fileBlobs = new Dictionary<Guid, ExGuid>();
            var serialGuid = Guid.NewGuid();
            ulong sequence = 0;
            long payload = 0;
            long maxPayload = Math.Min(limits.MaxPayloadBytes, MaximumSize);
            SerialNumber NextSerial() => new(serialGuid, ++sequence);

            var manifest = new BinaryWriterEx();
            StreamObjectHeaderStart.WriteStart16Bit(manifest, StreamObjectTypeHeaderStart.StorageManifestSchemaGUID, 16);
            manifest.WriteGuid(isToc ? OneNoteOnlineStore.TableOfContentsSchema : OneNoteOnlineStore.SectionSchema);
            WriteRoot(manifest, StreamObjectTypeHeaderStart.StorageManifestRootDeclare, HeaderStorageRoot, HeaderCell);
            WriteRoot(manifest, StreamObjectTypeHeaderStart.StorageManifestRootDeclare, DataStorageRoot, new CellId(DefaultContext, rootSpace));
            var manifestId = AddElement(DataElementType.StorageManifestDataElementData, manifest.MoveToArray());
            AddMapping(StreamObjectTypeHeaderStart.StorageIndexManifestMapping, null, null, manifestId);

            var headerRevision = NewId();
            AddCell(HeaderCell, headerRevision);
            AddRevision(headerRevision, [(1u, HeaderObject)], [new(HeaderObject, null, WriteHeader(header), [], [])]);
            foreach (var revision in revisions)
            {
                if (revision.Cell.Equals(HeaderCell)) throw Invalid("A OneNote object space uses the reserved header cell.");
                AddCell(revision.Cell, revision.Id);
                // Multiple context labels may select the same immutable revision.
                if (emittedRevisions.Add(revision.Id))
                    AddRevision(revision.Id, revision.Roots.Select(pair => (pair.Key, pair.Value)), revision.Objects);
            }

            var index = AddElement(DataElementType.StorageIndexDataElementData, StorageIndexPatch.Serialize(mappings));
            return GenericPartitionGraphSnapshot.Create(elements, index, limits);

            ExGuid AddElement(DataElementType type, byte[] data)
            {
                CheckElement(data.Length);
                var id = NewId();
                payload += data.Length;
                elements.Add(new(type, id, NextSerial()) { Data = data });
                return id;
            }

            void CheckElement(int length)
            {
                if (elements.Count >= limits.MaxElements || length > maxPayload - payload)
                    throw Invalid("Standalone OneNote output element or payload budget exceeded.");
            }

            void AddMapping(StreamObjectTypeHeaderStart type, ExGuid? revision, CellId? cell, ExGuid element)
            {
                VisitReferences();
                mappings.Add(new(type, revision, cell, element, NextSerial()));
            }

            void AddCell(CellId cell, ExGuid head)
            {
                CheckElement(0);
                var target = NewId();
                var element = StorageManifestBuilder.BuildCellManifestDataElement(target, NextSerial(), head);
                CheckElement(element.Data!.Length);
                payload += element.Data.Length;
                elements.Add(element);
                AddMapping(StreamObjectTypeHeaderStart.StorageIndexCellMapping, null, cell, target);
            }

            void AddRevision(ExGuid head, IEnumerable<(uint Role, ExGuid Id)> roots, List<ImportedObject> objects)
            {
                // Compact the effective snapshot into a base-free revision.
                foreach (var obj in objects)
                    if (obj.FileId is Guid id && !fileBlobs.ContainsKey(id))
                        fileBlobs.Add(id, AddFileBlob(_inlineFiles[id]));
                int groupSize = GetGroupSize(objects, fileBlobs);
                CheckElement(groupSize);
                var group = AddElement(DataElementType.ObjectGroupDataElementData, WriteGroup(objects, fileBlobs, groupSize));
                var writer = new BinaryWriterEx();
                WriteRoot(writer, StreamObjectTypeHeaderStart.RevisionManifest, head, ExGuid.Null);
                foreach (var (role, id) in roots)
                    WriteRoot(writer, StreamObjectTypeHeaderStart.RevisionManifestRootDeclare, new ExGuid(role, RevisionRole), id);
                StreamObjectHeaderStart.WriteStart16Bit(writer, StreamObjectTypeHeaderStart.RevisionManifestObjectGroupReferences,
                    group.GetSerializedLength());
                group.Serialize(writer);
                var target = AddElement(DataElementType.RevisionManifestDataElementData, writer.MoveToArray());
                AddMapping(StreamObjectTypeHeaderStart.StorageIndexRevisionMapping, head, null, target);
            }

            ExGuid AddFileBlob(ReadOnlyMemory<byte> data)
            {
                // The OneNote File Data partition uses a BinaryItem inside the
                // FSSHTTPB Object Data BLOB envelope.
                int length = checked(Compact64bitInt.GetSerializedLength((ulong)data.Length) + data.Length);
                int size = checked(StreamObjectHeaderStart.Get32BitHeaderSize(length) + length);
                CheckElement(size);
                var writer = new BinaryWriterEx(size);
                StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.ObjectDataBLOB, length);
                Compact64bitInt.Write(writer, (ulong)data.Length);
                writer.WriteBytes(data.Span);
                return AddElement(DataElementType.ObjectDataBLOBDataElementData, writer.MoveToArray());
            }
        }

        private static byte[] WriteHeader(OneNoteOnlineHeader header)
        {
            var writer = new BinaryWriterEx();
            writer.WriteUInt32(OsidStreamNotPresent);
            writer.WriteUInt16(4);
            writer.WriteUInt32(0x1C001D94); // File identity.
            writer.WriteUInt32(0x1C001D95); // Ancestor identity.
            writer.WriteUInt32(0x14001D99); // Last writer version.
            writer.WriteUInt32(0x14001D93); // Name CRC.
            writer.WriteUInt32(16);
            writer.WriteGuid(header.FileId);
            writer.WriteUInt32(16);
            writer.WriteGuid(header.AncestorFileId);
            writer.WriteUInt32(header.LastWriterVersion!.Value);
            writer.WriteUInt32(header.NameCrc);
            return writer.MoveToArray();
        }

        private static int GetGroupSize(List<ImportedObject> objects, Dictionary<Guid, ExGuid> fileBlobs)
        {
            int length = 6; // Two compound headers and two end markers.
            foreach (var obj in objects)
            {
                length = checked(length + 2 + DeclarationLength(obj.Id, obj.Data.Length, obj.ObjectReferences.Count, obj.CellReferences.Count));
                int body = ObjectBodyLength(obj);
                length = checked(length + StreamObjectHeaderStart.Get32BitHeaderSize(body) + body);
                if (obj.Jcid is not null)
                    length = checked(length + 2 + DeclarationLength(obj.Id, 4, 0, 0) +
                        StreamObjectHeaderStart.Get32BitHeaderSize(7) + 7);
                if (obj.FileId is Guid fileId)
                {
                    int blobLength = fileBlobs[fileId].GetSerializedLength();
                    int referenceLength = 2 + blobLength;
                    length = checked(length + 2 + obj.Id.GetSerializedLength() + blobLength + 3 +
                        StreamObjectHeaderStart.Get32BitHeaderSize(referenceLength) + referenceLength);
                }
            }
            return length;
        }

        private static byte[] WriteGroup(List<ImportedObject> objects, Dictionary<Guid, ExGuid> fileBlobs, int size)
        {
            var writer = new BinaryWriterEx(size);
            StreamObjectHeaderStart.WriteStart16Bit(writer, StreamObjectTypeHeaderStart.ObjectGroupDeclarations, 0);
            foreach (var obj in objects)
            {
                if (obj.Jcid is not null) Declare(obj.Id, 4, 4, 0, 0);
                Declare(obj.Id, 1, obj.Data.Length, obj.ObjectReferences.Count, obj.CellReferences.Count);
                if (obj.FileId is Guid fileId)
                {
                    var blob = fileBlobs[fileId];
                    StreamObjectHeaderStart.WriteStart16Bit(writer, StreamObjectTypeHeaderStart.ObjectGroupObjectBLOBDataDeclaration,
                        obj.Id.GetSerializedLength() + blob.GetSerializedLength() + 3);
                    obj.Id.Serialize(writer);
                    blob.Serialize(writer);
                    Compact64bitInt.Write(writer, 2); // File Data partition.
                    Compact64bitInt.Write(writer, 0);
                    Compact64bitInt.Write(writer, 0);
                }
            }
            StreamObjectHeaderEnd.WriteEnd8Bit(writer, StreamObjectTypeHeaderEnd.ObjectGroupDeclarations);
            StreamObjectHeaderStart.WriteStart16Bit(writer, StreamObjectTypeHeaderStart.ObjectGroupData, 0);
            foreach (var obj in objects)
            {
                if (obj.Jcid is uint jcid)
                {
                    StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.ObjectGroupObjectData, 7);
                    Compact64bitInt.Write(writer, 0); // Object references.
                    Compact64bitInt.Write(writer, 0); // Cell references.
                    Compact64bitInt.Write(writer, 4);
                    writer.WriteUInt32(jcid);
                }

                StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.ObjectGroupObjectData, ObjectBodyLength(obj));
                Compact64bitInt.Write(writer, (ulong)obj.ObjectReferences.Count);
                foreach (var id in obj.ObjectReferences) id.Serialize(writer);
                Compact64bitInt.Write(writer, (ulong)obj.CellReferences.Count);
                foreach (var cell in obj.CellReferences) cell.Serialize(writer);
                Compact64bitInt.Write(writer, (ulong)obj.Data.Length);
                writer.WriteBytes(obj.Data.Span);
                if (obj.FileId is Guid fileId)
                {
                    var blob = fileBlobs[fileId];
                    StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.ObjectGroupObjectDataBLOBReference,
                        2 + blob.GetSerializedLength());
                    Compact64bitInt.Write(writer, 0); // Object references.
                    Compact64bitInt.Write(writer, 0); // Cell references.
                    blob.Serialize(writer);
                }
            }
            StreamObjectHeaderEnd.WriteEnd8Bit(writer, StreamObjectTypeHeaderEnd.ObjectGroupData);
            return writer.MoveToArray();

            void Declare(ExGuid id, ulong partition, int length, int objects, int cells)
            {
                StreamObjectHeaderStart.WriteStart16Bit(writer, StreamObjectTypeHeaderStart.ObjectGroupObjectDeclare,
                    DeclarationLength(id, length, objects, cells));
                id.Serialize(writer);
                Compact64bitInt.Write(writer, partition);
                Compact64bitInt.Write(writer, (ulong)length);
                Compact64bitInt.Write(writer, (ulong)objects);
                Compact64bitInt.Write(writer, (ulong)cells);
            }
        }

        private static int ObjectBodyLength(ImportedObject obj) =>
            checked(Compact64bitInt.GetSerializedLength((ulong)obj.ObjectReferences.Count) +
                obj.ObjectReferences.Sum(id => id.GetSerializedLength()) +
                Compact64bitInt.GetSerializedLength((ulong)obj.CellReferences.Count) +
                obj.CellReferences.Sum(cell => cell.LongId.GetSerializedLength() + cell.ShortId.GetSerializedLength()) +
                Compact64bitInt.GetSerializedLength((ulong)obj.Data.Length) + obj.Data.Length);

        private static int DeclarationLength(ExGuid id, int length, int objects, int cells) =>
            id.GetSerializedLength() + 1 + Compact64bitInt.GetSerializedLength((ulong)length) +
            Compact64bitInt.GetSerializedLength((ulong)objects) + Compact64bitInt.GetSerializedLength((ulong)cells);
    }

    private static void WriteRoot(BinaryWriterEx writer, StreamObjectTypeHeaderStart type, ExGuid role, CellId cell)
    {
        StreamObjectHeaderStart.WriteStart16Bit(writer, type,
            role.GetSerializedLength() + cell.LongId.GetSerializedLength() + cell.ShortId.GetSerializedLength());
        role.Serialize(writer);
        cell.Serialize(writer);
    }

    private static void WriteRoot(BinaryWriterEx writer, StreamObjectTypeHeaderStart type, ExGuid first, ExGuid second)
    {
        StreamObjectHeaderStart.WriteStart16Bit(writer, type, first.GetSerializedLength() + second.GetSerializedLength());
        first.Serialize(writer);
        second.Serialize(writer);
    }

    private static ExGuid NewId() => new(1, Guid.NewGuid());

    private sealed record RootedRevision(CellId Cell, ExGuid Id, SortedDictionary<uint, ExGuid> Roots, List<ImportedObject> Objects);
    private sealed record ImportedObject(ExGuid Id, uint? Jcid, ReadOnlyMemory<byte> Data,
        IReadOnlyList<ExGuid> ObjectReferences, IReadOnlyList<CellId> CellReferences, Guid? FileId = null);
}
