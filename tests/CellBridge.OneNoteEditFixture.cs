using System.Text;
using CellBridge.FssHttpB;
using static CellBridge.Tests.GraphFixture;

namespace CellBridge.Tests;

internal static class OneNoteEditFixture
{
    private static readonly Guid Roles = new("4A3717F8-1C14-49E7-9526-81D942DE1741");

    internal static (PutChangesSubRequestData Put, DataElement[] Elements) Upload(IReadOnlyList<StorageIndexMapping> proposed,
        IReadOnlyList<StorageIndexMapping> expected, params DataElement[] records)
    {
        var proposedIndex = Index(NewId(), proposed);
        var put = new PutChangesSubRequestData
        {
            StorageIndex = proposedIndex.DataElementExtendedGuid,
            Flags = 0x38,
            HasAdditionalFlags = true,
            AdditionalFlagsBits = 0x20,
        };
        if (expected.Count == 0) return (put, [proposedIndex, .. records]);
        var expectedIndex = Index(NewId(), expected);
        put.ExpectedStorageIndex = expectedIndex.DataElementExtendedGuid;
        return (put, [proposedIndex, expectedIndex, .. records]);
    }

    internal static IReadOnlyList<StorageIndexMapping> ReadMappings(GenericPartitionGraphSnapshot graph) =>
        StorageIndexPatch.Read(graph.Elements.Single(element => element.DataElementExtendedGuid.Equals(graph.StorageIndex)));

    internal static DataElement Index(ExGuid id, IEnumerable<StorageIndexMapping> mappings) =>
        new(DataElementType.StorageIndexDataElementData, id, SerialNumber.Null) { Data = StorageIndexPatch.Serialize(mappings) };

    internal static StorageIndexMapping CellMapping(CellId cell, DataElement manifest) =>
        new(StreamObjectTypeHeaderStart.StorageIndexCellMapping, null, cell, manifest.DataElementExtendedGuid, SerialNumber.Null);

    internal static StorageIndexMapping RevisionMapping(ExGuid revision, DataElement manifest) =>
        new(StreamObjectTypeHeaderStart.StorageIndexRevisionMapping, revision, null, manifest.DataElementExtendedGuid, SerialNumber.Null);

    internal static DataElement Cell(ExGuid id, ExGuid revision) =>
        StorageManifestBuilder.BuildCellManifestDataElement(id, SerialNumber.Null, revision);

    internal static DataElement Revision(ExGuid id, ExGuid revision, ExGuid parent, ExGuid group,
        params (uint Role, ExGuid Object)[] roots) =>
        Element(DataElementType.RevisionManifestDataElementData, id, writer =>
        {
            Record(writer, StreamObjectTypeHeaderStart.RevisionManifest, body => { revision.Serialize(body); parent.Serialize(body); });
            foreach (var (role, obj) in roots)
                Record(writer, StreamObjectTypeHeaderStart.RevisionManifestRootDeclare,
                    body => { new ExGuid(role, Roles).Serialize(body); obj.Serialize(body); });
            Record(writer, StreamObjectTypeHeaderStart.RevisionManifestObjectGroupReferences, group.Serialize);
        });

    internal static ExGuid NewId() => new(1, Guid.NewGuid());

    internal static byte[] U32(uint value) => [(byte)value, (byte)(value >> 8), (byte)(value >> 16), (byte)(value >> 24)];

    internal static byte[] Atom(string text)
    {
        var bytes = Encoding.Unicode.GetBytes(text);
        return [.. U32((uint)bytes.Length), .. bytes];
    }

    internal static byte[] Properties(ExGuid[] objects, CellId[] cells, params (uint Id, byte[] Value)[] props)
    {
        var writer = new BinaryWriterEx();
        writer.WriteUInt32((uint)objects.Length | (cells.Length == 0 ? 0x80000000u : 0));
        for (int i = 0; i < objects.Length; i++)
            writer.WriteUInt32(((uint)(i + 1) << 8) | objects[i].Value);
        if (cells.Length > 0)
        {
            writer.WriteUInt32((uint)cells.Length);
            for (int i = 0; i < cells.Length; i++)
                writer.WriteUInt32(((uint)(i + 1) << 8) | cells[i].ShortId.Value);
        }
        writer.WriteUInt16((ushort)props.Length);
        foreach (var prop in props) writer.WriteUInt32(prop.Id);
        foreach (var prop in props) writer.WriteBytes(prop.Value);
        return writer.ToArray();
    }

    internal sealed class SectionEdit
    {
        public readonly OneNoteOnlineStore Before = OneNoteOnlineStore.Read(OneNoteOnlineFactory.CreateSection("Notes.one"));
        public readonly ExGuid SectionBase, Text = NewId();
        public readonly CellId Page, History;
        public readonly DataElement SectionGroup, SectionRevision, SectionHead, PageGroup, PageRevision, PageHead;
        public readonly StorageIndexMapping SectionMapping, SectionRevisionMapping, PageMapping, PageRevisionMapping;

        public SectionEdit(bool withHistory = false)
        {
            SectionBase = Before.Graph.GetCurrentRevision(Before.DataCell);
            var sectionRevision = NewId();
            var pageRevision = NewId();
            Page = new(Before.DataCell.LongId, NewId());
            History = new(new(1, new("7111497F-1B6B-4209-9491-C98B04CF4C5A")), Page.ShortId);
            var series = NewId();
            var metadata = NewId();
            var pageManifest = NewId();
            var pageNode = NewId();
            var outline = NewId();
            var outlineElement = NewId();
            SectionGroup = Group(NewId(),
                new Item(Before.ContentRoot, 1, Properties([series], [], (0x24001C20, U32(1))), [series]),
                new Item(series, 4, U32(0x00060008)),
                new Item(series, 1, Properties([], [Page], (0x2C001D63, U32(1))), Cells: [Page]));
            SectionRevision = Revision(NewId(), sectionRevision, SectionBase, SectionGroup.DataElementExtendedGuid);
            SectionHead = Cell(NewId(), sectionRevision);
            SectionMapping = CellMapping(Before.DataCell, SectionHead);
            SectionRevisionMapping = RevisionMapping(sectionRevision, SectionRevision);

            // MS-ONESTORE 2.6.1. A page's reference to its version history is
            // a context ID in the page object space, not another page ID.
            byte[] withContext = [.. U32(0x40000001), .. U32(0x101), .. U32(0x40000000),
                .. U32(1), .. U32(0x201), 2, 0, .. U32(0x24001C1F), .. U32(0x3400347B), .. U32(1), .. U32(1)];
            PageGroup = Group(NewId(),
                new Item(pageManifest, 4, U32(0x00060037)),
                withHistory ? new Item(pageManifest, 1, withContext, [pageNode], Cells: [History])
                    : new Item(pageManifest, 1, Properties([pageNode], [], (0x24001C1F, U32(1))), [pageNode]),
                new Item(metadata, 4, U32(0x00020030)),
                new Item(metadata, 1, Properties([], [], (0x1C001CF3, Atom("Page")))),
                new Item(pageNode, 4, U32(0x0006000B)),
                new Item(pageNode, 1, Properties([outline], [], (0x24001C20, U32(1))), [outline]),
                new Item(outline, 4, U32(0x0006000C)),
                new Item(outline, 1, Properties([outlineElement], [], (0x24001C20, U32(1))), [outlineElement]),
                new Item(outlineElement, 4, U32(0x0006000D)),
                new Item(outlineElement, 1, Properties([Text], [], (0x24001C1F, U32(1))), [Text]),
                new Item(Text, 4, U32(0x0006000E)),
                new Item(Text, 1, Properties([], [], (0x1C001C22, Atom("First draft")))));
            PageRevision = Revision(NewId(), pageRevision, ExGuid.Null, PageGroup.DataElementExtendedGuid,
                (1, pageManifest), (2, metadata));
            PageHead = Cell(NewId(), pageRevision);
            PageMapping = CellMapping(Page, PageHead);
            PageRevisionMapping = RevisionMapping(pageRevision, PageRevision);
        }

        public (PutChangesSubRequestData Put, DataElement[] Elements) HistoryUpload()
        {
            var content = NewId();
            var metadata = NewId();
            var group = Group(NewId(),
                new Item(content, 4, U32(0x0006003C)),
                new Item(content, 1, Properties([], [], (0x24001C20, U32(0)))),
                new Item(metadata, 4, U32(0x00020046)),
                new Item(metadata, 1, Properties([], [], [])));
            var revision = NewId();
            var record = Revision(NewId(), revision, ExGuid.Null, group.DataElementExtendedGuid,
                (1, content), (2, metadata));
            var head = Cell(NewId(), revision);
            return Upload([CellMapping(History, head), RevisionMapping(revision, record)], [], record, group, head);
        }
    }
}
