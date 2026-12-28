using System.IO.Compression;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Client.Excel;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using Xunit.Abstractions;

namespace CellBridge.Client.Tests;

public sealed class ExcelCollaborationCheckpointTests(ITestOutputHelper output)
{
    private const string Workbook = "xl/workbook.xml";
    private const string Worksheet = "xl/worksheets/sheet1.xml";
    private const string Media = "xl/media/test.bin";
    private const int MediaBytes = 2 * 1024 * 1024;
    private const string DocumentId = "test-document";
    private const string SheetUidText = "{22222222-2222-2222-2222-222222222222}";
    private const string RevisionIdText = "{12345678-9ABC-4DEF-9ABC-123456789DEF}";
    private static readonly Guid SheetUid = Guid.Parse(SheetUidText);
    private static readonly Guid RevisionId = Guid.Parse(RevisionIdText);
    private static readonly XNamespace S = ExcelPackage.S;
    private static readonly XNamespace Revision = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
    private static readonly XNamespace Revision6 = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision6";
    private static readonly XNamespace Revision10 = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10";
    private static readonly XNamespace Compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private static readonly CellBridgeActor Owner = new(new("owner", "owner", "owner"), CanCreate: true);

    [Fact]
    public async Task PreflightReadsOnlyCheckpointPartsAndWritesNothing()
    {
        var (parent, store, _, _) = await OpenParentAsync(withMedia: true, withPointer: true);
        using var source = parent;
        source.Position = 5;
        var index = source.ZipIndex!;
        var media = index.Entries.Single(entry => entry.FullName == Media);
        var mediaHandles = source.ChunkMap.Slices.Where(slice => slice.StartOffset < media.LocalHeaderOffset +
            media.LocalRecordLength && slice.StartOffset + slice.Length > media.LocalHeaderOffset)
            .Select(slice => slice.ElementHandle).ToHashSet();
        Assert.NotEmpty(mediaHandles);
        var writesBefore = store.Writes;

        Assert.True(await ExcelCollaborationCheckpoint.CanCheckpointAsync(source, SheetUid, default));

        Assert.Equal(5, source.Position);
        Assert.Same(index, source.ZipIndex);
        Assert.Equal(writesBefore, store.Writes);
        Assert.DoesNotContain(store.Opened, mediaHandles.Contains);
        var readBytes = store.Opened.Sum(handle => handle.Length);
        Assert.InRange(readBytes, 1, 8 * 1024);
        output.WriteLine($"Preflight fetched {readBytes:N0} physical bytes in {store.Opened.Count} reads " +
            $"from a {source.Length:N0}-byte ZIP with {MediaBytes:N0} media bytes and made no content writes.");

        using var edit = Assert.IsType<CompositePackageStream>(await ExcelCollaborationCheckpoint.CreateAsync(source,
            [(SheetUid, new("A1", ExcelCellValue.Boolean(true))),
             (SheetUid, new("XFD1048576", ExcelCellValue.String("new")))], DocumentId, 17, RevisionId, default));
        Assert.DoesNotContain(store.Opened, mediaHandles.Contains);
    }

    [Fact]
    public async Task PreflightAcceptsOrdinaryFormulasAndSharedStrings()
    {
        const string sharedStrings = "xl/sharedStrings.xml";
        const string calcChain = "xl/calcChain.xml";
        var (parent, _, _, _) = await OpenParentAsync(modify: (path, part) =>
        {
            if (path == Worksheet)
            {
                var row = part.Element(S + "sheetData")!.Element(S + "row")!;
                row.Add(new XElement(S + "c", new XAttribute("r", "B1"), new XAttribute("t", "s"),
                    new XElement(S + "v", "0")),
                    new XElement(S + "c", new XAttribute("r", "C1"), new XElement(S + "f", "A1+1"),
                        new XElement(S + "v", "8")));
            }
            if (path == "[Content_Types].xml")
            {
                AddContentType(part, sharedStrings);
                AddContentType(part, calcChain);
            }
            if (path == "xl/_rels/workbook.xml.rels")
            {
                AddRelationship(part, sharedStrings);
                AddRelationship(part, calcChain);
            }
        }, extraParts: new Dictionary<string, XElement>
        {
            [sharedStrings] = new(S + "sst", new XAttribute("count", 1), new XAttribute("uniqueCount", 1),
                new XElement(S + "si", new XElement(S + "t", "original"))),
            [calcChain] = new(S + "calcChain", new XElement(S + "c", new XAttribute("r", "C1"), new XAttribute("i", 1)))
        });
        using var source = parent;
        Assert.True(await ExcelCollaborationCheckpoint.CanCheckpointAsync(source, SheetUid, default));
        using var edit = Assert.IsType<CompositePackageStream>(await ExcelCollaborationCheckpoint.CreateAsync(source,
            [(SheetUid, new("B1", ExcelCellValue.Number(3))), (SheetUid, new("C1", ExcelCellValue.Blank))],
            DocumentId, 17, RevisionId, default));
        Assert.False(edit.ProjectedEntries!.ContainsKey(calcChain));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task PreflightAndSaveUseTheSameCacheBudgetForEachGroupOfParts(bool oversizedWorksheet)
    {
        const int mib = 1024 * 1024;
        const string sharedStrings = "xl/sharedStrings.xml";
        var (parent, store, _, _) = await OpenParentAsync(modify: (path, part) =>
        {
            if (path == Worksheet)
                part.Add(DistinctComment(oversizedWorksheet ? 4 * mib : 2 * mib, seed: 1));
            if (path == "[Content_Types].xml")
                AddContentType(part, sharedStrings);
            if (path == "xl/_rels/workbook.xml.rels")
                AddRelationship(part, sharedStrings);
        }, extraParts: new Dictionary<string, XElement>
        {
            [sharedStrings] = new(S + "sst", DistinctComment(2 * mib, seed: 2),
                new XAttribute("count", 0), new XAttribute("uniqueCount", 0))
        });
        using var source = parent;
        Assert.True(source.Length > 4 * mib);

        Assert.Equal(!oversizedWorksheet, await ExcelCollaborationCheckpoint.CanCheckpointAsync(source, SheetUid, default));
        if (oversizedWorksheet)
        {
            var worksheet = source.ZipIndex!.Entries.Single(entry => entry.FullName == Worksheet);
            var worksheetHandles = source.ChunkMap.Slices.Where(slice => slice.StartOffset >= worksheet.LocalHeaderOffset &&
                slice.StartOffset + slice.Length <= worksheet.LocalHeaderOffset + worksheet.LocalRecordLength)
                .Select(slice => slice.ElementHandle).ToHashSet();
            Assert.NotEmpty(worksheetHandles);
            await Assert.ThrowsAsync<InvalidDataException>(() => CreateAsync(source, SheetUid).AsTask());
            Assert.DoesNotContain(store.Opened, worksheetHandles.Contains);
            return;
        }

        using var edit = Assert.IsType<CompositePackageStream>(await CreateAsync(source, SheetUid, ExcelCellValue.String("new")));
        var bytes = edit.ToArray();
        Assert.Equal(ExcelCellValue.String("new"), Assert.Single(ExcelWorkbook.ReadRange(bytes, 1, "A1")).Value);
        using var zip = new ZipArchive(new MemoryStream(bytes));
        Assert.Equal("1", (string?)ReadPart(zip, sharedStrings).Attribute("count"));

        static XComment DistinctComment(int length, int seed)
        {
            // Repeated text could collapse to a handful of physical chunks.
            byte[] data = new byte[length / 4 * 3];
            new Random(seed).NextBytes(data);
            return new XComment(Convert.ToBase64String(data));
        }
    }

    [Fact]
    public async Task ReplaysInOrderAndRetainsMediaWithoutLoadingIt()
    {
        var (parent, store, service, media) = await OpenParentAsync(withMedia: true, withPointer: true);
        using var source = parent;
        source.Position = 5;
        var originalMedia = source.ZipIndex!.Entries.Single(entry => entry.FullName == Media);
        var mediaHandles = source.ChunkMap.Slices.Where(slice => slice.StartOffset < originalMedia.LocalHeaderOffset +
            originalMedia.LocalRecordLength && slice.StartOffset + slice.Length > originalMedia.LocalHeaderOffset)
            .Select(slice => slice.ElementHandle).ToHashSet();
        using var edit = Assert.IsType<CompositePackageStream>(await ExcelCollaborationCheckpoint.CreateAsync(source,
            [(SheetUid, new("A1", ExcelCellValue.Number(41))),
             (SheetUid, new("B1", ExcelCellValue.String("new & text"))),
             (SheetUid, new("$a$1", ExcelCellValue.Number(42)))], DocumentId, 17, RevisionId, default));

        Assert.Equal(5, source.Position);
        Assert.Equal(0, edit.Position);
        Assert.Same(originalMedia, edit.ProjectedEntries![Media]);
        Assert.Contains(edit.Segments, segment => segment.IsSource &&
            segment.SourceOffset <= originalMedia.LocalHeaderOffset &&
            segment.SourceOffset + segment.Length >= originalMedia.LocalHeaderOffset + originalMedia.LocalRecordLength);
        Assert.DoesNotContain(store.Opened, mediaHandles.Contains);
        var literalBytes = edit.Segments.Where(segment => !segment.IsSource).Sum(segment => segment.Length);
        Assert.InRange(literalBytes, 1, 4096);
        output.WriteLine($"Source ZIP {source.Length:N0} bytes with {MediaBytes:N0} media bytes. " +
            $"Checkpoint fetched {store.Opened.Sum(handle => handle.Length):N0} physical bytes " +
            $"across {store.Opened.Count} content reads and emitted {literalBytes:N0} ZIP literal bytes.");

        source.Dispose();
        var bytes = edit.ToArray();
        using var zip = new ZipArchive(new MemoryStream(bytes));
        using var mediaPart = zip.GetEntry(Media)!.Open();
        var extractedMedia = new byte[MediaBytes];
        mediaPart.ReadExactly(extractedMedia);
        Assert.Equal(-1, mediaPart.ReadByte());
        Assert.Equal(media, extractedMedia);

        var pointer = AssertPointer(ReadPart(zip, Workbook));
        Assert.Equal("45", (string?)pointer.Attribute(Revision6 + "coauthVersionLast"));
        Assert.Equal("46", (string?)pointer.Attribute(Revision6 + "coauthVersionMax"));
        var cells = ExcelWorkbook.ReadRange(bytes, 1, "A1:B1");
        Assert.Equal([ExcelCellValue.Number(42), ExcelCellValue.String("new & text")], cells.Select(cell => cell.Value));
        Assert.NotNull(await service.CreateAsync("/replayed.xlsx", bytes, Owner));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("{00000000-0000-0000-0000-000000000000}")]
    public async Task EmptyUidMatchesMissingOrZeroUidAndNoOpStillWritesThePointer(string? worksheetUid)
    {
        var (parent, _, _, _) = await OpenParentAsync(worksheetUid);
        using var source = parent;
        Assert.True(await ExcelCollaborationCheckpoint.CanCheckpointAsync(source, Guid.Empty, default));
        using var edit = Assert.IsType<CompositePackageStream>(await CreateAsync(source, Guid.Empty));

        Assert.Same(source.ZipIndex!.Entries.Single(entry => entry.FullName == Worksheet),
            edit.ProjectedEntries![Worksheet]);
        using var zip = new ZipArchive(edit, ZipArchiveMode.Read, leaveOpen: true);
        var workbook = ReadPart(zip, Workbook);
        var pointer = AssertPointer(workbook);
        Assert.Equal(Revision, pointer.GetNamespaceOfPrefix("xr"));
        Assert.Equal(Revision10, pointer.GetNamespaceOfPrefix("xr10"));
        Assert.Equal(["xr", "xr10"], ((string)workbook.Attribute(Compatibility + "Ignorable")!).Split(' '));
    }

    [Theory]
    [InlineData(null, SheetUidText)]
    [InlineData(SheetUidText, "{00000000-0000-0000-0000-000000000000}")]
    [InlineData(SheetUidText, "{33333333-3333-3333-3333-333333333333}")]
    [InlineData("invalid-uid", "{00000000-0000-0000-0000-000000000000}")]
    public async Task RejectsMissingOrIncorrectSheetIdentity(string? worksheetUid, string editUid)
    {
        var (parent, _, _, _) = await OpenParentAsync(worksheetUid);
        using var source = parent;
        Assert.False(await ExcelCollaborationCheckpoint.CanCheckpointAsync(source, Guid.Parse(editUid), default));
        Assert.Null(await CreateAsync(source, Guid.Parse(editUid)));
    }

    [Fact]
    public async Task RejectsMultiSheetWorkbooksWithoutReadingTheirWorksheets()
    {
        var (parent, store, _, _) = await OpenParentAsync(secondSheet: true);
        using var source = parent;
        var sheets = source.ZipIndex!.Entries.Where(entry => entry.FullName.StartsWith("xl/worksheets/", StringComparison.Ordinal))
            .ToArray();
        Assert.Equal(2, sheets.Length);
        var sheetHandles = sheets.SelectMany(entry => source.ChunkMap.Slices.Where(slice =>
                slice.StartOffset >= entry.LocalHeaderOffset &&
                slice.StartOffset + slice.Length <= entry.LocalHeaderOffset + entry.LocalRecordLength))
            .Select(slice => slice.ElementHandle).ToHashSet();
        Assert.True(sheetHandles.Count >= 2);
        Assert.False(await ExcelCollaborationCheckpoint.CanCheckpointAsync(source, SheetUid, default));
        Assert.DoesNotContain(store.Opened, sheetHandles.Contains);
        Assert.Null(await CreateAsync(source, SheetUid));
        Assert.DoesNotContain(store.Opened, sheetHandles.Contains);
    }

    [Theory]
    [InlineData("<autoFilter ref='A1:A2'><filterColumn colId='0'><filters><filter val='7'/></filters></filterColumn></autoFilter>")]
    [InlineData("<sheetProtection sheet='1'/>")]
    public async Task RejectsFilteredOrProtectedTargets(string worksheetTail)
    {
        var (parent, _, _, _) = await OpenParentAsync(worksheetTail: worksheetTail);
        using var source = parent;
        Assert.False(await ExcelCollaborationCheckpoint.CanCheckpointAsync(source, SheetUid, default));
        var operation = CreateAsync(source, SheetUid, ExcelCellValue.Number(48));
        if (worksheetTail.StartsWith("<sheetProtection", StringComparison.Ordinal))
            await Assert.ThrowsAsync<NotSupportedException>(() => operation.AsTask());
        else
            Assert.Null(await operation);
    }

    [Theory]
    [InlineData("<mergeCells><mergeCell ref='C7:D7'/></mergeCells>")]
    [InlineData("<protectedRanges><protectedRange sqref='C7' name='Locked'/></protectedRanges>")]
    [InlineData("<tableParts count='1'/>")]
    [InlineData("<sheetPr filterMode='1'/>")]
    public async Task PreflightRejectsWorksheetRestrictionsAwayFromTheFirstCell(string worksheetTail)
    {
        var (parent, _, _, _) = await OpenParentAsync(worksheetTail: worksheetTail);
        using var source = parent;
        Assert.False(await ExcelCollaborationCheckpoint.CanCheckpointAsync(source, SheetUid, default));
    }

    [Theory]
    [InlineData("r='C7'", "<f t='shared' si='0' ref='C7:C8'>A7</f>")]
    [InlineData("r='C7'", "<f t='array' ref='C7:D8'>A7</f>")]
    [InlineData("r='C7'", "<f t='dataTable' ref='C7:D8'/>")]
    [InlineData("r='C7'", "<f t='normal' ref='C7:D8'>A7</f>")]
    [InlineData("r='C7' cm='1'", "<v>2</v>")]
    [InlineData("r='C7' vm='1'", "<v>2</v>")]
    [InlineData("r='C8'", "<v>2</v>")]
    [InlineData("r='C7' t='s'", "<v>9</v>")]
    public async Task PreflightRejectsSpecialOrMalformedCellsElsewhereOnTheSheet(string attributes, string children)
    {
        var (parent, _, _, _) = await OpenParentAsync(modify: (path, part) =>
        {
            if (path == Worksheet)
                part.Element(S + "sheetData")!.Add(new XElement(S + "row", new XAttribute("r", 7),
                    XElement.Parse($"<c xmlns='{S}' {attributes}>{children}</c>")));
        });
        using var source = parent;
        Assert.False(await ExcelCollaborationCheckpoint.CanCheckpointAsync(source, SheetUid, default));
    }

    [Theory]
    [InlineData("workbookProtection")]
    [InlineData("revisionPtr")]
    public async Task PreflightRejectsUnsupportedWorkbookMetadata(string name)
    {
        var (parent, _, _, _) = await OpenParentAsync(withPointer: true, modify: (path, part) =>
        {
            if (path == Workbook)
                part.Add(new XElement((name == "revisionPtr" ? Revision : S) + name));
        });
        using var source = parent;
        Assert.False(await ExcelCollaborationCheckpoint.CanCheckpointAsync(source, SheetUid, default));
    }

    [Fact]
    public async Task PreflightRejectsExpandedPackageOverTheExcelLimitWithoutReadingIt()
    {
        var (parent, store, _, _) = await OpenParentAsync(withLargePart: true);
        using var source = parent;
        Assert.InRange(source.Length, 1, new ExcelWorkbookLimits().MaxPackageBytes);
        Assert.True(source.ZipIndex!.TotalExpandedBytes > new ExcelWorkbookLimits().MaxExpandedBytes);
        Assert.False(await ExcelCollaborationCheckpoint.CanCheckpointAsync(source, SheetUid, default));
        Assert.Empty(store.Opened);
    }

    [Fact]
    public async Task PreflightRejectsWorksheetXmlOverTheNestingLimit()
    {
        var (parent, _, _, _) = await OpenParentAsync(modify: (path, part) =>
        {
            if (path != Worksheet)
                return;
            var nested = new XElement(S + "extLst");
            part.Add(nested);
            for (var depth = 0; depth < new ExcelWorkbookLimits().MaxXmlDepth; depth++)
            {
                var child = new XElement(S + "ext");
                nested.Add(child);
                nested = child;
            }
        });
        using var source = parent;
        Assert.False(await ExcelCollaborationCheckpoint.CanCheckpointAsync(source, SheetUid, default));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task PreflightPropagatesCancellation(bool cancelBeforeRead)
    {
        var (parent, store, _, _) = await OpenParentAsync();
        using var source = parent;
        using var cancellation = new CancellationTokenSource();
        if (cancelBeforeRead)
            cancellation.Cancel();
        else
            store.Opening = cancellation.Cancel;

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            ExcelCollaborationCheckpoint.CanCheckpointAsync(source, SheetUid, cancellation.Token).AsTask());
        Assert.Equal(cancelBeforeRead, store.Opened.Count == 0);
    }

    [Fact]
    public async Task RejectsTheWholeBatchWhenAnEditHasADifferentSheetUid()
    {
        var (parent, store, _, _) = await OpenParentAsync();
        using var source = parent;
        Assert.Null(await ExcelCollaborationCheckpoint.CreateAsync(source,
            [(SheetUid, new("A1", ExcelCellValue.Number(8))),
             (Guid.Empty, new("A1", ExcelCellValue.Number(9)))], DocumentId, 17, RevisionId, default));
        Assert.Empty(store.Opened);
    }

    private static ValueTask<CompositePackageStream?> CreateAsync(ChunkMapStream source, Guid sheetUid,
        ExcelCellValue? value = null) =>
        ExcelCollaborationCheckpoint.CreateAsync(source, [(sheetUid, new("A1", value ?? ExcelCellValue.Number(7)))],
            DocumentId, 17, RevisionId, default);

    private static XElement AssertPointer(XElement workbook)
    {
        var pointer = Assert.Single(workbook.Elements(Revision + "revisionPtr"));
        Assert.Equal(DocumentId, (string?)pointer.Attribute("documentId"));
        Assert.Equal("17", (string?)pointer.Attribute("revIDLastSave"));
        Assert.Equal(RevisionIdText, (string?)pointer.Attribute(Revision10 + "uidLastSave"));
        Assert.Equal(S + "workbookPr", ((XElement)pointer.PreviousNode!).Name);
        Assert.Equal(S + "bookViews", ((XElement)pointer.NextNode!).Name);
        return pointer;
    }

    private static async Task<(ChunkMapStream Parent, RecordingStore Store, CellBridgeDocumentService Service, byte[] Media)>
        OpenParentAsync(string? worksheetUid = SheetUidText, bool withMedia = false, bool withPointer = false,
            string worksheetTail = "", bool secondSheet = false, Action<string, XElement>? modify = null,
            bool withLargePart = false, IReadOnlyDictionary<string, XElement>? extraParts = null)
    {
        var templateBytes = OfficeDocumentTemplates.CreateExcelWorkbook();
        if (secondSheet)
            templateBytes = ExcelWorkbook.AddSheet(templateBytes, "Sheet2").Package;
        using var template = new ZipArchive(new MemoryStream(templateBytes));
        using var buffer = new MemoryStream();
        var media = withMedia ? new byte[MediaBytes] : [];
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var entry in template.Entries)
            {
                var part = ReadPart(template, entry.FullName);
                if (secondSheet && entry.FullName.StartsWith("xl/worksheets/", StringComparison.Ordinal))
                    part.Add(new XComment(new string(entry.FullName == Worksheet ? 'x' : 'y', 64 * 1024)));
                switch (entry.FullName)
                {
                    case Worksheet:
                        part.SetAttributeValue(Revision + "uid", worksheetUid);
                        part.Element(S + "sheetData")!.Add(new XElement(S + "row", new XAttribute("r", 1),
                            new XElement(S + "c", new XAttribute("r", "A1"), new XElement(S + "v", 7))));
                        if (worksheetTail.Length > 0)
                        {
                            var extension = XElement.Parse(worksheetTail);
                            foreach (var element in extension.DescendantsAndSelf())
                                element.Name = S + element.Name.LocalName;
                            part.Add(extension);
                        }
                        break;
                    case Workbook:
                        part.AddFirst(new XElement(S + "workbookPr"), new XElement(S + "bookViews", new XElement(S + "workbookView")));
                        if (withPointer)
                        {
                            part.SetAttributeValue(XNamespace.Xmlns + "xr6", Revision6.NamespaceName);
                            part.SetAttributeValue(Compatibility + "Ignorable", "xr6");
                            part.Element(S + "workbookPr")!.AddAfterSelf(new XElement(Revision + "revisionPtr",
                                new XAttribute("documentId", "old-document"), new XAttribute("revIDLastSave", 16),
                                new XAttribute(Revision6 + "coauthVersionLast", 45),
                                new XAttribute(Revision6 + "coauthVersionMax", 46),
                                new XAttribute(Revision10 + "uidLastSave", SheetUidText)));
                        }
                        break;
                    case "[Content_Types].xml" when withMedia || withLargePart:
                        part.AddFirst(new XElement(part.Name.Namespace + "Default",
                            new XAttribute("Extension", "bin"), new XAttribute("ContentType", "application/octet-stream")));
                        break;
                }
                modify?.Invoke(entry.FullName, part);
                using var output = zip.CreateEntry(entry.FullName, CompressionLevel.NoCompression).Open();
                part.Save(output, SaveOptions.DisableFormatting);
            }
            if (extraParts is not null)
            {
                foreach (var (name, part) in extraParts)
                {
                    using var output = zip.CreateEntry(name, CompressionLevel.NoCompression).Open();
                    part.Save(output, SaveOptions.DisableFormatting);
                }
            }
            if (withMedia)
            {
                new Random(91).NextBytes(media);
                using var payload = zip.CreateEntry(Media, CompressionLevel.NoCompression).Open();
                payload.Write(media);
            }
            if (withLargePart)
            {
                using var payload = zip.CreateEntry("large.bin", CompressionLevel.Fastest).Open();
                var block = new byte[1024 * 1024];
                for (long bytes = 0; bytes < new ExcelWorkbookLimits().MaxExpandedBytes; bytes += block.Length)
                    payload.Write(block);
            }
        }

        var store = new RecordingStore();
        var limits = withLargePart ? new StorageLimits { MaxDocumentBytes = 256L * 1024 * 1024 } : null;
        var provider = new StorageProvider(new InMemoryDocumentRepository(store, limits), store, limits);
        var service = new CellBridgeDocumentService(provider);
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/source.xlsx", buffer.ToArray(), Owner));
        var parent = Assert.IsType<ChunkMapStream>(await provider.Packages.OpenReadAsync(head.Package));
        Assert.NotNull(parent.ZipIndex);
        store.Opened.Clear();
        return (parent, store, service, media);
    }

    private static XElement ReadPart(ZipArchive zip, string name)
    {
        using var stream = zip.GetEntry(name)!.Open();
        return XElement.Load(stream);
    }

    private static void AddContentType(XElement types, string path)
    {
        var name = Path.GetFileNameWithoutExtension(path);
        types.Add(new XElement(types.Name.Namespace + "Override", new XAttribute("PartName", "/" + path),
            new XAttribute("ContentType", $"application/vnd.openxmlformats-officedocument.spreadsheetml.{name}+xml")));
    }

    private static void AddRelationship(XElement relationships, string path)
    {
        var name = Path.GetFileNameWithoutExtension(path);
        relationships.Add(new XElement(relationships.Name.Namespace + "Relationship", new XAttribute("Id", "rId" + name),
            new XAttribute("Type", $"http://schemas.openxmlformats.org/officeDocument/2006/relationships/{name}"),
            new XAttribute("Target", Path.GetFileName(path))));
    }

    private sealed class RecordingStore : IContentStore
    {
        private readonly InMemoryContentStore _inner = new();
        internal List<ContentHandle> Opened { get; } = [];
        internal int Writes { get; private set; }
        internal Action? Opening { get; set; }
        public bool Durable => _inner.Durable;
        public bool Shared => _inner.Shared;

        public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken ct = default)
        {
            Writes++;
            return _inner.WriteAsync(source, ct);
        }

        public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken ct = default)
        {
            Opened.Add(handle);
            Opening?.Invoke();
            return _inner.OpenReadAsync(handle, ct);
        }
    }
}
