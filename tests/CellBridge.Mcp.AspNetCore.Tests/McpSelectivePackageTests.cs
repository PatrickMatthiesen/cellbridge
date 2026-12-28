using System.Buffers.Binary;
using System.Collections.Immutable;
using System.IO.Compression;
using System.IO.Packaging;
using System.Text.Json;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.Tests;
using Xunit.Abstractions;
using static CellBridge.Mcp.AspNetCore.Tests.McpWorkbookTests;

namespace CellBridge.Mcp.AspNetCore.Tests;

public sealed class McpSelectivePackageTests(ITestOutputHelper output)
{
    private const int StorageReadLimit = 256 * 1024;
    private const int MiB = 1024 * 1024;

    [Theory]
    [InlineData(false, DocumentAccess.None)]
    [InlineData(true, DocumentAccess.None)]
    [InlineData(true, DocumentAccess.Read)]
    public async Task RechecksAccessAfterReadingAColdWorksheet(bool conflict, DocumentAccess remainingAccess)
    {
        CountingContent? content = null;
        await using var host = await McpTestHost.StartAsync(wrapContent: inner => content = new(inner));
        // Distinct blocks prevent content-addressed storage from coalescing
        // the worksheet below the prefetch budget.
        var comment = string.Concat(Enumerable.Range(0, 5).Select(block => new string((char)('a' + block), MiB)));
        var workbook = ReplacePart(OfficeDocumentTemplates.CreateExcelWorkbook(), "xl/worksheets/sheet1.xml",
            $"""
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
              <sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData><!--{comment}-->
            </worksheet>
            """);
        var document = await host.CreateOfficeDocumentAsync(McpTestHost.WorkbookPath, workbook);
        await host.SetPeerAccessAsync(document.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        using var http = host.CreateHttp("peer");
        var mcp = new McpHttpSession(http);
        await mcp.InitializeAsync();
        long beforeOpen = content!.BytesRead;
        var opened = await OpenAsync(mcp, new { resourceId = document.ResourceId });
        Assert.InRange(content.BytesRead - beforeOpen, 1, 3 * MiB);
        var workbookHandle = Handle(opened);
        var read = new { workbookHandle, sheetId = 1, a1Range = "A1" };
        var edit = new
        {
            workbookHandle, sheetId = 1, baseRevision = Revision(opened),
            edits = new[] { new { address = "A1", value = new { type = "number", rawValue = "23" } } },
            expected = new { A1 = new { type = "number", rawValue = "0" } },
        };
        var reads = content.ReadCount;
        content.BeforeRead = async handle =>
        {
            if (handle.Length < MiB) return;
            content.BeforeRead = null;
            await host.SetPeerAccessAsync(document.ResourceId, remainingAccess);
        };
        if (remainingAccess == DocumentAccess.None)
        {
            var error = await ErrorAsync(mcp, conflict ? "set_cells" : "read_range", conflict ? edit : read);
            Assert.Contains("Workbook unavailable.", error);
            await AssertReleasedAsync(host, document.ResourceId);
        }
        else
        {
            var result = await SuccessAsync(mcp, "set_cells", edit);
            AssertWriteStatus(result, "CellConflict");
            Assert.Single(result.GetProperty("conflicts").EnumerateArray());
            Assert.Equal("42", CellValue(await SuccessAsync(mcp, "read_range", read), "A1"));
            Assert.Single((await host.ReadControlAsync(document.ResourceId)).Editors);
        }
        Assert.Null(content.BeforeRead);
        Assert.True(content.ReadCount > reads);
    }

    [Fact]
    public async Task RejectsCombinedPhysicalElementsBeforeReadingPayloads()
    {
        const int packageLimit = 128 * 1024;
        CountingContent? content = null;
        PaddedPackageRepository? repository = null;
        await using var host = await McpTestHost.StartAsync(
            configure: options => options.MaxWorkbookBytes = packageLimit,
            wrapContent: inner => content = new(inner),
            wrapRepository: inner => repository = new(inner, content!));
        var workbook = ReplacePart(OfficeDocumentTemplates.CreateExcelWorkbook(), "xl/worksheets/sheet1.xml",
            $"""
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
              <sheetData/><!--{new string('x', 80 * 1024)}-->
            </worksheet>
            """);
        var document = await host.CreateOfficeDocumentAsync(McpTestHost.WorkbookPath, workbook);
        Assert.InRange(document.Package.Length, 1, packageLimit);
        var selected = await repository!.ReadMapAsync(document.Package);
        var groups = selected.Slices.DistinctBy(slice => slice.ElementHandle.Key).Take(2).ToArray();
        Assert.Equal(2, groups.Length);
        foreach (var group in groups)
            await repository.PadAsync(group, 3 * packageLimit);

        using var http = host.CreateHttp("owner");
        var mcp = new McpHttpSession(http);
        await mcp.InitializeAsync();
        var reads = content!.ReadCount;
        Assert.Contains("Invalid workbook", await ErrorAsync(mcp, "open_workbook", new { resourceId = document.ResourceId }));
        Assert.Equal(reads, content.ReadCount);
        await AssertReleasedAsync(host, document.ResourceId);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task RechecksAccessAfterReadingAColdWordRevision(bool retained)
    {
        CountingContent? content = null;
        PaddedPackageRepository? repository = null;
        await using var host = await McpTestHost.StartAsync(
            wrapContent: inner => content = new(inner),
            wrapRepository: inner => repository = new(inner, content!));
        var document = await host.CreateOfficeDocumentAsync("/shared/cold.docx", WordPackage("First", 80 * 1024));
        var map = await repository!.ReadMapAsync(document.Package);
        var padded = await repository.PadAsync(map.Slices[^1], 5 * MiB);
        await host.SetPeerAccessAsync(document.ResourceId, DocumentAccess.Read);
        using var http = host.CreateHttp("peer");
        var mcp = new McpHttpSession(http);
        await mcp.InitializeAsync();
        const string openTool = "open_word_document";
        object arguments = new { resourceId = document.ResourceId };
        var tool = openTool;
        if (retained)
        {
            var first = await SuccessAsync(mcp, openTool, arguments);
            var documentHandle = first.GetProperty("documentHandle").GetString();
            await AppendWordParagraphAsync(host, repository, document.ResourceId, "Second");
            var second = await SuccessAsync(mcp, "sync_word_document", new { documentHandle });
            tool = "diff_word_document";
            arguments = new { documentHandle, beforeRevision = Revision(first), afterRevision = Revision(second) };
        }

        // The large tail group cannot be prefetched. In the diff case the
        // only selected group matching this handle belongs to the old revision.
        content!.BeforeRead = async handle =>
        {
            if (handle != padded) return;
            content.BeforeRead = null;
            await host.SetPeerAccessAsync(document.ResourceId, DocumentAccess.None);
        };
        Assert.Contains("Word document unavailable.", await ErrorAsync(mcp, tool, arguments));
        Assert.Null(content.BeforeRead);
        await AssertReleasedAsync(host, document.ResourceId);
    }

    [Fact]
    public async Task ChargesOversizedElementCachesAcrossRetainedRevisions()
    {
        CountingContent? content = null;
        PaddedPackageRepository? repository = null;
        await using var host = await McpTestHost.StartAsync(
            configure: options => options.MaxWorkbookBytes = 3 * MiB / 2,
            wrapContent: inner => content = new(inner),
            wrapRepository: inner => repository = new(inner, content!));
        var document = await host.CreateOfficeDocumentAsync("/shared/oversized.docx", WordPackage("First"));
        await PadTailAsync(document.Package);
        using var http = host.CreateHttp("owner");
        var mcp = new McpHttpSession(http);
        await mcp.InitializeAsync();
        long beforeOpen = content!.BytesRead;
        var first = await SuccessAsync(mcp, "open_word_document", new { resourceId = document.ResourceId });
        Assert.InRange(content.BytesRead - beforeOpen, 5 * MiB, 6 * MiB);
        var documentHandle = first.GetProperty("documentHandle").GetString();
        var second = await SaveAndSyncAsync("Second");
        var third = await SaveAndSyncAsync("Third");

        // Three possible 5 MiB cache entries cannot fit the 12 MiB revision allowance.
        Assert.Contains("revision or document item is unavailable", await ErrorAsync(mcp, "diff_word_document",
            new { documentHandle, beforeRevision = Revision(first), afterRevision = Revision(third) }));
        await SuccessAsync(mcp, "diff_word_document",
            new { documentHandle, beforeRevision = Revision(second), afterRevision = Revision(third) });

        async Task PadTailAsync(DocumentPackage package)
        {
            var map = await repository!.ReadMapAsync(package);
            await repository.PadAsync(map.Slices[^1], 5 * MiB);
        }

        async Task<JsonElement> SaveAndSyncAsync(string text)
        {
            await AppendWordParagraphAsync(host, repository!, document.ResourceId, text);
            await PadTailAsync((await host.ReadControlAsync(document.ResourceId)).Head.Package);
            long before = content.BytesRead;
            var synced = await SuccessAsync(mcp, "sync_word_document", new { documentHandle });
            Assert.InRange(content.BytesRead - before, 5 * MiB, 6 * MiB);
            return synced;
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ReplaysAnExcelSheetAdditionWithOnlyTwoRevisionsInBudget(bool syncBetweenAdds)
    {
        CountingContent? content = null;
        PaddedPackageRepository? repository = null;
        await using var host = await McpTestHost.StartAsync(
            configure: options => options.MaxWorkbookBytes = 896 * 1024,
            wrapContent: inner => content = new(inner),
            wrapRepository: inner => repository = new(inner, content!));
        var workbook = ReplacePart(OfficeDocumentTemplates.CreateExcelWorkbook(), "xl/worksheets/sheet1.xml",
            $"""
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
              <sheetData/><!--{new string('x', 80 * 1024)}-->
            </worksheet>
            """);
        var document = await host.CreateOfficeDocumentAsync(McpTestHost.WorkbookPath, workbook);
        var map = await repository!.ReadMapAsync(document.Package);
        var worksheet = Assert.Single(map.Slices, slice => slice.Length >= 80 * 1024);
        // Each revision retains the untouched worksheet group. The 7 MiB allowance fits two copies.
        await repository.PadAsync(worksheet, 3 * MiB);

        using var http = host.CreateHttp("owner");
        var mcp = new McpHttpSession(http);
        await mcp.InitializeAsync();
        var workbookHandle = Handle(await OpenAsync(mcp, new { resourceId = document.ResourceId }));
        var first = await SuccessAsync(mcp, "add_sheet",
            new { workbookHandle, sheetName = "Second", operationId = "second" });
        AssertWriteStatus(first, "Success");
        var firstHead = (await host.ReadControlAsync(document.ResourceId)).Head.Package;

        if (syncBetweenAdds)
        {
            var synced = await SuccessAsync(mcp, "sync_workbook", new { workbookHandle });
            Assert.Equal(Revision(first), Revision(synced));
        }

        var arguments = new { workbookHandle, sheetName = "Third", operationId = "third" };
        var response = await mcp.CallAsync("add_sheet", arguments);
        var secondHead = (await host.ReadControlAsync(document.ResourceId)).Head.Package;
        Assert.Equal(firstHead.RevisionNumber + 1, secondHead.RevisionNumber);
        Assert.False(response.TryGetProperty("isError", out var isError) && isError.GetBoolean(), response.ToString());
        var second = response.GetProperty("structuredContent");
        AssertWriteStatus(second, "Success");
        Assert.True(JsonElement.DeepEquals(second, await SuccessAsync(mcp, "add_sheet", arguments)));
        Assert.Equal(secondHead, (await host.ReadControlAsync(document.ResourceId)).Head.Package);

        var listed = await SuccessAsync(mcp, "list_sheets", new { workbookHandle });
        Assert.Equal(Revision(second), Revision(listed));
        Assert.Equal(new[] { "Sheet1", "Second", "Third" },
            listed.GetProperty("sheets").EnumerateArray().Select(sheet => sheet.GetProperty("name").GetString()));
    }

    [Fact]
    public async Task DropsTheIncomingCacheWhenExcelCannotRetainAllProtectedRevisions()
    {
        CountingContent? content = null;
        PaddedPackageRepository? repository = null;
        await using var host = await McpTestHost.StartAsync(
            configure: options => options.MaxWorkbookBytes = 896 * 1024,
            wrapContent: inner => content = new(inner),
            wrapRepository: inner => repository = new(inner, content!));
        var document = await host.CreateWorkbookAsync();
        await PadTailAsync(document.Package);
        await host.SetPeerAccessAsync(document.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        using var http = host.CreateHttp("peer");
        var mcp = new McpHttpSession(http);
        await mcp.InitializeAsync();
        var workbookHandle = Handle(await OpenAsync(mcp, new { resourceId = document.ResourceId }));
        await AddSheetAsync("Second");
        // A typed read updates the current document without advancing the legacy sync baseline.
        AssertWriteStatus(await SuccessAsync(mcp, "execute_excel_command",
            new { workbookHandle, command = new { operation = "listSheets" } }), "success");
        var second = await SuccessAsync(mcp, "list_sheets", new { workbookHandle });
        await AddSheetAsync("Third");

        // The 7 MiB revision allowance cannot retain the three 3 MiB caches
        // for the original sync baseline, merge base and just-selected head.
        var before = content!.BytesRead;
        Assert.Contains("Invalid workbook", await ErrorAsync(mcp, "set_cells",
            SetNumberArguments(workbookHandle, 1, "A1", "42", Revision(second))));
        Assert.InRange(content.BytesRead - before, 3 * MiB, 4 * MiB);

        before = content.BytesRead;
        var current = await SuccessAsync(mcp, "list_sheets", new { workbookHandle });
        Assert.Equal(3, current.GetProperty("sheets").GetArrayLength());
        Assert.InRange(content.BytesRead - before, 3 * MiB, 4 * MiB);

        async Task PadTailAsync(DocumentPackage package)
        {
            var map = await repository!.ReadMapAsync(package);
            await repository.PadAsync(map.Slices[^1], 3 * MiB);
        }

        async Task AddSheetAsync(string name)
        {
            await UseCoauthorAsync(host, repository!, async writer =>
            {
                var workbookHandle = Handle(await OpenAsync(writer, new { resourceId = document.ResourceId }));
                AssertWriteStatus(await SuccessAsync(writer, "add_sheet",
                    new { workbookHandle, sheetName = name, operationId = name }), "Success");
                await SuccessAsync(writer, "close_workbook", new { workbookHandle });
            });
            await PadTailAsync((await host.ReadControlAsync(document.ResourceId)).Head.Package);
        }
    }

    [Theory]
    [InlineData("xlsx", "xl/worksheets/sheet1.xml", "xl/media/test.bmp", "open_workbook", "workbookHandle", "sync_workbook")]
    [InlineData("docx", "word/document.xml", "word/media/test.bmp", "open_word_document", "documentHandle", "sync_word_document")]
    [InlineData("pptx", "ppt/slides/slide1.xml", "ppt/media/test.bmp", "open_presentation", "presentationHandle", "sync_presentation")]
    public async Task HandlesKeepLargeUntouchedMediaCold(string format, string sourcePart, string imagePart,
        string openTool, string handleProperty, string syncTool)
    {
        var image = CreateBitmap();
        byte[] template = format switch
        {
            "xlsx" => OfficeDocumentTemplates.CreateExcelWorkbook(),
            "docx" => McpOfficeTests.WordReviewPackage(),
            _ => McpOfficeTests.PresentationPackage(),
        };
        CountingContent? content = null;
        await using var host = await McpTestHost.StartAsync(wrapContent: inner => content = new(inner));
        var path = "/shared/media." + format;
        var document = await host.CreateOfficeDocumentAsync(path, AddImagePart(template, sourcePart, imagePart, image));
        Assert.True(document.Package.Length > image.LongLength);
        Assert.NotNull(document.Package.ZipIndexSha256);

        using var http = host.CreateHttp("owner");
        var editor = new McpHttpSession(http);
        var observer = new McpHttpSession(http);
        await editor.InitializeAsync();
        await observer.InitializeAsync();
        long initialReads = content!.ReadCount;
        var opened = await Call(editor, openTool, new { resourceId = document.ResourceId });
        var observed = await Call(observer, openTool, new { resourceId = document.ResourceId });
        var handle = opened.GetProperty(handleProperty).GetString()!;
        var observerHandle = observed.GetProperty(handleProperty).GetString()!;
        var baseRevision = Revision(opened);

        if (format == "xlsx")
        {
            const string tool = "execute_excel_command";
            var listed = await Call(editor, tool, new { workbookHandle = handle, command = new { operation = "listSheets" } });
            AssertWriteStatus(listed, "success");
            var sheetId = Assert.Single(listed.GetProperty("sheets").EnumerateArray()).GetProperty("sheetId").GetUInt32();
            var changed = await Call(editor, "set_cells", new
            {
                workbookHandle = handle, sheetId, baseRevision,
                edits = new[] { new { address = "A1", value = new { type = "number", rawValue = "23" } } },
            });
            AssertWriteStatus(changed, "Success");
            var read = await Call(editor, tool, new
            {
                workbookHandle = handle, command = new { operation = "readRange", sheetId, range = "A1" },
            });
            Assert.Equal("23", CellValue(read, "A1"));
            var written = await Call(editor, tool, new
            {
                workbookHandle = handle, operationId = "typed-cell",
                command = new
                {
                    operation = "setCells", version = Version(read),
                    sheets = new[] { new { sheetId, edits = new[] { new { address = "A1", value = new { type = "number", rawValue = "42" } } } } },
                },
            });
            AssertWriteStatus(written, "success");
            var synced = await Call(observer, syncTool, new { workbookHandle = observerHandle });
            Assert.NotEqual(Revision(observed), Revision(synced));
            Assert.Equal("42", CellValue(await Call(observer, "read_range", new
            {
                workbookHandle = observerHandle, sheetId, a1Range = "A1",
            }), "A1"));
        }
        else if (format == "docx")
        {
            var changes = await Call(editor, "list_word_revisions", new { documentHandle = handle });
            var insertion = changes.GetProperty("revisions").EnumerateArray()
                .Single(item => item.GetProperty("kind").GetString() == "insert");
            var reviewed = await Call(editor, "accept_word_revision", new
            {
                documentHandle = handle, baseRevision, operationId = "review",
                source = insertion.GetProperty("source").GetInt32(), id = insertion.GetProperty("id").GetString(),
            });
            AssertWriteStatus(reviewed, "Success");
            var written = await Call(editor, "append_word_paragraph", new
            {
                documentHandle = handle, baseRevision = Revision(reviewed), operationId = "append", text = "Final",
            });
            AssertWriteStatus(written, "Success");
            var synced = await Call(observer, syncTool, new { documentHandle = observerHandle });
            Assert.NotEqual(Revision(observed), Revision(synced));
            var paragraphs = await Call(observer, "read_word_paragraphs", new { documentHandle = observerHandle });
            Assert.Equal("Final", paragraphs.GetProperty("paragraphs").EnumerateArray().Last().GetProperty("text").GetString());
        }
        else
        {
            const string tool = "execute_powerpoint_command";
            var listed = await Call(editor, tool, new { presentationHandle = handle, command = new { operation = "listSlides" } });
            AssertWriteStatus(listed, "success");
            var slideId = Assert.Single(listed.GetProperty("slides").EnumerateArray()).GetProperty("id").GetUInt32();
            var notes = await Call(editor, "set_slide_notes", new
            {
                presentationHandle = handle, slideId, text = "Notes", baseRevision,
            });
            AssertWriteStatus(notes, "Success");
            var read = await Call(editor, tool, new { presentationHandle = handle, command = new { operation = "readSlide", slideId } });
            var shapeId = Assert.Single(read.GetProperty("slide").GetProperty("shapes").EnumerateArray()).GetProperty("id").GetUInt32();
            var written = await Call(editor, tool, new
            {
                presentationHandle = handle, operationId = "typed-shape",
                command = new { operation = "setShapeText", slideId, shapeId, text = "Final", version = Version(read) },
            });
            AssertWriteStatus(written, "success");
            var synced = await Call(observer, syncTool, new { presentationHandle = observerHandle });
            Assert.NotEqual(Revision(observed), Revision(synced));
            var staleDelete = await Call(observer, "delete_slide", new
            {
                presentationHandle = observerHandle, slideId, baseRevision = Revision(observed),
            });
            AssertWriteStatus(staleDelete, "Conflict");
            var slide = (await Call(observer, "read_slide", new { presentationHandle = observerHandle, slideId })).GetProperty("slide");
            Assert.Equal("Final", Assert.Single(slide.GetProperty("shapes").EnumerateArray()).GetProperty("text").GetString());
            Assert.Equal("Notes", slide.GetProperty("notes").GetString());
        }

        // Keep small XML edits from turning every ZIP record into a separate
        // physical read on commit and sync. The final download reads all media.
        Assert.InRange(content.ReadCount - initialReads, 1, 44);
        using var download = new MemoryStream(await http.GetByteArrayAsync(path));
        using var zip = new ZipArchive(download);
        using var saved = zip.GetEntry(imagePart)!.Open();
        var savedImage = new byte[image.Length];
        saved.ReadExactly(savedImage);
        Assert.True(image.AsSpan().SequenceEqual(savedImage));
        Assert.Equal(-1, saved.ReadByte());

        async Task<JsonElement> Call(McpHttpSession session, string tool, object arguments)
        {
            long before = content!.BytesRead;
            var result = await SuccessAsync(session, tool, arguments);
            long read = content.BytesRead - before;
            output.WriteLine("{0} {1} read {2:N0} storage bytes", format, tool, read);
            Assert.InRange(read, 0, StorageReadLimit);
            return result;
        }
    }

    private static byte[] AddImagePart(byte[] template, string sourcePart, string imagePart, byte[] image)
    {
        using var stream = new MemoryStream();
        stream.Write(template);
        stream.Position = 0;
        using (var package = Package.Open(stream, FileMode.Open, FileAccess.ReadWrite))
        {
            var source = package.GetPart(new Uri("/" + sourcePart, UriKind.Relative));
            var imageUri = new Uri("/" + imagePart, UriKind.Relative);
            var part = package.CreatePart(imageUri, "image/bmp", CompressionOption.NotCompressed);
            source.CreateRelationship(PackUriHelper.GetRelativeUri(source.Uri, imageUri), TargetMode.Internal,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image");
            using var destination = part.GetStream();
            destination.Write(image);
        }
        return stream.ToArray();
    }

    private static byte[] CreateBitmap()
    {
        const int width = 2048, height = 1024, header = 54;
        var bytes = new byte[header + width * height * 3];
        "BM"u8.CopyTo(bytes);
        BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(2), bytes.Length);
        BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(10), header);
        BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(14), 40);
        BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(18), width);
        BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(22), height);
        BinaryPrimitives.WriteInt16LittleEndian(bytes.AsSpan(26), 1);
        BinaryPrimitives.WriteInt16LittleEndian(bytes.AsSpan(28), 24);
        new Random(2).NextBytes(bytes.AsSpan(header));
        return bytes;
    }

    private static byte[] WordPackage(string text, int commentLength = 0) => ReplacePart(OfficeDocumentTemplates.CreateWordDocument(),
        "word/document.xml", $"""
        <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:body><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:body><!--{new string('x', commentLength)}-->
        </w:document>
        """);

    private static Task AppendWordParagraphAsync(McpTestHost host, PaddedPackageRepository repository, Guid id, string text) =>
        UseCoauthorAsync(host, repository, async mcp =>
        {
            var opened = await SuccessAsync(mcp, "open_word_document", new { resourceId = id });
            var documentHandle = opened.GetProperty("documentHandle").GetString();
            AssertWriteStatus(await SuccessAsync(mcp, "append_word_paragraph",
                new { documentHandle, text, baseRevision = Revision(opened), operationId = text }), "Success");
            await SuccessAsync(mcp, "close_word_document", new { documentHandle });
        });

    private static async Task UseCoauthorAsync(McpTestHost host, PaddedPackageRepository repository,
        Func<McpHttpSession, Task> edit)
    {
        repository.SubstituteHandles = false;
        try
        {
            using var http = host.CreateHttp("owner");
            var mcp = new McpHttpSession(http);
            await mcp.InitializeAsync();
            await edit(mcp);
        }
        finally
        {
            repository.SubstituteHandles = true;
        }
    }

    private static byte[] ReplacePart(byte[] template, string path, string xml)
    {
        using var source = new ZipArchive(new MemoryStream(template));
        using var result = new MemoryStream();
        using (var zip = new ZipArchive(result, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var part in source.Entries)
            {
                var match = part.FullName == path;
                var entry = zip.CreateEntry(part.FullName, match ? CompressionLevel.NoCompression : CompressionLevel.Fastest);
                using var output = entry.Open();
                if (match)
                {
                    using var writer = new StreamWriter(output);
                    writer.Write(xml);
                }
                else
                {
                    using var input = part.Open();
                    input.CopyTo(output);
                }
            }
        }
        return result.ToArray();
    }

    // Keep the ZIP ranges and their digests intact, while modeling a graph
    // where the selected leaf is only a small range of a physical group.
    private sealed class PaddedPackageRepository(IDocumentRepository inner, IContentStore content) : RepositoryTestProxy(inner)
    {
        private readonly Dictionary<ContentHandle, ContentHandle> _padded = [];
        internal bool SubstituteHandles { get; set; } = true;

        internal async Task<FileChunkMap> ReadMapAsync(DocumentPackage package)
        {
            await using var stream = (ChunkMapStream)await new StorageProvider(Inner, content).Packages.OpenReadAsync(package);
            return stream.ChunkMap;
        }

        internal async Task<ContentHandle> PadAsync(FileChunkSlice slice, int bytes)
        {
            var original = slice.ElementHandle;
            Assert.InRange(original.Length, 1, bytes - 1L);
            var padded = new byte[bytes];
            await using (var source = await content.OpenReadAsync(original))
                await source.ReadExactlyAsync(padded.AsMemory(0, checked((int)original.Length)));
            using var payload = new MemoryStream(padded);
            return _padded[original] = await content.WriteAsync(payload);
        }

        public override async ValueTask<ImmutableArray<GraphElementState>> ReadElementsAsync(IndexedGraphScope scope,
            IReadOnlyCollection<ExtendedId> ids, CancellationToken ct = default)
        {
            var elements = await base.ReadElementsAsync(scope, ids, ct);
            if (!SubstituteHandles) return elements;
            return elements.Select(element => _padded.TryGetValue(element.Payload, out var padded)
                ? element with { Payload = padded } : element).ToImmutableArray();
        }
    }

    private sealed class CountingContent(IContentStore inner) : IContentStore
    {
        private long _bytesRead;
        private long _readCount;
        internal long ReadCount => Interlocked.Read(ref _readCount);
        internal long BytesRead => Interlocked.Read(ref _bytesRead);
        internal Func<ContentHandle, Task>? BeforeRead { get; set; }
        public bool Durable => inner.Durable;
        public bool Shared => inner.Shared;

        public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default) =>
            inner.WriteAsync(source, cancellationToken);

        public async ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default)
        {
            Interlocked.Increment(ref _readCount);
            Interlocked.Add(ref _bytesRead, handle.Length);
            if (BeforeRead is { } beforeRead)
                await beforeRead(handle);
            return await inner.OpenReadAsync(handle, cancellationToken);
        }
    }
}
