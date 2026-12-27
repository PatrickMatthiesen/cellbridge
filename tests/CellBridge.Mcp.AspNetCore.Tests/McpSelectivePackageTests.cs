using System.Buffers.Binary;
using System.IO.Compression;
using System.IO.Packaging;
using System.Text.Json;
using CellBridge.Storage.Abstractions;
using Xunit.Abstractions;
using static CellBridge.Mcp.AspNetCore.Tests.McpWorkbookTests;

namespace CellBridge.Mcp.AspNetCore.Tests;

public sealed class McpSelectivePackageTests(ITestOutputHelper output)
{
    private const int StorageReadLimit = 256 * 1024;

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

    private sealed class CountingContent(IContentStore inner) : IContentStore
    {
        private long _bytesRead;
        private long _readCount;
        internal long ReadCount => Interlocked.Read(ref _readCount);
        internal long BytesRead => Interlocked.Read(ref _bytesRead);
        public bool Durable => inner.Durable;
        public bool Shared => inner.Shared;

        public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default) =>
            inner.WriteAsync(source, cancellationToken);

        public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default)
        {
            Interlocked.Increment(ref _readCount);
            Interlocked.Add(ref _bytesRead, handle.Length);
            return inner.OpenReadAsync(handle, cancellationToken);
        }
    }
}
