using System.Buffers.Binary;
using System.Collections.Concurrent;
using System.IO.Compression;
using System.Net;
using System.Net.Http.Json;
using System.Security.Claims;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Client;
using CellBridge.Mcp.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.Storage.Tests;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Microsoft.AspNetCore.Authentication.JwtBearer;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.TestHost;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using ModelContextProtocol.Client;
using Xunit.Abstractions;
using SheetXml = DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserImageResponseTests(ITestOutputHelper output)
{
    private const string DigestHeader = "X-CellBridge-Image-Digest";

    [Theory]
    [InlineData("word", "docx", false)]
    [InlineData("slides", "pptx", false)]
    [InlineData("workbooks", "xlsx", false)]
    [InlineData("slides", "pptx", true)]
    [InlineData("workbooks", "xlsx", true)]
    public async Task BrowserProjectionAndDeltaSaveLeaveMediaInStorage(string editor, string extension, bool operations)
    {
        var store = new RecordingStore();
        var service = new CellBridgeDocumentService(new(new InMemoryDocumentRepository(store), store));
        await using var fixture = await BrowserEditorFixture.StartAsync(services => services.AddSingleton(service));
        using var owner = await fixture.SignInAsync("owner");
        var actor = new CellBridgeActor(new("owner", "owner", "owner"), CanCreate: true);
        var source = editor switch
        {
            "word" => WordPackage(false),
            "slides" => SlidesPackage(plainText: operations),
            _ => OfficeDocumentTemplates.CreateExcelWorkbook(),
        };
        var bytes = StoreMediaLast(source, editor == "workbooks");
        var original = Assert.IsType<DocumentHead>(await service.CreateAsync($"/shared/Lazy.{extension}", bytes, actor));
        var path = $"/api/{editor}/{original.ResourceId:D}";
        if (operations) path += "/operations";
        await using var before = Assert.IsType<ChunkMapStream>(await service.Provider.Packages.OpenReadAsync(original.Package));
        var images = before.ZipIndex!.Entries.Where(e => e.FullName.EndsWith(".png", StringComparison.OrdinalIgnoreCase)).ToArray();
        Assert.NotEmpty(images);
        var media = images.SelectMany(e => CoveringHandles(before, e)).ToHashSet();
        Assert.True(media.Count >= 2);
        store.BeforeRead = async ct =>
        {
            await Task.Yield();
            ct.ThrowIfCancellationRequested();
        };
        store.Opened.Clear();
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.DoesNotContain(store.Opened, media.Contains);

        if (!operations && editor != "workbooks")
        {
            var url = ImageUrls(initial, editor == "word", false)[0]!;
            var expected = LargePng((byte)'a');
            var sha256 = Convert.ToHexStringLower(System.Security.Cryptography.SHA256.HashData(expected));
            var image = Assert.Single(images, e => e.UncompressedSha256 == sha256);
            store.Opened.Clear();
            using var conditional = new HttpRequestMessage(HttpMethod.Get, url);
            conditional.Headers.IfNoneMatch.Add(new($"\"{ImageDigest(expected)}\"", isWeak: true));
            using var unchanged = await owner.SendAsync(conditional);
            Assert.Equal(HttpStatusCode.NotModified, unchanged.StatusCode);
            Assert.Equal($"\"{ImageDigest(expected)}\"", unchanged.Headers.ETag!.Tag);
            Assert.Empty(store.Opened);
            Assert.Equal(expected, await owner.GetByteArrayAsync(url));
            Assert.Equal(CoveringHandles(before, image), store.Opened);
        }

        store.Opened.Clear();
        var change = new string(new Random(5).GetItems("abcde0123456789".ToCharArray(), 10240));
        using var response = await SaveAsync();
        var (saved, _) = await ReadAsync(response);
        if (operations) Assert.Equal("success", saved.GetProperty("status").GetString());
        Assert.NotEqual(Version(initial), Version(saved));
        Assert.DoesNotContain(store.Opened, media.Contains);
        var current = await service.GetDocumentMetadataAsync(original.ResourceId, actor);
        Assert.Null(current.Package.ContentSha256);
        await using var after = Assert.IsType<ChunkMapStream>(await service.Provider.Packages.OpenReadAsync(current.Package));
        foreach (var image in images)
        {
            var retained = Assert.Single(after.ZipIndex!.Entries, e => e.FullName == image.FullName);
            Assert.NotEqual(image.LocalHeaderOffset, retained.LocalHeaderOffset);
            Assert.Equal(image.LocalRecordSlices.AsEnumerable(), retained.LocalRecordSlices);
            Assert.Equal(CoveringHandles(before, image), CoveringHandles(after, retained));
        }
        Assert.DoesNotContain(store.Opened, media.Contains);

        async Task<HttpResponseMessage> SaveAsync()
        {
            var version = Version(initial);
            if (!operations)
            {
                if (editor != "workbooks") return await PostAsync(owner, path, initial, editor == "word", change);
                return await SendAsync(new { version,
                    changes = new[] { new { sheet = "Sheet1", address = "A1", value = change, formula = false },
                        new { sheet = "Sheet1", address = "B1", value = "=1+1", formula = true } } });
            }

            using var listing = await SendAsync(new { operation = editor == "slides" ? "listSlides" : "listSheets" });
            var (items, _) = await ReadAsync(listing);
            Assert.Equal("success", items.GetProperty("status").GetString());
            Assert.DoesNotContain(store.Opened, media.Contains);
            if (editor == "slides")
            {
                var slideId = items.GetProperty("slides")[0].GetProperty("id").GetUInt32();
                return await SendAsync(new { operation = "setShapeText", version, slideId,
                    shapeId = SlidesTestDeck.TextShapeId, text = change });
            }
            var sheetId = items.GetProperty("sheets")[0].GetProperty("sheetId").GetUInt32();
            var edits = new[] { new { address = "A1", value = new { type = "string", rawValue = change } } };
            return await SendAsync(new { operation = "setCells", version, sheets = new[] { new { sheetId, edits } } });
        }

        async Task<HttpResponseMessage> SendAsync(object body)
        {
            using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(body) };
            request.Headers.Add(AuthenticationServices.AntiforgeryHeader, initial.GetProperty("csrfToken").GetString());
            return await owner.SendAsync(request);
        }

        static IEnumerable<ContentHandle> CoveringHandles(ChunkMapStream package, ValidatedZipEntry entry) =>
            package.ChunkMap.Slices.Where(s => s.StartOffset < entry.LocalHeaderOffset + entry.LocalRecordLength &&
                s.StartOffset + s.Length > entry.LocalHeaderOffset).Select(s => s.ElementHandle).Distinct();
    }

    [Fact]
    public async Task McpWorkbookOpenAndEditKeepLargeMediaCold()
    {
        const string origin = "https://localhost";
        const int imageBytes = 6 * 1024 * 1024;
        var store = new BatchRecordingStore();
        var actor = new CellBridgeActor(new("owner", "owner", "owner"), CanCreate: true);
        var builder = WebApplication.CreateSlimBuilder();
        builder.WebHost.UseTestServer();
        builder.Logging.ClearProviders();
        builder.Services.AddAuthentication().AddJwtBearer(options =>
            options.Events.OnMessageReceived = context =>
            {
                if (context.Request.Headers.Authorization == "Bearer workbook-test")
                {
                    context.Principal = new ClaimsPrincipal(new ClaimsIdentity(
                        [new Claim(CellBridgeActor.SubjectClaim, actor.Identity.Subject)], "WorkbookTest"));
                    context.Success();
                }
                return Task.CompletedTask;
            });
        builder.Services.AddCellBridge(new(new InMemoryDocumentRepository(store), store), requireDurability: false,
            configure: options =>
            {
                options.PublicOrigin = origin;
                options.EnableOfficeRealTime = false;
            });
        builder.Services.AddCellBridgeMcp();
        await using var app = builder.Build();
        app.UseAuthentication();
        app.UseAuthorization();
        app.MapCellBridge();
        app.MapCellBridgeMcp();
        await app.StartAsync();

        var documents = app.Services.GetRequiredService<CellBridgeDocumentService>();
        var document = Assert.IsType<DocumentHead>(await documents.CreateAsync("/shared/LargeImage.xlsx",
            StoreMediaLast(OfficeDocumentTemplates.CreateExcelWorkbook(), addImage: true, imageSize: imageBytes), actor));
        await using var package = Assert.IsType<ChunkMapStream>(await documents.Provider.Packages.OpenReadAsync(document.Package));
        var media = Assert.Single(package.ZipIndex!.Entries, entry => entry.FullName == "xl/media/image1.png");
        Assert.Equal(imageBytes, media.UncompressedBytes);
        var mediaHandles = package.ChunkMap.Slices.Where(slice => slice.StartOffset >= media.LocalHeaderOffset &&
            slice.StartOffset + slice.Length <= media.LocalHeaderOffset + media.LocalRecordLength)
            .Select(slice => slice.ElementHandle).ToHashSet();
        Assert.NotEmpty(mediaHandles);
        using var http = app.GetTestClient();
        http.DefaultRequestHeaders.Authorization = new("Bearer", "workbook-test");
        var transport = new HttpClientTransport(new()
        {
            Endpoint = new Uri(origin + "/mcp"),
            TransportMode = HttpTransportMode.StreamableHttp,
        }, http, ownsHttpClient: false);
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        await using var client = await McpClient.CreateAsync(transport, cancellationToken: timeout.Token);

        var opened = await Measure("open_workbook", maxBatches: 1, maxSingles: 0, new() { ["resourceId"] = document.ResourceId });
        string handle = opened.GetProperty("workbookHandle").GetString()!;
        var listed = await Measure("list_sheets", maxBatches: 0, maxSingles: 0, new() { ["workbookHandle"] = handle });
        uint sheetId = Assert.Single(listed.GetProperty("sheets").EnumerateArray()).GetProperty("sheetId").GetUInt32();
        var written = await Measure("set_cells", maxBatches: 2, maxSingles: 3, new()
        {
            ["workbookHandle"] = handle,
            ["sheetId"] = sheetId,
            ["baseRevision"] = opened.GetProperty("revision").GetString(),
            ["edits"] = new[] { new { address = "A1", value = new { type = "number", rawValue = "23" } } },
        });
        Assert.Equal("Success", written.GetProperty("status").GetString());
        var read = await Measure("read_range", maxBatches: 0, maxSingles: 0,
            new() { ["workbookHandle"] = handle, ["sheetId"] = sheetId, ["a1Range"] = "A1" });
        Assert.Equal("23", Assert.Single(read.GetProperty("cells").EnumerateArray())
            .GetProperty("value").GetProperty("rawValue").GetString());

        async Task<JsonElement> Measure(string tool, int maxBatches, int maxSingles, Dictionary<string, object?> arguments)
        {
            store.Opened.Clear();
            int beforeBatches = store.BatchReads, beforeSingles = store.SingleReads;
            var result = await client.CallToolAsync(tool, arguments, cancellationToken: timeout.Token);
            Assert.False(result.IsError ?? false, JsonSerializer.Serialize(result.Content));
            long bytes = store.Opened.Sum(handle => handle.Length);
            output.WriteLine("{0} read {1:N0} storage bytes in {2} batches and {3} single reads",
                tool, bytes, store.BatchReads - beforeBatches, store.SingleReads - beforeSingles);
            Assert.InRange(store.BatchReads - beforeBatches, 0, maxBatches);
            Assert.InRange(store.SingleReads - beforeSingles, 0, maxSingles);
            Assert.DoesNotContain(store.Opened, mediaHandles.Contains);
            Assert.InRange(bytes, 0, 256 * 1024);
            return Assert.IsType<JsonElement>(result.StructuredContent);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task WorkbookOperationPrefetchOnlyReadsTheRequestedWorksheet(bool relocated)
    {
        var store = new BatchRecordingStore();
        var service = new CellBridgeDocumentService(new(new InMemoryDocumentRepository(store), store));
        await using var fixture = await BrowserEditorFixture.StartAsync(services => services.AddSingleton(service));
        using var owner = await fixture.SignInAsync("owner");
        var actor = new CellBridgeActor(new("owner", "owner", "owner"), CanCreate: true);
        using var buffer = new MemoryStream();
        string[] paths = new string[2];
        using (var document = SpreadsheetDocument.Create(buffer, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            var sheets = new SheetXml.Sheets();
            book.Workbook = new SheetXml.Workbook(sheets);
            for (int i = 0; i < paths.Length; i++)
            {
                var part = book.AddNewPart<WorksheetPart>();
                paths[i] = part.Uri.OriginalString.TrimStart('/');
                var cell = new SheetXml.Cell(new SheetXml.CellValue(i == 0 ? "17" : "29")) { CellReference = "A1" };
                var padding = new SheetXml.Row { RowIndex = 2U };
                foreach (char column in "ABC")
                    padding.Append(new SheetXml.Cell(new SheetXml.InlineString(new SheetXml.Text(new string((char)('a' + i), 25_000))))
                    {
                        CellReference = $"{column}2",
                        DataType = SheetXml.CellValues.InlineString,
                    });
                part.Worksheet = new SheetXml.Worksheet(new SheetXml.SheetData(new SheetXml.Row(cell) { RowIndex = 1U }, padding));
                sheets.Append(new SheetXml.Sheet { Name = $"Sheet{i + 1}", SheetId = (uint)i + 1, Id = book.GetIdOfPart(part) });
            }
        }
        const string relocatedDirectory = "custom/workbook/";
        var original = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/Selective.xlsx",
            StoreMediaLast(buffer.ToArray(), addImage: true, workbookDirectory: relocated ? relocatedDirectory : null), actor));
        await using var package = Assert.IsType<ChunkMapStream>(await service.Provider.Packages.OpenReadAsync(original.Package));
        var requested = Handles(paths[0]);
        var unrelated = Handles(paths[1]);
        Assert.NotEmpty(requested);
        Assert.NotEmpty(unrelated);
        Assert.Empty(requested.Intersect(unrelated));

        var url = $"/api/workbooks/{original.ResourceId:D}/operations";
        var access = await owner.GetFromJsonAsync<JsonElement>(url);
        store.BeforeRead = async ct =>
        {
            await Task.Yield();
            ct.ThrowIfCancellationRequested();
        };
        store.Opened.Clear();
        int before = store.BatchReads;
        using (var list = await SendAsync(new { operation = "listSheets" }))
        {
            var (items, _) = await ReadAsync(list);
            Assert.Equal(2, items.GetProperty("sheets").GetArrayLength());
            Assert.DoesNotContain(store.Opened, requested.Contains);
            Assert.DoesNotContain(store.Opened, unrelated.Contains);
            Assert.Equal(2, store.BatchReads - before);
            output.WriteLine("listSheets read {0:N0} storage bytes in {1} batches",
                store.Opened.Sum(handle => handle.Length), store.BatchReads - before);
        }
        store.Opened.Clear();
        before = store.BatchReads;
        using (var result = await SendAsync(new { operation = "readRange", sheetId = 1, range = "A1" }))
        {
            var (content, _) = await ReadAsync(result);
            Assert.Equal("success", content.GetProperty("status").GetString());
            Assert.Equal("17", content.GetProperty("cells")[0].GetProperty("value").GetProperty("rawValue").GetString());
            Assert.All(requested, handle => Assert.Equal(1, store.Opened.Count(read => read == handle)));
            Assert.DoesNotContain(store.Opened, unrelated.Contains);
            Assert.Equal(3, store.BatchReads - before);
            output.WriteLine("readRange read {0:N0} storage bytes in {1} batches",
                store.Opened.Sum(handle => handle.Length), store.BatchReads - before);
        }

        HashSet<ContentHandle> Handles(string path)
        {
            if (relocated) path = path.Replace("xl/", relocatedDirectory, StringComparison.Ordinal);
            var entry = Assert.Single(package.ZipIndex!.Entries, entry => entry.FullName == path);
            return package.ChunkMap.Slices.Where(slice => slice.StartOffset < entry.LocalHeaderOffset + entry.LocalRecordLength &&
                    slice.StartOffset + slice.Length > entry.LocalHeaderOffset)
                .Select(slice => slice.ElementHandle).ToHashSet();
        }

        async Task<HttpResponseMessage> SendAsync(object body)
        {
            using var request = new HttpRequestMessage(HttpMethod.Post, url) { Content = JsonContent.Create(body) };
            request.Headers.Add(AuthenticationServices.AntiforgeryHeader, access.GetProperty("csrfToken").GetString());
            return await owner.SendAsync(request);
        }
    }

    [Fact]
    public async Task WorkbookSdkEditsKeepUnopenedThumbnailHandlesAcrossPartCreationAndDeletion()
    {
        var store = new RecordingStore();
        var service = new CellBridgeDocumentService(new(new InMemoryDocumentRepository(store), store));
        await using var fixture = await BrowserEditorFixture.StartAsync(services => services.AddSingleton(service));
        using var owner = await fixture.SignInAsync("owner");
        var actor = new CellBridgeActor(new("owner", "owner", "owner"), CanCreate: true);
        using var template = new MemoryStream(OfficeDocumentTemplates.CreateExcelWorkbook());
        using var cells = BrowserWorkbook.Apply(template, [
            new("Sheet1", "A1", "Category"), new("Sheet1", "B1", "Total"),
            new("Sheet1", "A2", "Jan"), new("Sheet1", "B2", "=1+2", Formula: true),
            new("Sheet1", "A3", "Feb"), new("Sheet1", "B3", "5"),
        ]);
        using var source = new MemoryStream();
        cells.CopyTo(source);
        source.Position = 0;
        var image = LargePng((byte)'c');
        using (var sdk = System.IO.Packaging.Package.Open(source, FileMode.Open, FileAccess.ReadWrite))
        {
            var part = sdk.CreatePart(new Uri("/docProps/thumbnail.png", UriKind.Relative), "image/png");
            sdk.CreateRelationship(part.Uri, System.IO.Packaging.TargetMode.Internal,
                "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail");
            using var target = part.GetStream();
            target.Write(image);
        }
        var original = (await service.CreateAsync("/shared/Thumbnail.xlsx", StoreMediaLast(source.ToArray(), false), actor))!;
        var path = $"/api/workbooks/{original.ResourceId:D}";
        await using var before = Assert.IsType<ChunkMapStream>(await service.Provider.Packages.OpenReadAsync(original.Package));
        var entry = Assert.Single(before.ZipIndex!.Entries, e => e.FullName == "docProps/thumbnail.png");
        var media = before.ChunkMap.Slices.Where(s => s.StartOffset >= entry.LocalHeaderOffset &&
            s.StartOffset < entry.LocalHeaderOffset + entry.LocalRecordLength).Select(s => s.ElementHandle).ToArray();
        Assert.True(media.Length > 1);
        store.Opened.Clear();
        var view = await owner.GetFromJsonAsync<JsonElement>(path);
        BrowserWorkbookEdit[] edits = [
            new("freezePanes", "Sheet1", "B2"),
            new("createTable", "Sheet1", "A1:B3", Name: "Sales"),
            new("deleteTable", "Sheet1", "A2"),
            new("addChart", "Sheet1", "A1:B3", Name: "Totals", Type: "column"),
            new("insertRow", "Sheet1", "A1"),
        ];
        foreach (var edit in edits)
        {
            using var request = new HttpRequestMessage(HttpMethod.Post, path)
            {
                Content = JsonContent.Create(new { version = Version(view), edit })
            };
            request.Headers.Add(AuthenticationServices.AntiforgeryHeader, view.GetProperty("csrfToken").GetString());
            using var response = await owner.SendAsync(request);
            Assert.True(response.IsSuccessStatusCode, $"{edit.Kind} failed: {await response.Content.ReadAsStringAsync()}");
            var previous = Version(view);
            (view, _) = await ReadAsync(response);
            Assert.NotEqual(previous, Version(view));
            Assert.DoesNotContain(store.Opened, media.Contains);
        }

        var current = await service.GetDocumentMetadataAsync(original.ResourceId, actor);
        await using var after = Assert.IsType<ChunkMapStream>(await service.Provider.Packages.OpenReadAsync(current.Package));
        var retained = Assert.Single(after.ZipIndex!.Entries, e => e.FullName == entry.FullName);
        Assert.Equal(entry.LocalRecordSlices.AsEnumerable(), retained.LocalRecordSlices);
        Assert.All(media, handle => Assert.Contains(after.ChunkMap.Slices, s => s.ElementHandle == handle));
        using var document = SpreadsheetDocument.Open(after, false);
        var sheet = Assert.Single(document.WorkbookPart!.WorksheetParts);
        Assert.Empty(sheet.TableDefinitionParts);
        Assert.Single(sheet.DrawingsPart!.ChartParts);
        using var actual = new MemoryStream();
        using var thumbnail = document.ThumbnailPart!.GetStream();
        thumbnail.CopyTo(actual);
        Assert.Equal(image, actual.ToArray());
    }

    private static byte[] StoreMediaLast(byte[] source, bool addImage, int? imageSize = null, string? workbookDirectory = null)
    {
        using var input = new ZipArchive(new MemoryStream(source));
        using var result = new MemoryStream();
        using (var output = new ZipArchive(result, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var part in input.Entries.OrderBy(e => e.FullName.EndsWith(".png", StringComparison.OrdinalIgnoreCase)))
            {
                using var from = part.Open();
                var name = workbookDirectory is null ? part.FullName :
                    part.FullName.Replace("xl/", workbookDirectory, StringComparison.Ordinal);
                using var to = output.CreateEntry(name, CompressionLevel.NoCompression).Open();
                if (workbookDirectory is not null &&
                    (part.FullName == "[Content_Types].xml" || part.FullName.EndsWith(".rels", StringComparison.Ordinal)))
                {
                    using var reader = new StreamReader(from);
                    using var writer = new StreamWriter(to);
                    writer.Write(reader.ReadToEnd().Replace("xl/", workbookDirectory, StringComparison.Ordinal));
                }
                else
                {
                    from.CopyTo(to);
                }
            }
            if (addImage)
            {
                using var to = output.CreateEntry((workbookDirectory ?? "xl/") + "media/image1.png",
                    CompressionLevel.NoCompression).Open();
                to.Write(LargePng((byte)'a', imageSize));
            }
        }
        return result.ToArray();
    }

    [Fact]
    public async Task ConcurrentReadersOfOneLazyPictureShareThePayloadReadWhenOneCancels()
    {
        var store = new RecordingStore();
        var service = new CellBridgeDocumentService(new(new InMemoryDocumentRepository(store), store));
        var actor = new CellBridgeActor(new("owner", "owner", "owner"), CanCreate: true);
        var head = (await service.CreateAsync("/shared/Lazy.docx", WordPackage(false, 1024), actor))!;
        await using var package = Assert.IsType<ChunkMapStream>(await service.Provider.Packages.OpenReadAsync(head.Package));
        var entry = package.ZipIndex!.Entries.First(e => e.FullName.EndsWith(".png", StringComparison.OrdinalIgnoreCase));
        var picture = BrowserImage.CreateLazy("image/png", entry, package.ChunkMap);
        using var cache = new BrowserImageCache(default, TimeProvider.System);
        cache.Store(head.Package, ".docx", [picture]);
        store.Opened.Clear();
        var started = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var resume = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        store.BeforeRead = token =>
        {
            started.TrySetResult();
            return resume.Task.WaitAsync(TimeSpan.FromSeconds(10), token);
        };
        ValueTask<(BrowserImage? Image, bool Loaded)> Get(CancellationToken token = default) =>
            cache.GetAsync(service, head.Package, ".docx", picture.Digest,
                _ => throw new InvalidOperationException("The projection is cached."), token);

        using var cancellation = new CancellationTokenSource();
        var first = Get(cancellation.Token).AsTask();
        await started.Task.WaitAsync(TimeSpan.FromSeconds(10));
        var second = Get().AsTask();
        cancellation.Cancel();
        try { await Assert.ThrowsAnyAsync<OperationCanceledException>(() => first.WaitAsync(TimeSpan.FromSeconds(5))); }
        finally { resume.TrySetResult(); }
        var result = await second;
        Assert.True(result.Image!.HasBytes);
        Assert.Equal(picture.Digest, result.Image.Digest);
        Assert.Same(result.Image, (await Get()).Image);
        Assert.Single(store.Opened);
    }

    private class RecordingStore : IContentStore
    {
        private readonly InMemoryContentStore _inner = new();
        public ConcurrentQueue<ContentHandle> Opened { get; } = new();
        public bool Durable => false;
        public bool Shared => false;
        public ValueTask<ContentHandle> WriteAsync(Stream stream, CancellationToken ct = default) => _inner.WriteAsync(stream, ct);
        public Func<CancellationToken, Task>? BeforeRead { get; set; }
        public virtual async ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken ct = default)
        {
            Opened.Enqueue(handle);
            if (BeforeRead is { } before) await before(ct);
            return await _inner.OpenReadAsync(handle, ct);
        }
    }

    private sealed class BatchRecordingStore : RecordingStore, IContentBatchReader
    {
        private int _batchReads;
        private int _singleReads;
        public int BatchReads => Volatile.Read(ref _batchReads);
        public int SingleReads => Volatile.Read(ref _singleReads);

        public override ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken ct = default)
        {
            Interlocked.Increment(ref _singleReads);
            return base.OpenReadAsync(handle, ct);
        }

        public async ValueTask<IReadOnlyDictionary<string, byte[]>> ReadManyAsync(
            IReadOnlyCollection<ContentHandle> handles, CancellationToken ct = default)
        {
            Interlocked.Increment(ref _batchReads);
            var result = new Dictionary<string, byte[]>(StringComparer.Ordinal);
            foreach (var handle in handles)
            {
                await using var stream = await base.OpenReadAsync(handle, ct);
                var bytes = new byte[checked((int)handle.Length)];
                await stream.ReadExactlyAsync(bytes, ct);
                result.Add(handle.Key, bytes);
            }
            return result;
        }
    }

    [Theory]
    [InlineData(true, false)]
    [InlineData(true, true)]
    [InlineData(false, false)]
    public async Task SavesAndPeerReloadsReuseMatchingImageUrls(bool word, bool nested)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync("owner");
        var editor = word ? "word" : "slides";
        var extension = word ? "docx" : "pptx";
        var package = word ? WordPackage(nested) : SlidesPackage();
        var document = await fixture.Service.CreateAsync($"/shared/Pictures.{extension}", package,
            new CellBridgeActor(new("owner", "owner", "owner"), CanCreate: true));
        Assert.NotNull(document);
        var path = $"/api/{editor}/{document.ResourceId:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var digest = initial.GetProperty("imageDigest").GetString();
        Assert.Matches("^[A-F0-9]{64}$", digest!);
        var urls = ImageUrls(initial, word, nested);
        Assert.Equal(word ? 2 : 1, urls.Length);
        Assert.All(urls, url => Assert.StartsWith(path + "/images/", url));
        Assert.Equal(LargePng((byte)'a'), await owner.GetByteArrayAsync(urls[0]));
        if (word) Assert.Equal(LargePng((byte)'b'), await owner.GetByteArrayAsync(urls[1]));
        if (word) Assert.NotEqual(urls[0], urls[1]);

        using var shortResponse = await PostAsync(owner, path, initial, word, "First save", digest);
        var (saved, shortSize) = await ReadAsync(shortResponse);
        Assert.True(saved.GetProperty("imagesReused").GetBoolean());
        Assert.Equal(digest, saved.GetProperty("imageDigest").GetString());
        Assert.NotEqual(Version(initial), Version(saved));
        Assert.Equal(initial.GetProperty("mergeScope").GetString(), saved.GetProperty("mergeScope").GetString());
        if (word)
        {
            Assert.Equal("1", initial.GetProperty("imageRevision").GetString());
            Assert.Equal("2", saved.GetProperty("imageRevision").GetString());
            Assert.All(ImageUrls(saved, word, nested), url => Assert.Equal("", url));
        }
        else
            Assert.False(saved.GetProperty("deck").TryGetProperty("images", out _));

        using var stale = await PostAsync(owner, path, initial, word, "Stale edit", digest);
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);

        using var getWithDigest = new HttpRequestMessage(HttpMethod.Get, path);
        getWithDigest.Headers.Add(DigestHeader, digest);
        using var opened = await owner.SendAsync(getWithDigest);
        var (reopened, _) = await ReadAsync(opened);
        Assert.True(reopened.GetProperty("imagesReused").GetBoolean());
        Assert.Equal(digest, reopened.GetProperty("imageDigest").GetString());
        Assert.Equal(Version(saved), Version(reopened));

        using var ordinaryResponse = await PostAsync(owner, path, reopened, word, "Second save");
        var (ordinary, fullSize) = await ReadAsync(ordinaryResponse);
        AssertFull(ordinary);
        Assert.True(fullSize < 32 * 1024);
        Assert.True(shortSize < fullSize);

        using var mismatch = await PostAsync(owner, path, ordinary, word, "Third save", new string('0', 64));
        var (full, _) = await ReadAsync(mismatch);
        AssertFull(full);

        void AssertFull(JsonElement data)
        {
            Assert.False(data.GetProperty("imagesReused").GetBoolean());
            Assert.Equal(digest, data.GetProperty("imageDigest").GetString());
            Assert.Equal(urls, ImageUrls(data, word, nested));
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task ImageReadsAuthorizeBeforeRevalidationAndSelectTheRequestedDocumentAndRevision(bool word)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync("owner");
        using var other = await fixture.SignInAsync("other", canCreate: false);
        var editor = word ? "word" : "slides";
        var extension = word ? "docx" : "pptx";
        var (empty, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, $"Blank.{extension}", extension);
        var created = await fixture.Service.CreateAsync($"/shared/Original.{extension}",
            word ? WordPackage(false) : SlidesPackage(), new CellBridgeActor(new("owner", "owner", "owner"), CanCreate: true));
        Assert.NotNull(created);
        var path = $"/api/{editor}/{created.ResourceId:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var url = ImageUrls(initial, word, false)[0]!;
        using var first = await owner.GetAsync(url);
        first.EnsureSuccessStatusCode();
        Assert.True(first.Headers.CacheControl?.Private);
        Assert.True(first.Headers.CacheControl?.NoCache);
        Assert.Equal("nosniff", Assert.Single(first.Headers.GetValues("X-Content-Type-Options")));
        Assert.Equal("image/png", first.Content.Headers.ContentType?.MediaType);
        var original = await first.Content.ReadAsByteArrayAsync();
        Assert.Equal(LargePng((byte)'a'), original);
        var tag = first.Headers.ETag!;
        Assert.Equal($"\"{url.Split('/')[^1]}\"", tag.Tag);

        using var hit = await Revalidate(owner, url);
        Assert.Equal(HttpStatusCode.NotModified, hit.StatusCode);
        Assert.Empty(await hit.Content.ReadAsByteArrayAsync());
        using var denied = await Revalidate(other, url);
        Assert.Equal(HttpStatusCode.Forbidden, denied.StatusCode);
        Assert.True(denied.Headers.CacheControl?.NoStore);
        Assert.Null(denied.Headers.ETag);

        using var crossDocument = await Revalidate(owner, url.Replace(created.ResourceId.ToString("D"), empty.ToString("D")));
        Assert.Equal(HttpStatusCode.NotFound, crossDocument.StatusCode);

        var data = SlidesTestDeck.PixelBase64;
        object change = word
            ? new { version = Version(initial), objectEdit = new { source = 1, data } }
            : new { version = Version(initial), edit = new { kind = "replaceImage", slide = 0, shape = 8, data } };
        using var save = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(change) };
        save.Headers.Add(AuthenticationServices.AntiforgeryHeader, initial.GetProperty("csrfToken").GetString());
        using var saved = await owner.SendAsync(save);
        var (updated, _) = await ReadAsync(saved);
        var replacement = ImageUrls(updated, word, false)[0]!;
        Assert.NotEqual(url, replacement);
        Assert.Equal(Convert.FromBase64String(data), await owner.GetByteArrayAsync(replacement));
        using var stale = await Revalidate(owner, url);
        Assert.Equal(HttpStatusCode.NotFound, stale.StatusCode);

        var preview = await owner.GetFromJsonAsync<JsonElement>(path + "/versions/1");
        if (word) Assert.Equal("1", preview.GetProperty("imageRevision").GetString());
        var historical = ImageUrls(preview, word, false)[0]!;
        Assert.Equal(url.Replace(path, path + "/versions/1"), historical);
        Assert.Equal(original, await owner.GetByteArrayAsync(historical));
        using var historicalDenied = await Revalidate(other, historical);
        Assert.Equal(HttpStatusCode.Forbidden, historicalDenied.StatusCode);
        using var wrongRevision = await Revalidate(owner, replacement.Replace(path, path + "/versions/1"));
        Assert.Equal(HttpStatusCode.NotFound, wrongRevision.StatusCode);

        async Task<HttpResponseMessage> Revalidate(HttpClient client, string path)
        {
            using var request = new HttpRequestMessage(HttpMethod.Get, path);
            request.Headers.IfNoneMatch.Add(tag);
            return await client.SendAsync(request);
        }
    }

    [Fact]
    public async Task AnUncachedImageCanBeReadDirectlyAndRevocationBlocksConditionalReads()
    {
        var store = new InMemoryContentStore();
        var repository = new MetadataReadRepository(new InMemoryDocumentRepository(store));
        var service = new CellBridgeDocumentService(new(repository, store));
        await using var fixture = await BrowserEditorFixture.StartAsync(services => services.AddSingleton(service));
        using var reader = await fixture.SignInAsync("reader", canCreate: false);
        var owner = new CellBridgeActor(new("owner", "owner", "owner"), CanCreate: true);
        var head = Assert.IsType<DocumentHead>(await fixture.Service.CreateAsync("/shared/Direct.pptx", SlidesPackage(), owner));
        var id = head.ResourceId;
        var image = LargePng((byte)'a');
        var path = $"/api/slides/{id:D}/images/{ImageDigest(image)}";
        await SetReaderAccessAsync(service, id, owner, DocumentAccess.Read);
        using var response = await reader.GetAsync(path);
        response.EnsureSuccessStatusCode();
        Assert.Equal(image, await response.Content.ReadAsByteArrayAsync());
        var before = repository.MetadataReads;
        using var conditional = new HttpRequestMessage(HttpMethod.Get, path);
        conditional.Headers.IfNoneMatch.Add(response.Headers.ETag!);
        using var unchanged = await reader.SendAsync(conditional);
        Assert.Equal(HttpStatusCode.NotModified, unchanged.StatusCode);
        Assert.Equal(before + 2, repository.MetadataReads); // Select the package and recheck access.
        await SetReaderAccessAsync(service, id, owner, DocumentAccess.None);
        using var request = new HttpRequestMessage(HttpMethod.Get, path);
        request.Headers.IfNoneMatch.Add(response.Headers.ETag!);
        using var denied = await reader.SendAsync(request);
        Assert.Equal(HttpStatusCode.Forbidden, denied.StatusCode);
        Assert.True(denied.Headers.CacheControl?.NoStore);
    }

    private static async Task SetReaderAccessAsync(CellBridgeDocumentService service, Guid id, CellBridgeActor owner,
        DocumentAccess access)
    {
        var current = await service.GetDocumentMetadataAsync(id, owner);
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await service.SetRecipientGrantAsync(id,
            current.LifecycleGeneration, current.AuthorityGeneration, owner, new("reader", "reader", "Reader"), access));
    }

    private static string ImageDigest(byte[] image)
    {
        var hash = Convert.ToHexStringLower(System.Security.Cryptography.SHA256.HashData(image));
        byte[] content = [.. "image/png\0"u8, .. Encoding.ASCII.GetBytes(hash)];
        return Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(content));
    }

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(false, true, false)]
    [InlineData(true, true, false)]
    [InlineData(false, false, true)]
    [InlineData(true, false, true)]
    public async Task ConcurrentColdPicturesShareOneOpenAndRecheckEachReader(bool readerFirst, bool cancel, bool revoke)
    {
        var store = new InMemoryContentStore();
        var repository = new ImageReadRepository(new InMemoryDocumentRepository(store));
        var service = new CellBridgeDocumentService(new(repository, store));
        var clock = new ImageCacheClock();
        await using var fixture = await BrowserEditorFixture.StartAsync(services =>
        {
            services.AddSingleton(service);
            services.AddSingleton(provider => new BrowserImageCache(
                provider.GetRequiredService<IHostApplicationLifetime>().ApplicationStopping, clock));
        });
        using var owner = await fixture.SignInAsync("owner");
        using var reader = await fixture.SignInAsync("reader", canCreate: false);
        var actor = new CellBridgeActor(new("owner", "owner", "owner"), CanCreate: true);
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/Two.docx", WordPackage(false, 1024), actor));
        var id = head.ResourceId;
        await SetReaderAccessAsync(service, id, actor, DocumentAccess.Read);
        var a = LargePng((byte)'a', 1024);
        var b = LargePng((byte)'b', 1024);
        var path = $"/api/word/{id:D}/images/";
        using var cancellation = new CancellationTokenSource();
        var ownerPath = path + ImageDigest(a);
        var readerPath = path + ImageDigest(b);
        var ownerRead = readerFirst ? null : owner.GetByteArrayAsync(ownerPath);
        var readerRead = readerFirst ? reader.GetAsync(readerPath, cancellation.Token) : null;
        await repository.Started.Task.WaitAsync(TimeSpan.FromSeconds(10));

        // A metadata read can finish before the second reader joins the load.
        // Observe entry into the cache lock while the first load is still blocked.
        var selected = clock.NextLookup();
        ownerRead ??= owner.GetByteArrayAsync(ownerPath);
        readerRead ??= reader.GetAsync(readerPath, cancellation.Token);
        try
        {
            await selected.WaitAsync(TimeSpan.FromSeconds(10));
            if (revoke) await SetReaderAccessAsync(service, id, actor, DocumentAccess.None);
            if (cancel)
            {
                cancellation.Cancel();
                await Assert.ThrowsAnyAsync<OperationCanceledException>(() => readerRead.WaitAsync(TimeSpan.FromSeconds(10)));
            }
        }
        finally
        {
            repository.Resume.SetResult();
        }
        Assert.Equal(a, await ownerRead);
        if (!cancel)
        {
            using var response = await readerRead;
            if (revoke)
            {
                Assert.Equal(HttpStatusCode.Forbidden, response.StatusCode);
                Assert.Null(response.Headers.ETag);
            }
            else
            {
                response.EnsureSuccessStatusCode();
                Assert.Equal(b, await response.Content.ReadAsByteArrayAsync());
            }
        }
        Assert.Equal(1, repository.Reads);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task FailedOrAbandonedColdReadCanBeRetried(bool cancel)
    {
        var store = new InMemoryContentStore();
        var repository = new ImageReadRepository(new InMemoryDocumentRepository(store)) { FailFirst = !cancel };
        var service = new CellBridgeDocumentService(new(repository, store));
        await using var fixture = await BrowserEditorFixture.StartAsync(services => services.AddSingleton(service));
        using var owner = await fixture.SignInAsync("owner");
        var actor = new CellBridgeActor(new("owner", "owner", "owner"), CanCreate: true);
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/Retry.pptx", SlidesPackage(1024), actor));
        var image = LargePng((byte)'a', 1024);
        var path = $"/api/slides/{head.ResourceId:D}/versions/1/images/{ImageDigest(image)}";
        using var cancellation = new CancellationTokenSource();
        var first = owner.GetAsync(path, cancellation.Token);
        await repository.Started.Task.WaitAsync(TimeSpan.FromSeconds(10));
        if (cancel)
        {
            cancellation.Cancel();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => first.WaitAsync(TimeSpan.FromSeconds(10)));
            await repository.Cancelled.Task.WaitAsync(TimeSpan.FromSeconds(10));
        }
        else
        {
            repository.Resume.SetResult();
            using var response = await first;
            Assert.Equal(HttpStatusCode.ServiceUnavailable, response.StatusCode);
        }
        Assert.Equal(image, await owner.GetByteArrayAsync(path));
        Assert.Equal(2, repository.Reads);
    }

    private sealed class ImageCacheClock : TimeProvider
    {
        private TaskCompletionSource? _next;
        public Task NextLookup()
        {
            var next = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            Interlocked.Exchange(ref _next, next);
            return next.Task;
        }

        public override DateTimeOffset GetUtcNow()
        {
            Interlocked.Exchange(ref _next, null)?.TrySetResult();
            return TimeProvider.System.GetUtcNow();
        }
    }

    [Fact]
    public async Task ColdImageReadsKeepTheirSlotUntilReconstructionFinishes()
    {
        var store = new InMemoryContentStore();
        var repository = new ImageReadRepository(new InMemoryDocumentRepository(store)) { BlockedReads = 2 };
        var service = new CellBridgeDocumentService(new(repository, store));
        var clock = new ImageCacheClock();
        await using var fixture = await BrowserEditorFixture.StartAsync(services =>
        {
            services.AddSingleton(service);
            services.AddSingleton(provider => new BrowserImageCache(
                provider.GetRequiredService<IHostApplicationLifetime>().ApplicationStopping, clock));
        });
        using var owner = await fixture.SignInAsync("owner");
        var actor = new CellBridgeActor(new("owner", "owner", "owner"), CanCreate: true);
        var bytes = WordPackage(false, 1024);
        var image = LargePng((byte)'a', 1024);
        var paths = new string[3];
        for (var i = 0; i < paths.Length; i++)
        {
            var head = Assert.IsType<DocumentHead>(await service.CreateAsync($"/shared/{i}.docx", bytes, actor));
            paths[i] = $"/api/word/{head.ResourceId:D}/images/{ImageDigest(image)}";
        }

        using var cancel = new CancellationTokenSource();
        var first = owner.GetByteArrayAsync(paths[0], cancel.Token);
        var second = owner.GetByteArrayAsync(paths[1]);
        Task<byte[]> queued;
        try
        {
            await repository.Started.Task.WaitAsync(TimeSpan.FromSeconds(10));
            var selected = clock.NextLookup();
            queued = owner.GetByteArrayAsync(paths[2]);
            await selected.WaitAsync(TimeSpan.FromSeconds(10));
            cancel.Cancel();
            await repository.Cancelled.Task.WaitAsync(TimeSpan.FromSeconds(10));
            Assert.Equal(2, repository.Reads);
        }
        finally
        {
            repository.Resume.SetResult();
        }
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => first);
        Assert.Equal(image, await second);
        Assert.Equal(image, await queued.WaitAsync(TimeSpan.FromSeconds(10)));
        Assert.Equal(3, repository.Reads);
    }

    [Fact]
    public async Task HostsShareNeitherInFlightReadsNorCachedImagesEvenWithTheSameDocumentService()
    {
        var store = new InMemoryContentStore();
        var repository = new ImageReadRepository(new InMemoryDocumentRepository(store));
        var service = new CellBridgeDocumentService(new(repository, store));
        await using var first = await BrowserEditorFixture.StartAsync(services => services.AddSingleton(service));
        await using var second = await BrowserEditorFixture.StartAsync(services => services.AddSingleton(service));
        using var owner = await first.SignInAsync("owner");
        using var otherOwner = await second.SignInAsync("owner");
        var actor = new CellBridgeActor(new("owner", "owner", "owner"), CanCreate: true);
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/Two.docx", WordPackage(false, 1024), actor));
        var a = LargePng((byte)'a', 1024);
        var b = LargePng((byte)'b', 1024);
        var path = $"/api/word/{head.ResourceId:D}/images/";
        var pending = owner.GetByteArrayAsync(path + ImageDigest(a));
        try
        {
            await repository.Started.Task.WaitAsync(TimeSpan.FromSeconds(10));
            Assert.Equal(a, await otherOwner.GetByteArrayAsync(path + ImageDigest(a)).WaitAsync(TimeSpan.FromSeconds(10)));
            Assert.Equal(b, await otherOwner.GetByteArrayAsync(path + ImageDigest(b)));
            Assert.Equal(2, repository.Reads);
        }
        finally
        {
            repository.Resume.TrySetResult();
        }
        Assert.Equal(a, await pending);

        await using var third = await BrowserEditorFixture.StartAsync(services => services.AddSingleton(service));
        using var thirdOwner = await third.SignInAsync("owner");
        Assert.Equal(a, await thirdOwner.GetByteArrayAsync(path + ImageDigest(a)));
        Assert.Equal(3, repository.Reads);
    }

    [Theory]
    [InlineData(true, 8_000L)]
    [InlineData(false, 6_000L)]
    public async Task ImageEntriesRetainUsefulHitsUnderPressure(bool oversized, long sizeLimit)
    {
        var store = new InMemoryContentStore();
        var repository = new ImageReadRepository(new InMemoryDocumentRepository(store));
        repository.Resume.SetResult();
        var service = new CellBridgeDocumentService(new(repository, store));
        await using var fixture = await BrowserEditorFixture.StartAsync(services =>
        {
            services.AddSingleton(service);
            services.AddSingleton(provider => new BrowserImageCache(
                provider.GetRequiredService<IHostApplicationLifetime>().ApplicationStopping, TimeProvider.System, sizeLimit));
        });
        using var owner = await fixture.SignInAsync("owner");
        var actor = new CellBridgeActor(new("owner", "owner", "owner"), CanCreate: true);
        var bytes = WordPackage(false, 1024, extraPictures: oversized ? 4 : 0);
        var first = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/First.docx", bytes, actor));
        var path = $"/api/word/{first.ResourceId:D}";
        using var view = await owner.GetAsync(path);
        view.EnsureSuccessStatusCode();

        var a = LargePng((byte)'a', 1024);
        var b = LargePng((byte)'b', 1024);
        var aPath = path + "/images/" + ImageDigest(a);
        var bPath = path + "/images/" + ImageDigest(b);
        if (oversized)
        {
            Assert.Equal(a, await owner.GetByteArrayAsync(aPath));
            Assert.Equal(1, repository.Reads);
            var e = LargePng((byte)'e', 1024);
            var f = LargePng((byte)'f', 1024);
            Assert.Equal(e, await owner.GetByteArrayAsync(path + "/images/" + ImageDigest(e)));
            Assert.Equal(f, await owner.GetByteArrayAsync(path + "/images/" + ImageDigest(f)));
            using var unknown = await owner.GetAsync(path + "/images/" + new string('0', 64));
            Assert.Equal(HttpStatusCode.NotFound, unknown.StatusCode);
            Assert.Equal(2, repository.Reads);
        }
        else
        {
            var second = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/Second.docx", bytes, actor));
            using var secondView = await owner.GetAsync($"/api/word/{second.ResourceId:D}");
            secondView.EnsureSuccessStatusCode();
            Assert.Equal(b, await owner.GetByteArrayAsync(bPath));
            Assert.Equal(2, repository.Reads);
            Assert.Equal(a, await owner.GetByteArrayAsync(aPath));
            Assert.Equal(b, await owner.GetByteArrayAsync(bPath));
            Assert.Equal(3, repository.Reads);
        }
    }

    [Fact]
    public async Task HostStoppingCancelsItsPendingProjection()
    {
        var store = new InMemoryContentStore();
        var repository = new ImageReadRepository(new InMemoryDocumentRepository(store));
        var service = new CellBridgeDocumentService(new(repository, store));
        await using var fixture = await BrowserEditorFixture.StartAsync(services => services.AddSingleton(service));
        using var owner = await fixture.SignInAsync("owner");
        var actor = new CellBridgeActor(new("owner", "owner", "owner"), CanCreate: true);
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/Stop.docx", WordPackage(false, 1024), actor));
        var digest = ImageDigest(LargePng((byte)'a', 1024));
        var pending = owner.GetAsync($"/api/word/{head.ResourceId:D}/images/{digest}");
        await repository.Started.Task.WaitAsync(TimeSpan.FromSeconds(10));

        fixture.Services.GetRequiredService<IHostApplicationLifetime>().StopApplication();
        await repository.Cancelled.Task.WaitAsync(TimeSpan.FromSeconds(10));
        using var response = await pending.WaitAsync(TimeSpan.FromSeconds(10));
        Assert.Null(response.Headers.ETag);
    }

    [Fact]
    public async Task DeletingDuringAColdHistoricalReadPreventsConditionalDelivery()
    {
        var store = new InMemoryContentStore();
        var repository = new ImageReadRepository(new InMemoryDocumentRepository(store));
        var service = new CellBridgeDocumentService(new(repository, store));
        await using var fixture = await BrowserEditorFixture.StartAsync(services => services.AddSingleton(service));
        using var owner = await fixture.SignInAsync("owner");
        var actor = new CellBridgeActor(new("owner", "owner", "owner"), CanCreate: true);
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/Delete.pptx", SlidesPackage(1024), actor));
        var digest = ImageDigest(LargePng((byte)'a', 1024));
        using var request = new HttpRequestMessage(HttpMethod.Get,
            $"/api/slides/{head.ResourceId:D}/versions/1/images/{digest}");
        request.Headers.IfNoneMatch.ParseAdd($"\"{digest}\"");
        var read = owner.SendAsync(request);
        await repository.Started.Task.WaitAsync(TimeSpan.FromSeconds(10));
        Assert.Equal(DocumentDeletionStatus.Deleted, await service.DeleteDocumentAsync(head.ResourceId,
            head.LifecycleGeneration, head.StateVersion, actor));
        repository.Resume.SetResult();
        using var response = await read;
        Assert.Equal(HttpStatusCode.Forbidden, response.StatusCode);
        Assert.Null(response.Headers.ETag);
    }

    private sealed class ImageReadRepository(IDocumentRepository inner) : RepositoryTestProxy(inner)
    {
        public TaskCompletionSource Started { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public TaskCompletionSource Resume { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public TaskCompletionSource Cancelled { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public bool FailFirst { get; init; }
        public int BlockedReads { get; init; } = 1;
        public int Reads;

        public override async ValueTask<PartitionRead?> ReadPartitionAsync(Guid id, PartitionReadRequest request,
            CancellationToken ct = default)
        {
            if (request is { PartitionKind: 0, IncludeBindings: true, StorageIndex: not null } &&
                Interlocked.Increment(ref Reads) <= BlockedReads)
            {
                if (Volatile.Read(ref Reads) == BlockedReads) Started.TrySetResult();
                try
                {
                    await Resume.Task.WaitAsync(TimeSpan.FromSeconds(15), ct);
                }
                catch (OperationCanceledException)
                {
                    Cancelled.TrySetResult();
                    // A shared batch can still be draining when its first reader cancels.
                    if (BlockedReads > 1) await Resume.Task.WaitAsync(TimeSpan.FromSeconds(15));
                    throw;
                }
                if (FailFirst) throw new StorageUnavailableException("Temporary failure");
            }
            return await base.ReadPartitionAsync(id, request, ct);
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task UploadLimitUsesDecodedImageBytesForWordAndSlides(bool word)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync("owner");
        var editor = word ? "word" : "slides";
        var extension = word ? "docx" : "pptx";
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, $"Limit.{extension}", extension);
        var path = $"/api/{editor}/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        const int limit = 14 * 1024 * 1024 / 10;
        using var oversized = await Upload(limit + 1);
        Assert.Equal(HttpStatusCode.UnprocessableEntity, oversized.StatusCode);
        Assert.Contains("1.4 MiB", await oversized.Content.ReadAsStringAsync());
        using var boundary = await Upload(limit);
        Assert.Equal(HttpStatusCode.OK, boundary.StatusCode);

        async Task<HttpResponseMessage> Upload(int size)
        {
            var data = Convert.ToBase64String(LargePng((byte)'a', size));
            object body = word
                ? new { version = Version(initial), pictureInsert = new { source = -1, data, alt = "Photo", width = 72, height = 72 } }
                : new { version = Version(initial), edit = new { kind = "insertImage", slide = 0, data } };
            using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(body) };
            request.Headers.Add(AuthenticationServices.AntiforgeryHeader, initial.GetProperty("csrfToken").GetString());
            return await owner.SendAsync(request);
        }
    }

    private static string? Version(JsonElement view) => view.GetProperty("version").GetString();

    private static string?[] ImageUrls(JsonElement view, bool word, bool nested)
    {
        if (!word) return view.GetProperty("deck").GetProperty("images").EnumerateArray()
            .Select(image => image.GetString()).ToArray();

        var blocks = view.GetProperty("layout").GetProperty("blocks");
        var picture = blocks[1].GetProperty("picture");
        var table = blocks[2].GetProperty("table");
        var cell = table.GetProperty("rows")[0].GetProperty("cells")[0];
        if (nested)
            cell = cell.GetProperty("nestedTables")[0].GetProperty("table").GetProperty("rows")[0].GetProperty("cells")[0];
        var cellPicture = cell.GetProperty("paragraphs")[0].GetProperty("picture");
        return [picture.GetProperty("dataUrl").GetString(), cellPicture.GetProperty("dataUrl").GetString()];
    }

    private static async Task<HttpResponseMessage> PostAsync(HttpClient client, string path, JsonElement view,
        bool word, string text, string? digest = null)
    {
        object body;
        if (word)
        {
            var paragraphs = JsonNode.Parse(view.GetProperty("paragraphs").GetRawText())!.AsArray();
            paragraphs[0]!["runs"]![0]!["text"] = text;
            body = new { version = Version(view), paragraphs };
        }
        else
        {
            body = new
            {
                version = Version(view),
                changes = new[] { new { slide = 0, shape = SlidesTestDeck.TextShapeId, paragraph = 0, text } }
            };
        }

        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(body) };
        request.Headers.Add(AuthenticationServices.AntiforgeryHeader, view.GetProperty("csrfToken").GetString());
        if (digest is not null) request.Headers.Add(DigestHeader, digest);
        return await client.SendAsync(request);
    }

    private static async Task<(JsonElement View, int Bytes)> ReadAsync(HttpResponseMessage response)
    {
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        var bytes = await response.Content.ReadAsByteArrayAsync();
        return (JsonSerializer.Deserialize<JsonElement>(bytes), bytes.Length);
    }

    private static byte[] SlidesPackage(int? imageSize = null, bool plainText = false)
    {
        using var stream = new MemoryStream();
        stream.Write(SlidesTestDeck.CreateWithContent());
        stream.Position = 0;
        using (var document = PresentationDocument.Open(stream, isEditable: true))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document));
            if (plainText)
                Assert.Single(slide.Slide!.Descendants<DocumentFormat.OpenXml.Drawing.Field>()).Parent!.Remove();
            using var png = new MemoryStream(LargePng((byte)'a', imageSize));
            Assert.Single(slide.ImageParts).FeedData(png);
        }
        return stream.ToArray();
    }

    private static byte[] WordPackage(bool nested, int? imageSize = null, int extraPictures = 0)
    {
        using var stream = new MemoryStream();
        var extra = Enumerable.Range(0, extraPictures)
            .Select(i => (Id: i + 3, Relationship: $"rIdExtra{i}", Fill: (byte)('c' + i))).ToArray();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            var picture = Picture(2, "rIdSecond");
            if (nested)
                picture = $"""
                    <w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc>
                      {picture}
                    </w:tc></w:tr></w:tbl>
                    <w:p/>
                    """;
            using var xml = new MemoryStream(Encoding.UTF8.GetBytes($$"""
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                    xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                    xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
                    xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <w:body>
                    <w:p><w:r><w:t>Initial text</w:t></w:r></w:p>
                    {{Picture(1, "rIdFirst")}}
                    <w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>
                      {{picture}}
                    </w:tc></w:tr></w:tbl>
                    {{string.Concat(extra.Select(item => Picture(item.Id, item.Relationship)))}}
                  </w:body>
                </w:document>
                """));
            main.FeedData(xml);
            using var first = new MemoryStream(LargePng((byte)'a', imageSize));
            using var second = new MemoryStream(LargePng((byte)'b', imageSize));
            main.AddImagePart(ImagePartType.Png, "rIdFirst").FeedData(first);
            main.AddImagePart(ImagePartType.Png, "rIdSecond").FeedData(second);
            foreach (var item in extra)
            {
                using var image = new MemoryStream(LargePng(item.Fill, imageSize));
                main.AddImagePart(ImagePartType.Png, item.Relationship).FeedData(image);
            }
        }
        return stream.ToArray();
    }

    private static string Picture(int id, string relationship) => $"""
        <w:p><w:r><w:drawing><wp:inline>
          <wp:extent cx="1828800" cy="914400"/>
          <wp:docPr id="{id}" name="Photo {id}"/>
          <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>
            <pic:nvPicPr><pic:cNvPr id="{id}" name="Photo {id}"/><pic:cNvPicPr/></pic:nvPicPr>
            <pic:blipFill><a:blip r:embed="{relationship}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
            <pic:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
          </pic:pic></a:graphicData></a:graphic>
        </wp:inline></w:drawing></w:r></w:p>
        """;

    private static byte[] LargePng(byte fill, int? size = null)
    {
        var pixel = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAAAAADRSSBWAAAAC0lEQVR42mOsZwAAAQQAgZPs07IAAAAASUVORK5CYII=");
        const int ihdrEnd = 33;
        var commentLength = size - pixel.Length - 12 ?? 1024 * 1024;
        var result = new byte[pixel.Length + commentLength + 12];
        pixel.AsSpan(0, ihdrEnd).CopyTo(result);
        var chunk = result.AsSpan(ihdrEnd, commentLength + 12);
        BinaryPrimitives.WriteInt32BigEndian(chunk, commentLength);
        "tEXtComment\0"u8.CopyTo(chunk[4..]);
        chunk[16..^4].Fill(fill);
        uint crc = uint.MaxValue;
        foreach (var value in chunk[4..^4])
        {
            crc ^= value;
            for (var bit = 0; bit < 8; bit++)
                crc = (crc >> 1) ^ ((crc & 1) == 0 ? 0u : 0xEDB88320u);
        }
        BinaryPrimitives.WriteUInt32BigEndian(chunk[^4..], ~crc);
        pixel.AsSpan(ihdrEnd).CopyTo(result.AsSpan(ihdrEnd + chunk.Length));
        return result;
    }
}
