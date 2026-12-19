using System.Net;
using System.Net.Http.Headers;
using System.Net.Http.Json;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using A = DocumentFormat.OpenXml.Drawing;

namespace CellBridge.WebDemo.Tests;

public sealed class NativeDocumentOperationsTests
{
    private const string Owner = "owner";
    private const string Reader = "reader";
    private const int OperationByteLimit = 16 * 1024 * 1024;
    private static readonly CellBridgeActor OwnerActor = new(new(Owner, Owner, Owner), CanCreate: true);

    [Fact]
    public async Task WorkbookCommandsPersistTypedBatchesAndUseTheSavedVersion()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Native.xlsx", "xlsx");
        var path = OperationsPath("workbooks", id);
        var initial = await ReadMetadataAsync(owner, path);
        Assert.True(initial.CanEdit);

        var list = await ExecuteAsync(owner, path, initial, new { operation = "listSheets" });
        Assert.Equal(initial.Version, VersionOf(list));
        var sheetId = Assert.Single(list.GetProperty("sheets").EnumerateArray()).GetProperty("sheetId").GetUInt32();
        Assert.Equal(initial.Version, (await ReadMetadataAsync(owner, path)).Version);

        var added = await ExecuteAsync(owner, path, initial,
            new { operation = "addSheet", initial.Version, sheetName = "Second sheet" });
        var secondId = added.GetProperty("addedSheetId").GetUInt32();
        var afterAdd = await ReadMetadataAsync(owner, path);
        Assert.Equal(VersionOf(added), afterAdd.Version);
        Assert.NotEqual(initial.Version, afterAdd.Version);

        const string farCell = "XFD1048576";
        var sheets = new[]
        {
            new { sheetId, edits = new[] { Number(farCell, "42.5"), Number("A1", "11") } },
            new { sheetId = secondId, edits = new[] { Number("B2", "99") } },
        };
        var written = await ExecuteAsync(owner, path, afterAdd, new { operation = "setCells", afterAdd.Version, sheets });
        var afterSet = await ReadMetadataAsync(owner, path);
        Assert.Equal(VersionOf(written), afterSet.Version);
        Assert.NotEqual(afterAdd.Version, afterSet.Version);

        using var stale = await PostAsync(owner, path, afterAdd.CsrfToken,
            new { operation = "clearRange", afterAdd.Version, sheetId, range = farCell });
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);

        var invalidBatch = new[]
        {
            new { sheetId, edits = new[] { Number(farCell, "0") } },
            new { sheetId = uint.MaxValue, edits = new[] { Number("A1", "12") } },
        };
        using var rejected = await PostAsync(owner, path, afterSet.CsrfToken,
            new { operation = "setCells", afterSet.Version, sheets = invalidBatch });
        Assert.Equal(HttpStatusCode.OK, rejected.StatusCode);
        var rejection = await rejected.Content.ReadFromJsonAsync<JsonElement>();
        Assert.Equal("notFound", rejection.GetProperty("status").GetString());

        var range = await ExecuteAsync(owner, path, afterSet, new { operation = "readRange", sheetId, range = farCell });
        var cell = Assert.Single(range.GetProperty("cells").EnumerateArray());
        Assert.Equal(farCell, cell.GetProperty("address").GetString());
        Assert.Equal("number", cell.GetProperty("value").GetProperty("type").GetString());
        Assert.Equal("42.5", cell.GetProperty("value").GetProperty("rawValue").GetString());
        Assert.Equal(afterSet.Version, VersionOf(range));

        var cleared = await ExecuteAsync(owner, path, afterSet,
            new { operation = "clearRange", afterSet.Version, sheetId, range = "A1" });
        Assert.Equal(VersionOf(cleared), (await ReadMetadataAsync(owner, path)).Version);
        Assert.NotEqual(afterSet.Version, VersionOf(cleared));

        using var stream = new MemoryStream(await owner.GetByteArrayAsync(download));
        using var file = SpreadsheetDocument.Open(stream, isEditable: false);
        var workbook = file.WorkbookPart!;
        Assert.Collection(workbook.Workbook!.Sheets!.Elements<Sheet>(), sheet =>
        {
            Assert.Equal(sheetId, sheet.SheetId!.Value);
            var cells = Cells(workbook, sheet);
            Assert.Equal("42.5", Assert.Single(cells, cell => cell.CellReference?.Value == farCell).CellValue?.Text);
            Assert.DoesNotContain(cells, cell => cell.CellReference?.Value == "A1" && cell.CellValue is not null);
        }, sheet =>
        {
            Assert.Equal(secondId, sheet.SheetId!.Value);
            Assert.Equal("Second sheet", sheet.Name!.Value);
            var cell = Assert.Single(Cells(workbook, sheet));
            Assert.Equal("B2", cell.CellReference?.Value);
            Assert.Equal("99", cell.CellValue?.Text);
        });

        static object Number(string address, string rawValue) => new { address, value = new { type = "number", rawValue } };
        static Cell[] Cells(WorkbookPart workbook, Sheet sheet) =>
            ((WorksheetPart)workbook.GetPartById(sheet.Id!.Value!)).Worksheet!.Descendants<Cell>().ToArray();
    }

    [Fact]
    public async Task WorkbookRejectsMissingCellTypeAndPreservesThePopulatedCell()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "RequiredType.xlsx", "xlsx");
        var path = OperationsPath("workbooks", id);
        var initial = await ReadMetadataAsync(owner, path);
        var list = await ExecuteAsync(owner, path, initial, new { operation = "listSheets" });
        var sheetId = Assert.Single(list.GetProperty("sheets").EnumerateArray()).GetProperty("sheetId").GetUInt32();

        var typedEdits = new[] { new { address = "A1", value = new { type = "number", rawValue = "42" } } };
        var written = await ExecuteAsync(owner, path, initial, new
        {
            operation = "setCells",
            initial.Version,
            sheets = new[] { new { sheetId, edits = typedEdits } },
        });
        var version = VersionOf(written);
        Assert.NotEqual(initial.Version, version);

        var untypedEdits = new[] { new { address = "A1", value = new { rawValue = (string?)null } } };
        using var rejected = await PostAsync(owner, path, initial.CsrfToken, new
        {
            operation = "setCells",
            version,
            sheets = new[] { new { sheetId, edits = untypedEdits } },
        });
        Assert.Equal(HttpStatusCode.BadRequest, rejected.StatusCode);

        var current = await ReadMetadataAsync(owner, path);
        Assert.Equal(version, current.Version);
        var range = await ExecuteAsync(owner, path, current, new { operation = "readRange", sheetId, range = "A1" });
        var cell = Assert.Single(range.GetProperty("cells").EnumerateArray());
        Assert.Equal("A1", cell.GetProperty("address").GetString());
        var value = cell.GetProperty("value");
        Assert.Equal("number", value.GetProperty("type").GetString());
        Assert.Equal("42", value.GetProperty("rawValue").GetString());
    }

    [Theory]
    [InlineData("workbooks", "xlsx", "listSheets", "\"operation\": \"addSheet\", \"sheetName\": \"Duplicate\"")]
    [InlineData("slides", "pptx", "listSlides", "\"operation\": \"addSlide\"")]
    public async Task OperationsRejectDuplicateOperationFieldsBeforeSaving(string section, string extension,
        string readOperation, string writeFields)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, $"DuplicateOperation.{extension}", extension);
        var path = OperationsPath(section, id);
        var metadata = await ReadMetadataAsync(owner, path);

        using var content = new StringContent($$"""
            { "operation": "{{readOperation}}", "version": {{JsonSerializer.Serialize(metadata.Version)}}, {{writeFields}} }
            """, encoding: null, mediaType: "application/json");
        using var rejected = await PostContentAsync(owner, path, metadata.CsrfToken, content);
        Assert.Equal(HttpStatusCode.BadRequest, rejected.StatusCode);
        Assert.Equal(metadata.Version, (await ReadMetadataAsync(owner, path)).Version);
    }

    [Fact]
    public async Task PresentationCommandsPersistShapeTextAndNotesWithStableSlideIds()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        const string documentPath = "/shared/Native.pptx";
        using var blank = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());
        using var seed = BrowserSlides.Apply(blank, [new(0, -1, 0, "Original title")]);
        var created = await fixture.Service.CreateAsync(documentPath, seed.ToArray(), OwnerActor);
        Assert.NotNull(created);
        var path = OperationsPath("slides", created.ResourceId);
        var metadata = await ReadMetadataAsync(owner, path);

        var list = await ExecuteAsync(owner, path, metadata, new { operation = "listSlides" });
        var slideId = Assert.Single(list.GetProperty("slides").EnumerateArray()).GetProperty("id").GetUInt32();
        var original = await ExecuteAsync(owner, path, metadata, new { operation = "readSlide", slideId });
        var originalShape = Assert.Single(original.GetProperty("slide").GetProperty("shapes").EnumerateArray(),
            shape => shape.GetProperty("text").GetString() == "Original title");
        var shapeId = originalShape.GetProperty("id").GetUInt32();
        Assert.Equal(metadata.Version, (await ReadMetadataAsync(owner, path)).Version);

        var edited = await ExecuteAsync(owner, path, metadata,
            new { operation = "setShapeText", metadata.Version, slideId, shapeId, text = "Updated title" });
        var notes = await ExecuteAsync(owner, path, metadata,
            new { operation = "setSlideNotes", version = VersionOf(edited), slideId, text = "Presenter notes" });
        var added = await ExecuteAsync(owner, path, metadata,
            new { operation = "addSlide", version = VersionOf(notes), layoutFromSlideId = slideId });
        var addedId = added.GetProperty("addedSlideId").GetUInt32();
        Assert.NotEqual(slideId, addedId);
        var deleted = await ExecuteAsync(owner, path, metadata,
            new { operation = "deleteSlide", version = VersionOf(added), slideId = addedId });
        Assert.Equal(VersionOf(deleted), (await ReadMetadataAsync(owner, path)).Version);

        using var stale = await PostAsync(owner, path, metadata.CsrfToken,
            new { operation = "deleteSlide", version = VersionOf(added), slideId });
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
        using var stream = new MemoryStream(await owner.GetByteArrayAsync(documentPath + "?download=true"));
        using var file = PresentationDocument.Open(stream, isEditable: false);
        Assert.Equal(slideId, Assert.Single(file.PresentationPart!.Presentation!.SlideIdList!.ChildElements
            .OfType<DocumentFormat.OpenXml.Presentation.SlideId>()).Id!.Value);
        var slide = Assert.Single(SlidesTestDeck.OrderedSlides(file));
        Assert.Equal("Updated title", Assert.Single(SlidesTestDeck.TextOf(slide)));
        Assert.Contains(slide.NotesSlidePart!.NotesSlide!.Descendants<A.Text>(), text => text.Text == "Presenter notes");
    }

    [Theory]
    [InlineData("workbooks", "xlsx", "listSheets", "addSheet")]
    [InlineData("slides", "pptx", "listSlides", "addSlide")]
    public async Task OperationsEnforceReadAndWriteAccessAndAntiforgery(string section, string extension,
        string readOperation, string writeOperation)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, $"Protected.{extension}", extension);
        var path = OperationsPath(section, id);
        var head = await fixture.Service.GetDocumentMetadataAsync(id, OwnerActor);
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await fixture.Service.SetRecipientGrantAsync(id,
            head.LifecycleGeneration, head.AuthorityGeneration, OwnerActor, new(Reader, Reader, Reader), DocumentAccess.Read));
        var ownerMetadata = await ReadMetadataAsync(owner, path);

        using var anonymous = fixture.CreateClient();
        using var challenge = await anonymous.GetAsync(path);
        Assert.Equal(HttpStatusCode.Redirect, challenge.StatusCode);
        using var denied = await fixture.SignInAsync("other", canCreate: false);
        using var deniedMetadata = await denied.GetAsync(path);
        Assert.Equal(HttpStatusCode.Forbidden, deniedMetadata.StatusCode);
        using var reader = await fixture.SignInAsync(Reader, canCreate: false);
        var readerMetadata = await ReadMetadataAsync(reader, path);
        Assert.False(readerMetadata.CanEdit);
        var read = new { operation = readOperation };
        var readResult = await ExecuteAsync(reader, path, readerMetadata, read);
        Assert.Equal(ownerMetadata.Version, VersionOf(readResult));
        Assert.False(readResult.GetProperty("canEdit").GetBoolean());

        object write = extension == "xlsx"
            ? new { operation = writeOperation, readerMetadata.Version, sheetName = "Denied" }
            : new { operation = writeOperation, readerMetadata.Version };
        using var rejectedWrite = await PostAsync(reader, path, readerMetadata.CsrfToken, write);
        Assert.Equal(HttpStatusCode.Forbidden, rejectedWrite.StatusCode);
        using var missingToken = await PostAsync(owner, path, null, read);
        Assert.Equal(HttpStatusCode.BadRequest, missingToken.StatusCode);
        using var invalidToken = await PostAsync(owner, path, "invalid", write);
        Assert.Equal(HttpStatusCode.BadRequest, invalidToken.StatusCode);

        foreach (var invalid in new object[] { new { }, new { operation = 0 }, new { operation = "unknown" },
            new { operation = writeOperation } })
        {
            using var response = await PostAsync(owner, path, ownerMetadata.CsrfToken, invalid);
            Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
        }
        Assert.Equal(ownerMetadata.Version, (await ReadMetadataAsync(owner, path)).Version);
    }

    [Fact]
    public async Task OperationsRejectOversizedBodiesAndPackages()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Small.xlsx", "xlsx");
        var path = OperationsPath("workbooks", id);
        var metadata = await ReadMetadataAsync(owner, path);
        var largeBytes = new byte[OperationByteLimit + 1];

        using var known = new ByteArrayContent(largeBytes);
        Assert.Equal(largeBytes.Length, known.Headers.ContentLength);
        using var knownRejected = await PostContentAsync(owner, path, metadata.CsrfToken, known);
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, knownRejected.StatusCode);
        using var unknown = new UnknownLengthContent(largeBytes);
        Assert.Null(unknown.Headers.ContentLength);
        using var unknownRejected = await PostContentAsync(owner, path, metadata.CsrfToken, unknown);
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, unknownRejected.StatusCode);
        Assert.Equal(metadata.Version, (await ReadMetadataAsync(owner, path)).Version);

        var oversized = await fixture.Service.CreateAsync("/shared/Oversized.xlsx", largeBytes, OwnerActor);
        Assert.NotNull(oversized);
        var oversizedPath = OperationsPath("workbooks", oversized.ResourceId);
        var oversizedMetadata = await ReadMetadataAsync(owner, oversizedPath);
        using var oversizedRead = await PostAsync(owner, oversizedPath, oversizedMetadata.CsrfToken,
            new { operation = "listSheets" });
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, oversizedRead.StatusCode);
        using var oversizedWrite = await PostAsync(owner, oversizedPath, oversizedMetadata.CsrfToken,
            new { operation = "addSheet", oversizedMetadata.Version, sheetName = "Rejected" });
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, oversizedWrite.StatusCode);

        using var staleOperation = await PostAsync(owner, oversizedPath, oversizedMetadata.CsrfToken,
            new { operation = "addSheet", version = "stale", sheetName = "Rejected" });
        Assert.Equal(HttpStatusCode.Conflict, staleOperation.StatusCode);
        var editorPath = $"/api/workbooks/{oversized.ResourceId:D}";
        using var staleEdit = await PostAsync(owner, editorPath, oversizedMetadata.CsrfToken,
            new { version = "stale", changes = new[] { new { sheet = "Sheet1", address = "A1", value = "7" } } });
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, staleEdit.StatusCode);
    }

    private static string OperationsPath(string section, Guid id) => $"/api/{section}/{id:D}/operations";

    private static async Task<Metadata> ReadMetadataAsync(HttpClient client, string path)
    {
        using var response = await client.GetAsync(path);
        response.EnsureSuccessStatusCode();
        Assert.True(response.Headers.CacheControl?.NoStore);
        var metadata = Assert.IsType<Metadata>(await response.Content.ReadFromJsonAsync<Metadata>());
        Assert.False(string.IsNullOrWhiteSpace(metadata.CsrfToken));
        Assert.False(string.IsNullOrWhiteSpace(metadata.Version));
        return metadata;
    }

    private static async Task<JsonElement> ExecuteAsync(HttpClient client, string path, Metadata metadata, object command)
    {
        using var response = await PostAsync(client, path, metadata.CsrfToken, command);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        var result = await response.Content.ReadFromJsonAsync<JsonElement>();
        Assert.Equal("success", result.GetProperty("status").GetString());
        return result;
    }

    private static string VersionOf(JsonElement result) => Assert.IsType<string>(result.GetProperty("version").GetString());

    private static Task<HttpResponseMessage> PostAsync(HttpClient client, string path, string? token, object command) =>
        PostContentAsync(client, path, token, JsonContent.Create(command));

    private static async Task<HttpResponseMessage> PostContentAsync(HttpClient client, string path, string? token,
        HttpContent content)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = content };
        content.Headers.ContentType ??= new MediaTypeHeaderValue("application/json");
        if (token is not null) request.Headers.Add(AuthenticationServices.AntiforgeryHeader, token);
        return await client.SendAsync(request);
    }

    private sealed record Metadata(string Version, bool CanEdit, string CsrfToken);

    private sealed class UnknownLengthContent(byte[] bytes) : HttpContent
    {
        protected override bool TryComputeLength(out long length)
        {
            length = 0;
            return false;
        }

        protected override Task SerializeToStreamAsync(Stream stream, TransportContext? context) =>
            stream.WriteAsync(bytes).AsTask();
    }
}
