using System.Collections.Concurrent;
using System.Net;
using System.Security.Claims;
using System.Text;
using CellBridge;
using CellBridge.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.InMemory;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.AspNetCore.Http.Features;

if (args is not [var addressFile, var scenario] || scenario is not ("accessDenied" or "outcomeUnknown" or "success"))
    throw new ArgumentException("Supply an address file and an Office review result to simulate.");

const string documentPath = "/shared/review.docx";
var owner = new CellBridgeActor(new("cli-test:owner", "owner", "Synthetic owner"), CanCreate: true);
var principal = new ClaimsPrincipal(new ClaimsIdentity(
    [new(CellBridgeActor.SubjectClaim, owner.Identity.Subject), new(ClaimTypes.Name, owner.Identity.Login)], "cli-test"));
var content = new InMemoryContentStore();
var documents = new InMemoryDocumentRepository(content);
var events = new ConcurrentQueue<string>();
int editorQueries = 0;
var builder = WebApplication.CreateSlimBuilder();
builder.Configuration.Sources.Clear();
builder.Logging.ClearProviders();
builder.WebHost.ConfigureKestrel(options => options.Listen(IPAddress.Loopback, 0));
builder.Services.AddAuthentication();
builder.Services.AddCellBridge(new(documents, content), requireDurability: false);

await using var app = builder.Build();
app.Use(async (context, next) =>
{
    context.User = principal;
    if (context.Request.Path != "/_vti_bin/cellstorage.svc")
    {
        await next(context);
        return;
    }

    var operation = await ReadOperationAsync(context);
    if (operation == "QueryEditors")
    {
        Interlocked.Increment(ref editorQueries);
        operation = null;
    }
    bool putChanges = operation == "PutChanges";
    if (!putChanges && (events.IsEmpty || (operation is null && scenario == "success")))
    {
        await next(context);
        return;
    }

    bool loseResponse = scenario == "outcomeUnknown" && events.IsEmpty;
    if (putChanges && (scenario == "success" || loseResponse))
    {
        // Record the committed upload before the client can send another request.
        await using var buffer = new MemoryStream();
        var responseBody = context.Response.Body;
        context.Response.Body = buffer;
        try { await next(context); }
        finally { context.Response.Body = responseBody; }
        if (loseResponse)
        {
            events.Enqueue($"{operation} lost {context.Response.StatusCode}");
            context.Abort();
        }
        else
        {
            events.Enqueue($"{operation} {context.Response.StatusCode}");
            buffer.Position = 0;
            await buffer.CopyToAsync(responseBody, context.RequestAborted);
        }
        return;
    }

    events.Enqueue($"{operation ?? "Other Office request"} 403");
    context.Features.GetRequiredFeature<IHttpResponseFeature>().ReasonPhrase = "Synthetic private server detail";
    context.Response.StatusCode = StatusCodes.Status403Forbidden;
});
app.UseAuthorization();
app.MapCellBridge();

var service = app.Services.GetRequiredService<CellBridgeDocumentService>();
var seeded = await service.CreateAsync(documentPath, CreatePackage(), owner) ?? throw new InvalidOperationException("Could not seed the review document.");
await service.CreateAsync("/shared/editors.xlsx", OfficeDocumentTemplates.CreateExcelWorkbook(), owner);
await service.CreateAsync("/shared/editors.pptx", OfficeDocumentTemplates.CreatePowerPointPresentation(), owner);
app.MapGet("/editor-queries", () => Volatile.Read(ref editorQueries));
app.MapGet("/evidence", async () =>
{
    var control = await documents.ReadControlAsync(seeded.ResourceId)
        ?? throw new InvalidOperationException("The review document disappeared.");
    return new { events = events.ToArray(), commits = control.Head.ContentVersion - seeded.ContentVersion };
});

await app.StartAsync();
await File.WriteAllTextAsync(addressFile + ".tmp", app.Urls.Single());
File.Move(addressFile + ".tmp", addressFile);
await app.WaitForShutdownAsync();

static async Task<string?> ReadOperationAsync(HttpContext context)
{
    context.Request.EnableBuffering();
    using var body = new MemoryStream();
    await context.Request.Body.CopyToAsync(body, context.RequestAborted);
    context.Request.Body.Position = 0;
    ReadOnlyMemory<byte> soap = body.ToArray();
    IReadOnlyList<MtomPart> parts = [];
    if (context.Request.ContentType is { } contentType && contentType.StartsWith("multipart/", StringComparison.OrdinalIgnoreCase))
    {
        parts = MtomMessageParser.ParseViews(soap, contentType);
        soap = parts.Single(part => part.ContentType.Contains("xop+xml", StringComparison.OrdinalIgnoreCase)).ContentMemory;
    }

    var request = CellStorageRequestParser.Parse(Encoding.UTF8.GetString(soap.Span));
    foreach (var item in request.Requests.SelectMany(file => file.SubRequests))
    {
        var attributes = item.SubRequestDataAttributes;
        if (attributes.GetValueOrDefault("CoauthRequestType") == "ExitCoauthoring")
            return "ExitCoauthoring";
        if (attributes.GetValueOrDefault("EditorsTableRequestType") == "LeaveEditingSession")
            return "LeaveEditingSession";
        if (item.Type != SubRequestType.Cell)
            continue;

        if (Guid.TryParse(attributes.GetValueOrDefault("PartitionID"), out var partition) &&
            partition == StoredDocument.EditorsTablePartitionId)
            return "QueryEditors";
        var binary = item.SubRequestDataBinary;
        if (attributes.TryGetValue("IncludeHref", out var href))
            binary = parts.Single(part => part.ContentId == Uri.UnescapeDataString(href[4..])).Content;
        if (binary is not null && FsshttpbCellRequest.Deserialize(new BinaryReaderEx(binary)).SubRequests
            .Any(subrequest => subrequest.Data is PutChangesSubRequestData))
            return "PutChanges";
    }
    return null;
}

static byte[] CreatePackage()
{
    using var stream = new MemoryStream();
    using (var docx = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
    {
        docx.AddMainDocumentPart().Document = new Document(new Body("""
            <w:body xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:p><w:ins w:id="7" w:author="Synthetic author"><w:r><w:t>Draft</w:t></w:r></w:ins></w:p>
              <w:sectPr/>
            </w:body>
            """));
    }
    return stream.ToArray();
}
