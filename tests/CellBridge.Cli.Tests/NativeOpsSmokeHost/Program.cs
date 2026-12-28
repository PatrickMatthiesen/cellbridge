using System.IO.Compression;
using System.Net;
using System.Security.Claims;
using System.Security.Cryptography.X509Certificates;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Editors.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using Microsoft.AspNetCore.Authentication.Cookies;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Identity;
using Microsoft.AspNetCore.RateLimiting;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.Logging.Console;

if (args is not [var certificatePath, var privateKeyPath])
    throw new ArgumentException("Supply the loopback TLS certificate and private key paths.");
var password = Environment.GetEnvironmentVariable("SMOKE_FIXTURE_PASSWORD")
    ?? throw new InvalidOperationException("Supply the synthetic accounts' password.");

using var certificate = X509Certificate2.CreateFromPemFile(certificatePath, privateKeyPath);
var builder = WebApplication.CreateBuilder();
builder.Configuration.Sources.Clear();
builder.Configuration.AddInMemoryCollection(new Dictionary<string, string?> { ["AllowedHosts"] = "127.0.0.1" });
builder.Logging.ClearProviders();
builder.Logging.AddSimpleConsole();
builder.Services.Configure<ConsoleLoggerOptions>(options => options.LogToStandardErrorThreshold = LogLevel.Trace);
builder.Logging.SetMinimumLevel(LogLevel.Warning);
builder.WebHost.ConfigureKestrel(options => options.Listen(IPAddress.Loopback, 0, listen => listen.UseHttps(certificate)));

// Reuse WebDemo's login routes with disposable Identity users and cookies.
builder.Services.AddDbContext<AuthenticationDatabase>(options => options.UseInMemoryDatabase("smoke-accounts"));
builder.Services.AddIdentityCore<CellBridgeUser>()
    .AddEntityFrameworkStores<AuthenticationDatabase>()
    .AddSignInManager()
    .AddClaimsPrincipalFactory<SmokeClaimsFactory>();
builder.Services.AddAuthentication(IdentityConstants.ApplicationScheme).AddIdentityCookies();
builder.Services.Configure<CookieAuthenticationOptions>(IdentityConstants.ApplicationScheme, options =>
{
    options.LoginPath = "/auth/login";
    options.Cookie.SecurePolicy = CookieSecurePolicy.Always;
    options.Events.OnRedirectToLogin = context =>
    {
        context.Response.StatusCode = StatusCodes.Status401Unauthorized;
        return Task.CompletedTask;
    };
});
builder.Services.AddDataProtection().UseEphemeralDataProtectionProvider();
builder.Services.AddAntiforgery(options =>
{
    options.HeaderName = AuthenticationServices.AntiforgeryHeader;
    options.Cookie.SecurePolicy = CookieSecurePolicy.Always;
});
builder.Services.AddRateLimiter(options => options.AddFixedWindowLimiter(AuthenticationServices.LoginRateLimitPolicy,
    limiter =>
    {
        limiter.PermitLimit = 100;
        limiter.Window = TimeSpan.FromMinutes(1);
    }));
builder.Services.AddRequestTimeouts();
var content = new InMemoryContentStore();
builder.Services.AddCellBridge(new(new InMemoryDocumentRepository(content), content), requireDurability: false,
    configure: options => options.EnableOfficeRealTime = false);
builder.Services.AddCellBridgeEditors();

await using var app = builder.Build();
app.UseRouting();
app.UseAuthentication();
app.UseAuthorization();
app.UseRateLimiter();
app.UseRequestTimeouts();
app.UseAntiforgery();
app.MapCellBridgeAuthentication();
app.MapCellBridge();
app.MapCellBridgeEditors();
app.MapGroup("/smoke-editor").MapCellBridgeEditors();

CellBridgeUser owner;
CellBridgeUser reader;
using (var scope = app.Services.CreateScope())
{
    var users = scope.ServiceProvider.GetRequiredService<UserManager<CellBridgeUser>>();
    owner = await CreateUser("smoke-writer", canCreate: true);
    reader = await CreateUser("smoke-reader", canCreate: false);

    async Task<CellBridgeUser> CreateUser(string login, bool canCreate)
    {
        var user = new CellBridgeUser { UserName = login, DisplayName = login, CanCreate = canCreate };
        var created = await users.CreateAsync(user, password);
        if (!created.Succeeded)
            throw new InvalidOperationException(string.Join("; ", created.Errors.Select(error => error.Description)));
        return user;
    }
}

var documents = app.Services.GetRequiredService<CellBridgeDocumentService>();
var fixtures = new Dictionary<string, object>();
foreach (string backend in new[] { "native", "office" })
{
    await SeedAsync($"{backend}.xlsx", OfficeDocumentTemplates.CreateExcelWorkbook());
    await SeedAsync($"{backend}.pptx", CreatePresentation());
}
// Exercise an extension mismatch after a valid upload, as a user can do by renaming a file.
await SeedAsync("workbook.xlsx", OfficeDocumentTemplates.CreateExcelWorkbook(), renameTo: "workbook-as-presentation.pptx");
await SeedAsync("malformed-presentation.pptx", CreateMalformedPresentation());

async Task SeedAsync(string name, byte[] package, string? renameTo = null)
{
    var path = "/shared/" + name;
    var actor = new CellBridgeActor(Identity(owner), CanCreate: true);
    var head = await documents.CreateAsync(path, package, actor)
        ?? throw new InvalidOperationException($"Could not seed {path}.");
    if (renameTo is not null)
        head = await documents.RenameDocumentAsync(head.ResourceId, renameTo, actor);
    var grant = await documents.SetRecipientGrantAsync(head.ResourceId, head.LifecycleGeneration,
        head.AuthorityGeneration, actor, Identity(reader), DocumentAccess.Read);
    if (grant != DocumentSharingUpdateStatus.Applied)
        throw new InvalidOperationException($"Could not give the smoke reader access to {path}: {grant}.");
    fixtures.Add(renameTo ?? name, new { id = head.ResourceId, path = head.Path });
}

await app.StartAsync();
Console.WriteLine(JsonSerializer.Serialize(new { origin = app.Urls.Single(), fixtures }));
await app.WaitForShutdownAsync();

static SubjectIdentity Identity(CellBridgeUser user) => new(user.Subject, user.UserName!, user.DisplayName);

static byte[] CreateMalformedPresentation()
{
    using var stream = new MemoryStream();
    stream.Write(OfficeDocumentTemplates.CreatePowerPointPresentation());
    using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
    {
        // Keep the main part valid at upload. Both CLI backends must read
        // the presentation relationships when they enumerate the slides.
        const string part = "ppt/_rels/presentation.xml.rels";
        zip.GetEntry(part)!.Delete();
        using var output = zip.CreateEntry(part).Open();
        output.Write("<Relationships"u8);
    }
    return stream.ToArray();
}

static byte[] CreatePresentation()
{
    using var stream = new MemoryStream();
    stream.Write(OfficeDocumentTemplates.CreatePowerPointPresentation());
    stream.Position = 0;
    using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
    {
        const string part = "ppt/slides/slide1.xml";
        var entry = zip.GetEntry(part)!;
        XDocument slide;
        using (var input = entry.Open()) slide = XDocument.Load(input);
        XNamespace presentation = "http://schemas.openxmlformats.org/presentationml/2006/main";
        slide.Descendants(presentation + "spTree").Single().Add(XElement.Parse("""
            <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:nvSpPr><p:cNvPr id="2" name="Smoke title"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
              <p:spPr/>
              <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Seed title</a:t></a:r></a:p></p:txBody>
            </p:sp>
            """));
        entry.Delete();
        using var output = zip.CreateEntry(part).Open();
        slide.Save(output);
    }
    return stream.ToArray();
}

sealed class SmokeClaimsFactory(UserManager<CellBridgeUser> users,
    Microsoft.Extensions.Options.IOptions<IdentityOptions> options) : UserClaimsPrincipalFactory<CellBridgeUser>(users, options)
{
    protected override async Task<ClaimsIdentity> GenerateClaimsAsync(CellBridgeUser user)
    {
        var claims = await base.GenerateClaimsAsync(user);
        claims.AddClaim(new(CellBridgeActor.SubjectClaim, user.Subject));
        claims.AddClaim(new(CellBridgeActor.DisplayNameClaim, user.DisplayName));
        if (user.CanCreate) claims.AddClaim(new(CellBridgeActor.CreateClaim, "true"));
        return claims;
    }
}
