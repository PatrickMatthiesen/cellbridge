using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Hosting;

var builder = DistributedApplication.CreateBuilder(args);
var isTesting = builder.Environment.IsEnvironment("Testing");
// Disposable test hosts must not load the operator's credentials or demo routing.
if (!isTesting)
    builder.Configuration.AddJsonFile(Path.Combine(builder.AppHostDirectory, "apphost.settings.json"), optional: true)
        .AddUserSecrets<Program>();
builder.Configuration.AddEnvironmentVariables();

var repositoryDirectory = Path.GetFullPath(Path.Combine(builder.AppHostDirectory, "../.."));
var temporaryDirectory = Path.GetFullPath(
    builder.Configuration["Parameters:TemporaryDirectory"] ?? "artifacts/tmp", repositoryDirectory);
if (OperatingSystem.IsWindows()) Directory.CreateDirectory(temporaryDirectory);
else Directory.CreateDirectory(temporaryDirectory,
    UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute);

// Keep the existing development database when changing AppHost project paths.
// Concurrent checkouts can select their own volume; tests remove this mount.
var postgres = builder.AddPostgres("storage")
    .WithImageTag("18.7")
    .WithDataVolume(builder.Configuration["Parameters:StorageVolume"] ?? "cellbridge-storage-data");
var database = postgres.AddDatabase("cellbridge");
var initialization = builder.AddDotnetProject("storage-init", "../../tools/CellBridge.Storage.Setup/CellBridge.Storage.Setup.csproj")
    .WithEnvironment("TMPDIR", temporaryDirectory)
    .WithEnvironment("TMP", temporaryDirectory)
    .WithEnvironment("TEMP", temporaryDirectory)
    .WithReference(database)
    .WaitFor(database);

// Identity and document storage use separate pools against the same local server.
// Leave connections for setup, health checks and other clients when both pools fill.
builder.Configuration["Parameters:WebDemoPostgreSqlPoolSize"] ??= "24";
var poolSize = builder.Configuration.GetValue<int>("Parameters:WebDemoPostgreSqlPoolSize");
ArgumentOutOfRangeException.ThrowIfNegativeOrZero(poolSize);
var webdemo = builder.AddDotnetProject("webdemo", "../CellBridge.WebDemo/CellBridge.WebDemo.csproj",
        options => options.ExcludeLaunchProfile = true)
    .WithHttpEndpoint(port: builder.Configuration.GetValue<int?>("Parameters:WebDemoHttpPort"))
    .WithHttpsEndpoint()
    .WithEnvironment("ASPNETCORE_ENVIRONMENT", "Development")
    .WithReference(database)
    .WithEnvironment("ConnectionStrings__cellbridge", ReferenceExpression.Create(
        $"{database.Resource.ConnectionStringExpression};Maximum Pool Size={poolSize.ToString(System.Globalization.CultureInfo.InvariantCulture)}"))
    .WithEnvironment("Storage__Provider", "PostgreSql")
    .WithEnvironment("TMPDIR", temporaryDirectory)
    .WithEnvironment("TMP", temporaryDirectory)
    .WithEnvironment("TEMP", temporaryDirectory)
    .WaitForCompletion(initialization)
    .WithHttpHealthCheck("/health", endpointName: "http")
    .WithExternalHttpEndpoints();

// A remote Office client may require a different externally supplied origin.
// Local runs use the allocated endpoint without constructing a URL or port.
webdemo.WithEnvironment(context =>
    context.EnvironmentVariables["Authentication__PublicOrigin"] =
        builder.Configuration["Parameters:PublicOrigin"] is { Length: > 0 } origin
            ? origin : webdemo.GetEndpoint("https"));
webdemo.WithEnvironment("Authentication__ApplicationName", builder.AddParameter("ApplicationName",
    () => builder.Configuration["Parameters:ApplicationName"] ?? "CellBridge"));
// Optional Entra configuration stays in operator settings or environment, not source.
if (!isTesting)
{
    if (builder.Configuration["Parameters:EnablePasswordLogin"] is { Length: > 0 } passwordLogin)
        webdemo.WithEnvironment("Authentication__EnablePasswordLogin", passwordLogin);
    foreach (var setting in new[] { "Enabled", "TenantId", "ClientId", "DiscoverAccountTypes" })
        if (builder.Configuration["Parameters:Entra:" + setting] is { Length: > 0 } value)
            webdemo.WithEnvironment("Authentication__Entra__" + setting, value);
    if (builder.Configuration["Parameters:Entra:Enabled"]?.Equals("true", StringComparison.OrdinalIgnoreCase) == true)
    {
        var clientSecret = builder.AddParameter("EntraClientSecret", secret: true);
        webdemo.WithEnvironment("Authentication__Entra__ClientSecret", clientSecret);
    }

    var mcp = builder.Configuration.GetSection("Parameters:Mcp");
    foreach (var setting in new[] { "ClientId", "AuthorizationServer", "RequiredScope" })
        if (mcp[setting] is { } value)
            webdemo.WithEnvironment("Mcp__" + setting, value);
    foreach (var scope in mcp.GetSection("ScopesSupported").GetChildren())
        if (scope.Value is { } value)
            webdemo.WithEnvironment("Mcp__ScopesSupported__" + scope.Key, value);
}
if (builder.Configuration["Parameters:PublicOrigin"] is { Length: > 0 } protocolOrigin)
    webdemo.WithEnvironment("Protocol__PublicOrigin", protocolOrigin);
webdemo.WithEnvironment("Protocol__CaptureDirectory", builder.Configuration["Parameters:WireCaptureDirectory"] ?? "");
if (builder.Configuration["Parameters:MaxCaptureBytes"] is { Length: > 0 } captureBytes)
    webdemo.WithEnvironment("Protocol__MaxCaptureBytes", captureBytes);
webdemo.WithEnvironment("Protocol__EnableOfficeRealTime", builder.Configuration["Parameters:EnableOfficeRealTime"] ?? "true");
webdemo.WithEnvironment("Protocol__EnableOfficeCollaboration",
    builder.Configuration["Parameters:EnableOfficeCollaboration"] ?? "true");
webdemo.WithEnvironment("Protocol__EnableWordCollaboration",
    builder.Configuration["Parameters:EnableWordCollaboration"] ?? "false");
webdemo.WithEnvironment("Protocol__EnableOneNoteDiscovery", builder.Configuration["Parameters:EnableOneNoteDiscovery"] ?? "false");
webdemo.WithEnvironment("Protocol__ConcealUnauthorizedDownloads", builder.Configuration["Parameters:ConcealUnauthorizedDownloads"] ?? "true");
if (builder.Configuration["Parameters:DocumentLibraryId"] is { Length: > 0 } libraryId)
    webdemo.WithEnvironment("Protocol__DocumentLibraryId", libraryId);

// Capture is available on demand and keeps mitmproxy's direct TLS listener.
// Python is required by mitmproxy, rather than used to own .NET app lifecycles.
var captureDirectory = Path.GetFullPath(Path.Combine(builder.AppHostDirectory, "../../tools/capture"));
var captureUpstream = builder.AddParameter("CaptureUpstream",
    () => builder.Configuration["Parameters:CaptureUpstream"] ?? "http://sharepoint.example.test:42292");
var captureOutput = builder.AddParameter("CaptureOutput",
    () => builder.Configuration["Parameters:CaptureOutput"] ?? Path.Combine(captureDirectory, "captures"));
var captureUpstreamCa = builder.Configuration["Parameters:CaptureUpstreamCa"];
#pragma warning disable ASPIRECERTIFICATES001
builder.AddPythonApp("sharepoint", captureDirectory, "run.py")
    .WithPip()
    .WithExplicitStart()
    .WithEnvironment("CAPTURE_REVERSE_UPSTREAM", captureUpstream)
    .WithEnvironment("CAPTURE_OUTPUT_ROOT", captureOutput)
    .WithEnvironment(context =>
    {
        if (!string.IsNullOrWhiteSpace(captureUpstreamCa))
            context.EnvironmentVariables["CAPTURE_UPSTREAM_CA"] = captureUpstreamCa;
    })
    .WithHttpsEndpoint(name: "https", env: "CAPTURE_PORT", isProxied: false)
    .WithEndpoint("https", endpoint => endpoint.TargetHost = "sharepoint.dev.localhost")
    .WithHttpsDeveloperCertificate()
    .WithHttpsCertificateConfiguration(context =>
    {
        context.EnvironmentVariables["CAPTURE_TLS_CERT"] = context.CertificatePath;
        context.EnvironmentVariables["CAPTURE_TLS_KEY"] = context.KeyPath;
        return Task.CompletedTask;
    });
#pragma warning restore ASPIRECERTIFICATES001

builder.Build().Run();
