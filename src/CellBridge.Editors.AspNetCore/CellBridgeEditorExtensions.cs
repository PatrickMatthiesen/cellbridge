using System.Buffers;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Encodings.Web;
using CellBridge.AspNetCore;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Routing;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.DependencyInjection.Extensions;
using Microsoft.Extensions.Hosting;

namespace CellBridge.Editors.AspNetCore;

public sealed class CellBridgeEditorOptions
{
    public bool EnableWord { get; set; } = true;
    public bool EnableWorkbook { get; set; } = true;
    public bool EnableSlides { get; set; } = true;
    public string LibraryPath { get; set; } = "/";
}

public static partial class CellBridgeEditorExtensions
{
    private const string ResourcePrefix = "CellBridge.Editors.Assets.";
    private const string AssetPath = "/_cellbridge/editors";
    private const string JavaScript = "text/javascript; charset=utf-8";
    private const string Css = "text/css; charset=utf-8";
    private const string Text = "text/plain; charset=utf-8";
    private static readonly string AssetVersion = ComputeAssetVersion();

    public static IServiceCollection AddCellBridgeEditors(this IServiceCollection services)
    {
        services.TryAddSingleton(services => new BrowserPresenceRegistry(services.GetService<TimeProvider>() ?? TimeProvider.System));
        services.TryAddSingleton(services => new BrowserImageCache(
            services.GetRequiredService<IHostApplicationLifetime>().ApplicationStopping,
            services.GetService<TimeProvider>() ?? TimeProvider.System));
        services.TryAddSingleton(_ => new BrowserFormula.CalculationCache());
        return services.AddAntiforgery();
    }

    public static IEndpointRouteBuilder MapCellBridgeEditors(this IEndpointRouteBuilder app,
        Action<CellBridgeEditorOptions>? configure = null)
    {
        ArgumentNullException.ThrowIfNull(app);
        var options = new CellBridgeEditorOptions();
        configure?.Invoke(options);
        var libraryPath = ValidateLibraryPath(options.LibraryPath);
        if (!options.EnableWord && !options.EnableWorkbook && !options.EnableSlides) return app;
        var discussions = app.ServiceProvider.GetService<IEditorDiscussionStore>() is not null;

        var assets = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["cellbridge-icon.png"] = "image/png",
            ["editor.js"] = JavaScript,
            ["editor.css"] = Css,
        };
        if (options.EnableWord)
        {
            MapPage(app, "word", "Word.html", libraryPath, discussions);
            assets["word.css"] = Css;
            assets["word.js"] = JavaScript;
            assets["word-engine.js"] = JavaScript;
            assets["word-engine.LICENSE.txt"] = Text;
        }
        if (options.EnableWorkbook)
        {
            MapPage(app, "workbooks", "Workbook.html", libraryPath, discussions);
            assets["workbook.css"] = Css;
            assets["workbook.js"] = JavaScript;
            assets["workbook-client.js"] = JavaScript;
            assets["workbook-client.d.ts"] = Text;
        }
        if (options.EnableSlides)
        {
            MapPage(app, "slides", "Slides.html", libraryPath, discussions);
            assets["slides.css"] = Css;
            assets["slides.js"] = JavaScript;
        }

        app.MapBrowserDocuments(options.EnableWord, options.EnableWorkbook, options.EnableSlides);
        if (discussions) app.MapBrowserDiscussions(options);
        app.MapGet(AssetPath + "/{version}/{file}", (HttpContext context, string version, string file) =>
        {
            if (version != AssetVersion || !assets.TryGetValue(file, out var contentType) ||
                OpenResource(file) is not { } stream)
                return Results.NotFound();

            context.Response.Headers.CacheControl = "public, max-age=31536000, immutable";
            return Results.Stream(stream, contentType);
        });
        return app;
    }

    private static void MapPage(IEndpointRouteBuilder app, string section, string file, PathString libraryPath, bool discussions)
    {
        using var stream = OpenResource(file) ?? throw new InvalidOperationException($"Missing editor template {file}.");
        using var reader = new StreamReader(stream);
        var template = new PageTemplate(reader.ReadToEnd());
        app.MapGet($"/{section}/{{id:guid}}", (HttpContext context, Guid id) =>
        {
            var request = context.Request;
            // Routing matched /{section}/{id}. The preceding segments belong to the host's route group.
            var pagePath = request.Path.Value!.TrimEnd('/');
            var idSeparator = pagePath.LastIndexOf('/');
            var groupEnd = pagePath.LastIndexOf('/', idSeparator - 1);
            var routeBase = request.PathBase.Add(new PathString(pagePath[..groupEnd]));
            var assetUrl = routeBase.Add(new PathString($"{AssetPath}/{AssetVersion}")).ToUriComponent();
            var apiUrl = routeBase.Add(new PathString($"/api/{section}/{id:D}")).ToUriComponent();
            var discussionUrl = discussions ? apiUrl + "/discussions" : "";
            // A historical page must never fall back to the writable endpoint.
            if (request.Query.TryGetValue("revision", out var revisions))
            {
                if (revisions.Count != 1 ||
                    !ulong.TryParse(revisions[0], NumberStyles.None, CultureInfo.InvariantCulture, out var revision) || revision == 0)
                    return Results.BadRequest("Invalid document version.");
                apiUrl += "/versions/" + revision.ToString(CultureInfo.InvariantCulture);
                discussionUrl = "";
            }
            var libraryUrl = request.PathBase.Add(libraryPath).ToUriComponent();
            if (assetUrl.StartsWith("//", StringComparison.Ordinal) || libraryUrl.StartsWith("//", StringComparison.Ordinal))
                return Results.BadRequest();

            var returnUrls = request.Query["returnUrl"];
            if (returnUrls.Count == 1 && returnUrls[0] is { } returnUrl && IsSafeLocalUrl(returnUrl))
                libraryUrl = returnUrl;

            // Share appearance preferences across editors without putting the account name in the page or storage keys.
            var subject = CellBridgeActor.FromPrincipal(context.User)?.Identity.Subject;
            var editorUser = subject is null ? "" :
                Convert.ToHexStringLower(SHA256.HashData(Encoding.UTF8.GetBytes($"{routeBase}\0{subject}")));
            return template.Render(id, editorUser, assetUrl, apiUrl, libraryUrl, discussionUrl);
        }).RequireAuthorization();
    }

    private sealed class PageTemplate
    {
        private readonly byte[][] literals;
        private readonly int[] slots;
        private readonly int literalLength;

        public PageTemplate(string html)
        {
            var parts = html.Split(["{{", "}}"], StringSplitOptions.None);
            literals = new byte[parts.Length / 2 + 1][];
            slots = new int[parts.Length / 2];
            for (var index = 0; index < literals.Length; index++)
            {
                literals[index] = Encoding.UTF8.GetBytes(parts[index * 2]);
                literalLength += literals[index].Length;
                if (index < slots.Length)
                    slots[index] = parts[index * 2 + 1] switch
                    {
                        "documentId" => 0,
                        "editorUser" => 1,
                        "assets" => 2,
                        "apiUrl" => 3,
                        "libraryUrl" => 4,
                        "discussionUrl" => 5,
                        var name => throw new InvalidOperationException($"Unknown editor template field {name}."),
                    };
            }
        }

        public IResult Render(Guid id, string editorUser, string assets, string apiUrl, string libraryUrl, string discussionUrl)
        {
            static byte[] Attribute(string value) => Encoding.UTF8.GetBytes(HtmlEncoder.Default.Encode(value));
            return new PageResult(this, [Attribute(id.ToString("D")), Attribute(editorUser),
                Attribute(assets), Attribute(apiUrl), Attribute(libraryUrl), Attribute(discussionUrl)]);
        }

        private sealed class PageResult(PageTemplate template, byte[][] values) : IResult
        {
            public async Task ExecuteAsync(HttpContext context)
            {
                var response = context.Response;
                response.Headers.CacheControl = "private, no-store";
                response.ContentType = "text/html; charset=utf-8";
                var length = template.literalLength;
                foreach (var slot in template.slots) length += values[slot].Length;
                response.ContentLength = length;
                var writer = response.BodyWriter;
                for (var index = 0; index < template.slots.Length; index++)
                {
                    writer.Write(template.literals[index]);
                    writer.Write(values[template.slots[index]]);
                }
                writer.Write(template.literals[^1]);
                await writer.FlushAsync(context.RequestAborted);
            }
        }
    }

    private static string ComputeAssetVersion()
    {
        // Hash the sorted manifest once. Each entry is a NUL-terminated name
        // followed by a fixed-length digest, independent of assembly metadata.
        var assembly = typeof(CellBridgeEditorExtensions).Assembly;
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        foreach (var name in assembly.GetManifestResourceNames()
            .Where(name => name.StartsWith(ResourcePrefix, StringComparison.Ordinal)).Order(StringComparer.Ordinal))
        {
            using var stream = assembly.GetManifestResourceStream(name)!;
            hash.AppendData(Encoding.UTF8.GetBytes(name[ResourcePrefix.Length..]));
            hash.AppendData([0]);
            hash.AppendData(SHA256.HashData(stream));
        }
        return Convert.ToHexStringLower(hash.GetHashAndReset());
    }

    private static Stream? OpenResource(string name) =>
        typeof(CellBridgeEditorExtensions).Assembly.GetManifestResourceStream(ResourcePrefix + name);

    private static PathString ValidateLibraryPath(string? path)
    {
        if (path is null || !IsSafeLocalUrl(path) || path.IndexOfAny(['?', '#']) >= 0 ||
            Uri.UnescapeDataString(path).Split('/').Any(segment => segment is "." or ".."))
            throw new ArgumentException("LibraryPath must be a local path starting with '/'.", nameof(CellBridgeEditorOptions.LibraryPath));

        return new PathString(path);
    }

    private static bool IsSafeLocalUrl(string url)
    {
        if (!url.StartsWith('/') || url.Contains("//", StringComparison.Ordinal) || url.Contains('\\') || url.Any(char.IsControl))
            return false;

        var pathEnd = url.IndexOfAny(['?', '#']);
        var path = Uri.UnescapeDataString(pathEnd < 0 ? url : url[..pathEnd]);
        return !path.Contains("//", StringComparison.Ordinal) && !path.Contains('\\') && !path.Any(char.IsControl);
    }
}
