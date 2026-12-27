using CellBridge.AspNetCore;

namespace CellBridge.Editors.AspNetCore;

public static partial class CellBridgeEditorExtensions
{
    private const string NotesAssetPath = "/_cellbridge/notes";

    /// <summary>Maps the opt-in browser editor for UTF-8 Markdown and plain-text notes.</summary>
    /// <remarks>
    /// Register antiforgery with AddAntiforgery or AddCellBridgeEditors before mapping the routes.
    /// Register an editor discussion store to enable discussions.
    /// </remarks>
    /// <param name="app">The application or route group that exposes Notes.</param>
    /// <param name="libraryPath">The library path relative to the application root.</param>
    /// <param name="enableChangeFeed">Poll document changes. Map the change feed on the same application or route group.</param>
    public static IEndpointRouteBuilder MapCellBridgeNotes(this IEndpointRouteBuilder app, string libraryPath = "/",
        bool enableChangeFeed = false)
    {
        ArgumentNullException.ThrowIfNull(app);
        var library = ValidateLibraryPath(libraryPath);
        var discussions = app.ServiceProvider.GetService<IEditorDiscussionStore>() is not null;
        using var stream = OpenResource("Notes.html") ?? throw new InvalidOperationException("Missing Notes template.");
        using var reader = new StreamReader(stream);
        var template = new PageTemplate(reader.ReadToEnd().Replace("{{enableChangeFeed}}",
            enableChangeFeed ? "true" : "false", StringComparison.Ordinal));

        app.MapGet("/notes/{id:guid}", (HttpContext context, Guid id, CellBridgeDocumentService documents) =>
            BrowserNoteEndpoints.RunAsync(context, id, async actor =>
            {
                var head = await BrowserNoteEndpoints.ReadHeadAsync(documents, id, actor, context.RequestAborted);
                if (BrowserNoteEndpoints.CheckFormat(head) is { } error) return error;

                var request = context.Request;
                var pagePath = request.Path.Value!.TrimEnd('/');
                var groupEnd = pagePath.LastIndexOf('/', pagePath.LastIndexOf('/') - 1);
                var routeBase = request.PathBase.Add(new PathString(pagePath[..groupEnd]));
                var assetUrl = routeBase.Add(new PathString($"{NotesAssetPath}/{AssetVersion}")).ToUriComponent();
                var apiUrl = routeBase.Add(new PathString($"/api/notes/{id:D}")).ToUriComponent();
                var libraryUrl = request.PathBase.Add(library).ToUriComponent();
                if (!IsSafeLocalUrl(assetUrl) || !IsSafeLocalUrl(libraryUrl)) return Results.BadRequest();

                var returnUrls = request.Query["returnUrl"];
                if (returnUrls.Count == 1 && returnUrls[0] is { } returnUrl && IsSafeLocalUrl(returnUrl))
                    libraryUrl = returnUrl;

                context.Response.Headers.ContentSecurityPolicy =
                    "default-src 'none'; script-src 'self'; style-src 'self'; connect-src 'self'; " +
                    "base-uri 'none'; form-action 'none'; frame-ancestors 'self'";
                context.Response.Headers["Referrer-Policy"] = "no-referrer";
                return template.Render(id, "", assetUrl, apiUrl, libraryUrl, discussions ? apiUrl + "/discussions" : "");
            })).RequireAuthorization();

        app.MapGet(NotesAssetPath + "/{version}/{file}", (HttpContext context, string version, string file) =>
        {
            var contentType = file switch
            {
                "notes.js" => JavaScript,
                "notes.css" => Css,
                "notes.LICENSE.txt" => Text,
                _ => null,
            };
            if (version != AssetVersion || contentType is null || OpenResource(file) is not { } asset)
                return Results.NotFound();

            context.Response.Headers.CacheControl = "public, max-age=31536000, immutable";
            context.Response.Headers.XContentTypeOptions = "nosniff";
            return Results.Stream(asset, contentType);
        });

        BrowserNoteEndpoints.Map(app.MapGroup("/api/notes/{id:guid}").RequireAuthorization(), discussions);
        if (discussions) app.MapBrowserDiscussion("notes", ".txt");
        return app;
    }
}
