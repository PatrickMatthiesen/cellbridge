using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using CellBridge.FssHttp;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Xml;
using Microsoft.AspNetCore.Http;

namespace CellBridge.AspNetCore;

internal static class OfficeDocumentDiscovery
{
    private const int MaxRequestBytes = 16 * 1024;
    private const int MaxProperties = 64;
    private const int MaxXmlNodes = 128;
    private const int MaxXmlDepth = 8;
    private static readonly XNamespace Dav = "DAV:";
    private static readonly XNamespace CloudDocuments = "http://schemas.microsoft.com/clouddocuments";
    private static readonly XNamespace Replication = "http://schemas.microsoft.com/repl/";

    private static readonly XmlReaderSettings RequestReaderSettings = new()
    {
        DtdProcessing = DtdProcessing.Prohibit,
        XmlResolver = null,
        MaxCharactersInDocument = MaxRequestBytes,
        IgnoreComments = true,
        IgnoreProcessingInstructions = true,
    };

    private const string NotebookIndex = "/Open Notebook.onetoc2";

    internal static bool IsOneNoteFile(string path) => path.EndsWith(".one", StringComparison.OrdinalIgnoreCase) ||
        path.EndsWith(".onetoc2", StringComparison.OrdinalIgnoreCase);

    internal static async Task<IResult> NotebookHeadAsync(HttpContext context, CellBridgeDocumentService service,
        string path, CellBridgeActor actor)
    {
        context.Response.Headers.CacheControl = "private, no-store";
        var index = await ResolveAsync(service, path, actor, true, context.RequestAborted);
        if (index is null) return Results.NotFound();
        context.Response.ContentType = "text/html; charset=utf-8";
        context.Response.ContentLength = 0;
        return Results.Ok();
    }

    private static async Task<DocumentHead?> ResolveAsync(CellBridgeDocumentService service, string path,
        CellBridgeActor actor, bool folder, CancellationToken ct)
    {
        try
        {
            var head = await service.FindDocumentMetadataByPathKeyAsync(
                StorageIds.PathKey(folder ? path + NotebookIndex : path), actor, ct);
            return folder && (head?.Package.HostFileExtension != ".onetoc2" ||
                !head.Path.EndsWith(NotebookIndex, StringComparison.OrdinalIgnoreCase)) ? null : head;
        }
        catch (UnauthorizedAccessException) { return null; }
        catch (KeyNotFoundException) { return null; }
    }

    internal static async Task<IResult> PropFindAsync(HttpContext context, CellBridgeDocumentService service,
        string path, CellBridgeActor actor, bool allowNotebook, bool fileDiscovery)
    {
        context.Response.Headers.CacheControl = "private, no-store";

        var depth = context.Request.Headers["Depth"].ToString();
        bool includeSections = allowNotebook && depth == "1";
        if (path.EndsWith('/') || depth != "0" && !includeSections)
            return Results.BadRequest();

        IReadOnlyList<XName>? requested;
        try
        {
            requested = await ReadRequestedPropertiesAsync(context.Request, context.RequestAborted);
        }
        catch (InvalidDataException)
        {
            return Results.BadRequest();
        }
        catch (XmlException)
        {
            return Results.BadRequest();
        }

        // Resolve and authorize only after all request parsing awaits finish.
        bool folder = allowNotebook && context.Request.Path.Value!.EndsWith('/');
        var head = await ResolveAsync(service, path, actor, folder, context.RequestAborted);
        if (head is null && allowNotebook && !folder)
        {
            folder = true;
            head = await ResolveAsync(service, path, actor, folder, context.RequestAborted);
        }
        if (head is null) return Results.NotFound();
        if (!folder && !fileDiscovery) return Results.StatusCode(StatusCodes.Status405MethodNotAllowed);
        if (!folder && includeSections) return Results.BadRequest();

        var origin = CellBridgePublicOrigin.Resolve(context);
        if (origin is null) return Results.BadRequest();
        if (!string.IsNullOrEmpty(context.Request.PathBase.Value))
            origin = origin.TrimEnd('/') + context.Request.PathBase.ToUriComponent();
        var href = DocumentRequestResolver.CanonicalUrl(head, origin);
        if (folder) href = href[..(href.LastIndexOf('/') + 1)];
        context.Response.Headers["Public-Extension"] = "http://schemas.microsoft.com/repl-2";

        var responses = new XElement(Dav + "multistatus",
            PropertyResponse(href, folder ? NotebookProperties(head) : BuildProperties(head), requested));
        if (includeSections)
        {
            if (!await AddSectionsAsync(responses, head, actor, service, origin, requested, context.RequestAborted))
                return Results.StatusCode(StatusCodes.Status507InsufficientStorage);
            var current = await ResolveAsync(service, path, actor, true, context.RequestAborted);
            if (current is null || current.ResourceId != head.ResourceId ||
                current.LifecycleGeneration != head.LifecycleGeneration) return Results.NotFound();
        }

        var document = new XDocument(responses);
        context.Response.StatusCode = StatusCodes.Status207MultiStatus;
        context.Response.ContentType = "application/xml; charset=utf-8";
        await using var writer = XmlWriter.Create(context.Response.Body, new XmlWriterSettings
        {
            Async = true,
            Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
            OmitXmlDeclaration = true,
        });
        await document.WriteToAsync(writer, context.RequestAborted);
        await writer.FlushAsync();
        return Results.Empty;
    }

    // A cold open requests Depth: 1. Seek to the notebook's own prefix and
    // authorize each immediate section independently. Never traverse subfolders.
    private static async Task<bool> AddSectionsAsync(XElement responses, DocumentHead index, CellBridgeActor actor,
        CellBridgeDocumentService service, string origin, IReadOnlyList<XName>? requested, CancellationToken ct)
    {
        var prefix = index.PathKey[..(index.PathKey.LastIndexOf('/') + 1)];
        var after = new DocumentCatalogKey(prefix, Guid.Empty);
        int visited = 0, visible = 0;
        while (true)
        {
            var candidates = await service.Provider.Documents.ListAfterAsync(after, 64, ct);
            foreach (var candidate in candidates)
            {
                ct.ThrowIfCancellationRequested();
                if (!candidate.PathKey.StartsWith(prefix, StringComparison.Ordinal)) return true;
                if (++visited > 1024) return false;
                if (candidate.PathKey.AsSpan(prefix.Length).Contains('/') ||
                    candidate.ResourceId != index.ResourceId && candidate.Package.HostFileExtension != ".one") continue;
                DocumentHead current;
                try { current = await service.ReadAuthorizedMetadataAsync(candidate, actor, ct); }
                catch (UnauthorizedAccessException) { continue; }
                catch (KeyNotFoundException) { continue; }
                if (current.PathKey != candidate.PathKey || current.LifecycleGeneration != candidate.LifecycleGeneration ||
                    current.Package.HostFileExtension != candidate.Package.HostFileExtension) continue;
                if (++visible > 256) return false;
                responses.Add(PropertyResponse(DocumentRequestResolver.CanonicalUrl(current, origin),
                    BuildProperties(current), requested));
            }
            if (candidates.Count < 64) return true;
            after = new(candidates[^1].PathKey, candidates[^1].ResourceId);
        }
    }

    private static XElement PropertyResponse(string href, Dictionary<XName, XElement> supported, IReadOnlyList<XName>? requested)
    {
        var names = requested is null ? supported.Keys.ToArray() : requested.Distinct().ToArray();
        var found = names.Where(supported.ContainsKey).Select(name => supported[name]).ToArray();
        var missing = names.Where(name => !supported.ContainsKey(name)).Select(name => new XElement(name)).ToArray();

        var response = new XElement(Dav + "response",
            new XElement(Dav + "href", href));
        if (found.Length > 0)
            response.Add(new XElement(Dav + "propstat",
                new XElement(Dav + "prop", found),
                new XElement(Dav + "status", "HTTP/1.1 200 OK")));
        if (missing.Length > 0)
            response.Add(new XElement(Dav + "propstat",
                new XElement(Dav + "prop", missing),
                new XElement(Dav + "status", "HTTP/1.1 404 Not Found")));

        return response;
    }

    private static async Task<IReadOnlyList<XName>?> ReadRequestedPropertiesAsync(HttpRequest request,
        CancellationToken cancellationToken)
    {
        if (request.ContentLength is > MaxRequestBytes) throw new InvalidDataException("PROPFIND body is too large.");
        using var buffer = new MemoryStream();
        var chunk = new byte[4096];
        while (true)
        {
            var read = await request.Body.ReadAsync(chunk, cancellationToken);
            if (read == 0) break;
            if (buffer.Length + read > MaxRequestBytes) throw new InvalidDataException("PROPFIND body is too large.");
            buffer.Write(chunk, 0, read);
        }
        if (buffer.Length == 0) throw new InvalidDataException("PROPFIND body is required.");
        buffer.Position = 0;

        using var reader = XmlReader.Create(buffer, RequestReaderSettings);
        var nodeCount = 0;
        using var checkedReader = new CheckedXmlReader(reader, node =>
        {
            if (++nodeCount > MaxXmlNodes || node.Depth > MaxXmlDepth)
                throw new InvalidDataException("PROPFIND XML exceeds the supported structure limits.");
        });
        var xml = XDocument.Load(checkedReader, LoadOptions.None);
        var root = xml.Root;
        if (root?.Name != Dav + "propfind" || root.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
            root.Elements().Count() != 1)
            throw new InvalidDataException("Expected one DAV propfind selector.");

        var selector = root.Elements().Single();
        if (selector.Name == Dav + "allprop")
        {
            if (selector.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
                selector.HasElements || !string.IsNullOrWhiteSpace(selector.Value))
                throw new InvalidDataException("DAV allprop must be empty.");
            return null;
        }

        if (selector.Name != Dav + "prop" || selector.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
            selector.Elements().Count() is 0 or > MaxProperties || selector.Elements().Any(element =>
                element.HasElements || !string.IsNullOrWhiteSpace(element.Value) ||
                element.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration)))
            throw new InvalidDataException("Only a bounded DAV prop selector is supported.");
        return selector.Elements().Select(element => element.Name).ToArray();
    }

    private static Dictionary<XName, XElement> NotebookProperties(DocumentHead index) => new()
    {
        [Dav + "displayname"] = new(Dav + "displayname", Path.GetFileName(index.Path[..^NotebookIndex.Length])),
        [Dav + "getcontentlength"] = new(Dav + "getcontentlength", "0"),
        [Dav + "getcontenttype"] = new(Dav + "getcontenttype", "application/octet-stream"),
        [Dav + "resourcetype"] = new(Dav + "resourcetype", new XElement(Dav + "collection")),
        [Dav + "iscollection"] = new(Dav + "iscollection", "1"),
        [Dav + "isfolder"] = new(Dav + "isfolder", "t"),
        [Dav + "ishidden"] = new(Dav + "ishidden", "0"),
    };

    private static Dictionary<XName, XElement> BuildProperties(DocumentHead head)
    {
        var properties = new Dictionary<XName, XElement>
        {
            [Dav + "displayname"] = new(Dav + "displayname", Path.GetFileName(head.Path)),
            [Dav + "getcontentlength"] = new(Dav + "getcontentlength", head.Package.Length.ToString(CultureInfo.InvariantCulture)),
            [Dav + "getetag"] = new(Dav + "getetag", head.Etag),
            [Dav + "getlastmodified"] = new(Dav + "getlastmodified", head.ModifiedUtc.ToUniversalTime().ToString("R", CultureInfo.InvariantCulture)),
            [Dav + "creationdate"] = new(Dav + "creationdate", head.CreatedUtc.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture)),
            [Dav + "resourcetype"] = new(Dav + "resourcetype"),
            [Dav + "ResourceId"] = new(Dav + "ResourceId", $"{{{head.ResourceId:D}}}"),
            [CloudDocuments + "resourceId"] = new(CloudDocuments + "resourceId", $"{{{head.ResourceId:D}}}"),
            [Replication + "repl-uid"] = new(Replication + "repl-uid", $"rid:{{{head.ResourceId:D}}}"),
            [Replication + "resourcetag"] = new(Replication + "resourcetag",
                $"rt:{head.ResourceId:D}@{head.ContentVersion.ToString("D11", CultureInfo.InvariantCulture)}"),
        };
        // A stored online graph and its exported standalone file have different
        // lengths. HEAD returns the export size without projecting every section
        // while walking a notebook directory.
        if (head.Package.IsOneNoteOnline) properties.Remove(Dav + "getcontentlength");
        var contentType = OfficeDocumentFormat.ForPath(head.Path)?.MediaType;
        if (head.Package.HostFileExtension is ".one" or ".onetoc2") contentType = "application/octet-stream";
        if (contentType is not null) properties[Dav + "getcontenttype"] = new(Dav + "getcontenttype", contentType);
        return properties;
    }
}
