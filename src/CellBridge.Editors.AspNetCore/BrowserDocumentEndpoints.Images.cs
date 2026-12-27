using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using CellBridge.AspNetCore;
using CellBridge.Client;
using CellBridge.Client.Word;
using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.Caching.Memory;
using Microsoft.Net.Http.Headers;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserDocumentEndpoints
{
    private const string ImageDigestHeader = "X-CellBridge-Image-Digest";

    private static readonly MemoryCache ImageCache = new(new MemoryCacheOptions { SizeLimit = 32 * 1024 * 1024 });
    private static readonly Dictionary<(CellBridgeDocumentService, DocumentPackage, string), ImageLoad> ImageLoads = [];

    private static void MapImages(RouteGroupBuilder routes, string pattern, DocumentFormat format,
        Func<Stream, IEnumerable<BrowserImage>> read)
    {
        routes.MapGet(pattern + "/images/{digest}", (Guid id, string digest, HttpContext context,
            CellBridgeDocumentService documents) => RunAsync(context, id, format,
                actor => ReadImageAsync(context, id, null, digest, actor, documents, format, read)));
        routes.MapGet(pattern + "/versions/{revision}/images/{digest}", (Guid id, string revision, string digest,
            HttpContext context, CellBridgeDocumentService documents) => RunAsync(context, id, format,
                actor => ReadImageAsync(context, id, revision, digest, actor, documents, format, read)));
    }

    private static async Task<IResult> ReadImageAsync(HttpContext context, Guid id, string? revision, string digest,
        CellBridgeActor actor, CellBridgeDocumentService documents, DocumentFormat format,
        Func<Stream, IEnumerable<BrowserImage>> read)
    {
        if (digest.Length != 64 || !digest.All(char.IsAsciiHexDigitUpper)) throw new KeyNotFoundException();
        var ct = context.RequestAborted;
        ulong? number = null;
        if (revision is not null)
        {
            if (!TryRevision(revision, out var selected)) throw new KeyNotFoundException();
            number = selected;
            var head = await ResolveVersionHeadAsync(documents, id, actor, ct);
            actor = ScopeVersionActor(actor, head, DocumentAccess.Read);
        }

        // Even a cache hit or 304 must authorize the selected revision and recheck its lifecycle.
        Dictionary<string, BrowserImage>? images = null;
        DocumentHead current = null!;
        DocumentPackage selectedPackage = null!;
        IResult? error = null;
        await documents.OpenDocumentIfAsync(new DocumentIdentity.Resource(id), number, actor,
            (head, package, _) =>
            {
                current = head;
                selectedPackage = package;
                error = CheckFormat(head, format) ?? CheckPackageSize(package.Length, format);
                if (error is null) ImageCache.TryGetValue((package, format.Extension), out images);
                return false;
            }, ct);
        if (error is not null) return error;
        var missed = images is null;
        images ??= await LoadImagesAsync(documents, current, selectedPackage, format.Extension, read, ct);
        // A hit already passed the final stored grant check. After a wait, constrain
        // each fresh access decision to the lifecycle selected by this request.
        if (missed || !documents.UsesStoredGrants)
            await RequireAccessAsync(documents, ScopeVersionActor(actor, current, DocumentAccess.Read),
                current, DocumentAccess.Read, ct);
        if (!images.TryGetValue(digest, out var image)) throw new KeyNotFoundException();
        return new ImageResult(image);
    }

    private sealed class ImageLoad
    {
        public readonly CancellationTokenSource Cancellation = new();
        public readonly Lazy<Task<Dictionary<string, BrowserImage>>> Images;
        public int Waiters;

        public ImageLoad(Func<CancellationToken, Task<Dictionary<string, BrowserImage>>> read) =>
            Images = new(() => read(Cancellation.Token));
    }

    private static async Task<Dictionary<string, BrowserImage>> LoadImagesAsync(CellBridgeDocumentService documents,
        DocumentHead head, DocumentPackage package, string extension, Func<Stream, IEnumerable<BrowserImage>> read,
        CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        var key = (documents, package, extension);
        ImageLoad load;
        lock (ImageLoads)
        {
            if (!ImageLoads.TryGetValue(key, out load!))
            {
                if (ImageCache.TryGetValue((package, extension), out Dictionary<string, BrowserImage>? cached))
                    return cached!;
                load = new ImageLoad(ReadAsync);
                ImageLoads.Add(key, load);
            }
            load.Waiters++;
        }

        // Start outside the lock. Only the immutable package read and projection
        // are shared, never an actor, HttpContext or request cancellation token.
        var task = load.Images.Value;
        try
        {
            return await task.WaitAsync(ct);
        }
        finally
        {
            bool last;
            lock (ImageLoads)
            {
                last = --load.Waiters == 0;
                if ((last || task.IsCompleted) && ImageLoads.GetValueOrDefault(key) == load)
                    ImageLoads.Remove(key);
            }
            if (last)
            {
                if (!task.IsCompleted)
                {
                    load.Cancellation.Cancel();
                    await ((Task)task).ConfigureAwait(ConfigureAwaitOptions.SuppressThrowing);
                }
                load.Cancellation.Dispose();
            }
        }

        async Task<Dictionary<string, BrowserImage>> ReadAsync(CancellationToken cancellationToken)
        {
            await using var content = await documents.Provider.OpenSelectedPackageAsync(head, package, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            return CacheImages(package, extension, read(content));
        }
    }

    private sealed class ImageResult(BrowserImage image) : IResult
    {
        public Task ExecuteAsync(HttpContext context)
        {
            var headers = context.Response.Headers;
            headers.CacheControl = "private, no-cache";
            headers.XContentTypeOptions = "nosniff";
            headers.ContentSecurityPolicy = "sandbox; default-src 'none'";
            return Results.File(image.Bytes, image.ContentType, entityTag: new EntityTagHeaderValue($"\"{image.Digest}\""))
                .ExecuteAsync(context);
        }
    }

    private static Dictionary<string, BrowserImage> CacheImages(DocumentPackage package, string extension,
        IEnumerable<BrowserImage> images)
    {
        var unique = new Dictionary<string, BrowserImage>(StringComparer.Ordinal);
        long size = 512;
        foreach (var image in images)
            if (unique.TryAdd(image.Digest, image)) size += image.Bytes.Length + 512;
        if (unique.Count != 0)
            ImageCache.Set((package, extension), unique, new MemoryCacheEntryOptions
            {
                Size = size,
                AbsoluteExpirationRelativeToNow = TimeSpan.FromMinutes(2)
            });
        return unique;
    }

    private static string? ReadImageDigestHeader(HttpRequest request) =>
        request.Headers.TryGetValue(ImageDigestHeader, out var values) &&
        values.Count == 1 && values[0] is { Length: 64 } digest ? digest : null;

    private static IResult WordResponse(DocumentView view, BrowserWordView document, string? clientDigest, HistoryResponse history)
    {
        var images = WordImages(document.Layout).ToArray();
        CacheImages(view.Package, ".docx", images);
        var imageDigest = ImageDigest(view.ApiPath, images);
        var imagesReused = imageDigest is not null && imageDigest == clientDigest;
        var canReview = view.CanWrite && !document.ReadOnly;
        var canEdit = canReview && !document.TrackChanges &&
            (document.Paragraphs.Length == 0 || document.Paragraphs.Any(p => !p.ReadOnly) ||
                document.Layout.Blocks.Any(HasEditableObject));
        return Results.Json(new WordDocumentResponse(view.Name, view.Version, view.MergeScope, view.PresenceScope,
            view.CanWrite, canEdit, canReview, view.CanWrite && document.CanEditPageSetup, document.Paragraphs,
            imagesReused || images.Length == 0 ? document.Layout : WithImageUrls(document.Layout, view.ApiPath), document.Revisions, document.Comments,
            document.TrackChanges, view.CsrfToken, imageDigest, imagesReused, history.Token, history.Reset), JsonSerializerOptions.Web);
    }

    private static IResult SlidesResponse(DocumentView view, BrowserDeck deck, string? clientDigest, HistoryResponse history)
    {
        var images = SlideImages(deck);
        CacheImages(view.Package, ".pptx", images);
        var imageDigest = ImageDigest(view.ApiPath, images);
        var imagesReused = imageDigest is not null && imageDigest == clientDigest;
        return Results.Json(new SlidesDocumentResponse(view.Name, view.Version, view.MergeScope, view.PresenceScope,
            view.CanWrite, view.CanWrite && !deck.ReadOnly, imagesReused || images.Length == 0 ? deck :
                deck with { Images = Array.ConvertAll(images, image => ImageUrl(view.ApiPath, image)) },
            view.CsrfToken, imageDigest, imagesReused, history.Token, history.Reset), JsonSerializerOptions.Web);
    }

    private sealed record WordDocumentResponse(string Name, string Version, string? MergeScope, string? PresenceScope,
        bool CanWrite, bool CanEdit, bool CanReview, bool CanEditPageSetup, BrowserParagraph[] Paragraphs, WordLayout Layout,
        BrowserRevision[] Revisions, BrowserComment[] Comments, bool TrackChanges, string CsrfToken, string? ImageDigest, bool ImagesReused,
        [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? History,
        [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool HistoryReset);

    private sealed record SlidesDocumentResponse(string Name, string Version, string? MergeScope, string? PresenceScope,
        bool CanWrite, bool CanEdit, BrowserDeck Deck, string CsrfToken, string? ImageDigest, bool ImagesReused,
        [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? History,
        [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool HistoryReset);

    private static string ImageUrl(string path, BrowserImage image) => $"{path}/images/{image.Digest}";

    private static string? ImageDigest(string path, BrowserImage[] images)
    {
        if (images.Length == 0) return null;
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        hash.AppendData(Encoding.UTF8.GetBytes(path));
        Span<byte> digest = stackalloc byte[64];
        foreach (var image in images)
        {
            Encoding.ASCII.GetBytes(image.Digest, digest);
            hash.AppendData(digest);
        }
        return Convert.ToHexString(hash.GetHashAndReset());
    }

    private static BrowserImage[] SlideImages(BrowserDeck deck) =>
        Array.ConvertAll(deck.Pictures ?? [], picture => new BrowserImage(picture.Bytes, picture.ContentType));

    private static IEnumerable<BrowserImage> WordImages(WordLayout layout)
    {
        foreach (var block in layout.Blocks)
        {
            if (block.Picture is { } picture) yield return picture.Image!;
            if (block.Table is not { } root) continue;
            foreach (var table in root.SelfAndDescendants())
            foreach (var cell in table.Cells())
            foreach (var paragraph in cell.Paragraphs)
                if (paragraph.Picture is { } cellPicture) yield return cellPicture.Image!;
        }
    }

    private static WordLayout WithImageUrls(WordLayout layout, string path) => layout with
    {
        Blocks = Array.ConvertAll(layout.Blocks, block =>
        {
            if (block.Picture is { } picture)
                block = block with { Picture = picture with { DataUrl = ImageUrl(path, picture.Image!) } };
            return block.Table is { } table ? block with { Table = WithImageUrls(table, path) } : block;
        })
    };

    private static WordTableLayout WithImageUrls(WordTableLayout table, string path) => table with
    {
        Rows = Array.ConvertAll(table.Rows, row => row with
        {
            Cells = Array.ConvertAll(row.Cells, cell => cell with
            {
                Paragraphs = Array.ConvertAll(cell.Paragraphs, paragraph => paragraph.Picture is { } picture
                    ? paragraph with { Picture = picture with { DataUrl = ImageUrl(path, picture.Image!) } }
                    : paragraph),
                NestedTables = cell.NestedTables is { } nested
                    ? Array.ConvertAll(nested, item => item with { Table = WithImageUrls(item.Table, path) })
                    : null
            })
        })
    };
}
