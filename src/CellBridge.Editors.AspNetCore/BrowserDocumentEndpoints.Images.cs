using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using CellBridge.Client.Word;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserDocumentEndpoints
{
    private const string ImageDigestHeader = "X-CellBridge-Image-Digest";

    private static string? ReadImageDigestHeader(HttpRequest request) =>
        request.Headers.TryGetValue(ImageDigestHeader, out var values) &&
        values.Count == 1 && values[0] is { Length: 64 } digest ? digest : null;

    private static IResult WordResponse(DocumentView view, BrowserWordView document, string? clientDigest)
    {
        var imageDigest = ImageDigest(WordImageUrls(document.Layout));
        var imagesReused = imageDigest is not null && imageDigest == clientDigest;
        return Results.Json(new
        {
            name = view.Name,
            version = view.Version,
            mergeScope = view.MergeScope,
            presenceScope = view.PresenceScope,
            canWrite = view.CanWrite,
            canEdit = view.CanWrite && !document.ReadOnly && !document.TrackChanges &&
                (document.Paragraphs.Length == 0 || document.Paragraphs.Any(p => !p.ReadOnly) ||
                    document.Layout.Blocks.Any(HasEditableObject)),
            canReview = view.CanWrite && !document.ReadOnly,
            paragraphs = document.Paragraphs,
            layout = imagesReused ? WithoutWordImageUrls(document.Layout) : document.Layout,
            revisions = document.Revisions,
            comments = document.Comments,
            trackChanges = document.TrackChanges,
            csrfToken = view.CsrfToken,
            imageDigest,
            imagesReused,
        }, JsonSerializerOptions.Web);
    }

    private static IResult SlidesResponse(DocumentView view, BrowserDeck deck, string? clientDigest)
    {
        var imageDigest = deck.Images is { } images ? ImageDigest(images) : null;
        var imagesReused = imageDigest is not null && imageDigest == clientDigest;
        return Results.Json(new
        {
            name = view.Name,
            version = view.Version,
            mergeScope = view.MergeScope,
            presenceScope = view.PresenceScope,
            canWrite = view.CanWrite,
            canEdit = view.CanWrite && !deck.ReadOnly,
            deck = imagesReused ? deck with { Images = null } : deck,
            csrfToken = view.CsrfToken,
            imageDigest,
            imagesReused,
        }, JsonSerializerOptions.Web);
    }

    private static string? ImageDigest(IEnumerable<string> urls)
    {
        using var entries = urls.GetEnumerator();
        if (!entries.MoveNext()) return null;

        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        Span<byte> buffer = stackalloc byte[4096];
        do
        {
            // Projected data URLs are ASCII and contain no NUL bytes.
            var url = entries.Current.AsSpan();
            while (!url.IsEmpty)
            {
                var length = Math.Min(url.Length, buffer.Length);
                var written = Encoding.ASCII.GetBytes(url[..length], buffer);
                hash.AppendData(buffer[..written]);
                url = url[length..];
            }
            buffer[0] = 0;
            hash.AppendData(buffer[..1]);
        } while (entries.MoveNext());
        return Convert.ToHexString(hash.GetHashAndReset());
    }

    private static IEnumerable<string> WordImageUrls(WordLayout layout)
    {
        foreach (var block in layout.Blocks)
        {
            if (block.Picture is { } picture) yield return picture.DataUrl;
            if (block.Table is not { } root) continue;
            foreach (var table in root.SelfAndDescendants())
            foreach (var cell in table.Cells())
            foreach (var paragraph in cell.Paragraphs)
                if (paragraph.Picture is { } cellPicture) yield return cellPicture.DataUrl;
        }
    }

    private static WordLayout WithoutWordImageUrls(WordLayout layout) => layout with
    {
        Blocks = Array.ConvertAll(layout.Blocks, block =>
        {
            if (block.Picture is { } picture)
                block = block with { Picture = picture with { DataUrl = "" } };
            return block.Table is { } table ? block with { Table = WithoutTableImageUrls(table) } : block;
        })
    };

    private static WordTableLayout WithoutTableImageUrls(WordTableLayout table) => table with
    {
        Rows = Array.ConvertAll(table.Rows, row => row with
        {
            Cells = Array.ConvertAll(row.Cells, cell => cell with
            {
                Paragraphs = Array.ConvertAll(cell.Paragraphs, paragraph => paragraph.Picture is { } picture
                    ? paragraph with { Picture = picture with { DataUrl = "" } }
                    : paragraph),
                NestedTables = cell.NestedTables is { } nested
                    ? Array.ConvertAll(nested, item => item with { Table = WithoutTableImageUrls(item.Table) })
                    : null
            })
        })
    };
}
