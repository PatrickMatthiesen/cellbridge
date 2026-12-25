using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using CellBridge.Client.Word;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserDocumentEndpoints
{
    private const string ImageDigestHeader = "X-CellBridge-Image-Digest";

    private static string? ReadImageDigestHeader(HttpRequest request) =>
        request.Headers.TryGetValue(ImageDigestHeader, out var values) &&
        values.Count == 1 && values[0] is { Length: 64 } digest ? digest : null;

    private static IResult WordResponse(DocumentView view, BrowserWordView document, string? clientDigest, HistoryResponse history)
    {
        var imageDigest = ImageDigest(WordImageUrls(document.Layout));
        var imagesReused = imageDigest is not null && imageDigest == clientDigest;
        var canReview = view.CanWrite && !document.ReadOnly;
        var canEdit = canReview && !document.TrackChanges &&
            (document.Paragraphs.Length == 0 || document.Paragraphs.Any(p => !p.ReadOnly) ||
                document.Layout.Blocks.Any(HasEditableObject));
        return Results.Json(new WordDocumentResponse(view.Name, view.Version, view.MergeScope, view.PresenceScope,
            view.CanWrite, canEdit, canReview, view.CanWrite && document.CanEditPageSetup, document.Paragraphs,
            imagesReused ? WithoutWordImageUrls(document.Layout) : document.Layout, document.Revisions, document.Comments,
            document.TrackChanges, view.CsrfToken, imageDigest, imagesReused, history.Token, history.Reset), JsonSerializerOptions.Web);
    }

    private static IResult SlidesResponse(DocumentView view, BrowserDeck deck, string? clientDigest, HistoryResponse history)
    {
        var imageDigest = deck.Images is { } images ? ImageDigest(images) : null;
        var imagesReused = imageDigest is not null && imageDigest == clientDigest;
        return Results.Json(new SlidesDocumentResponse(view.Name, view.Version, view.MergeScope, view.PresenceScope,
            view.CanWrite, view.CanWrite && !deck.ReadOnly, imagesReused ? deck with { Images = null } : deck,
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
