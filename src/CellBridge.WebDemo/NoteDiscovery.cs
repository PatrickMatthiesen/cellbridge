using System.Text;
using System.Text.RegularExpressions;
using CellBridge.AspNetCore;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.WebDemo;

internal sealed record NoteResult(Guid Id, string Name, string[] Tags, string? BodyStatus);

internal static partial class NoteDiscovery
{
    internal const int WindowSize = 16;
    internal const int MaxNoteBytes = 256 * 1024;
    private const int TagDisplayLimit = 8;
    private const string SharedRoot = "/shared/";
    private const string TagCharacters = "[A-Za-z0-9][A-Za-z0-9_-]{0,31}";
    private static readonly UTF8Encoding StrictUtf8 = new(false, true);

    [GeneratedRegex(@"\A" + TagCharacters + @"\z")]
    internal static partial Regex TagValue();

    [GeneratedRegex(@"(?<!\S)#" + TagCharacters + @"(?![\w-])")]
    private static partial Regex TagsInBody();

    [GeneratedRegex("""(?<![!\\])\[[^\[\]\r\n]{1,120}\]\((?:\.\.)?/notes/[0-9a-fA-F]{8}(?:-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}\)""")]
    private static partial Regex NoteLinks();

    internal static bool IsNote(string path) =>
        Path.GetExtension(path).ToLowerInvariant() is ".md" or ".txt";

    internal static async Task<(IReadOnlyList<NoteResult> Notes, DocumentCatalogKey? Next)> ReadWindowAsync(
        CellBridgeDocumentService service, CellBridgeActor actor, DocumentCatalogKey? after, string? search,
        string? tag, Guid? backlinks, CancellationToken ct)
    {
        // The authorized library catalog fills a visible page by looking ahead. Bound this scan
        // to one physical window even when matches or grants are sparse.
        var candidates = await service.Provider.Documents.ListAfterAsync(
            after ?? new(StorageIds.PathKey(SharedRoot), Guid.Empty), WindowSize + 1, ct);
        var notes = new List<NoteResult>();
        foreach (var candidate in candidates.Take(WindowSize))
        {
            ct.ThrowIfCancellationRequested();
            if (!IsShared(candidate.Path)) break;
            if (!IsNote(candidate.Path) || candidate.ResourceId == backlinks ||
                backlinks is not null && !IsMarkdown(candidate.Path)) continue;

            var note = await ReadMatchAsync(service, actor, candidate, search, tag, backlinks, ct);
            if (note is not null) notes.Add(note);
        }

        DocumentCatalogKey? next = candidates.Count > WindowSize && IsShared(candidates[WindowSize].Path)
            ? new(candidates[WindowSize - 1].PathKey, candidates[WindowSize - 1].ResourceId)
            : null;
        return (notes, next);
    }

    private static async Task<NoteResult?> ReadMatchAsync(CellBridgeDocumentService service, CellBridgeActor actor,
        DocumentHead candidate, string? search, string? tag, Guid? backlinks, CancellationToken ct)
    {
        try
        {
            var head = await service.GetDocumentMetadataAsync(candidate.ResourceId, actor, ct);
            if (head.PathKey != candidate.PathKey) return null;

            var name = Path.GetFileName(head.Path);
            if (await ReadBodyAsync(service, actor, head, ct) is not { } content) return null;
            var (body, status) = content;
            if (search is not null && !name.Contains(search, StringComparison.OrdinalIgnoreCase) &&
                body?.Contains(search, StringComparison.OrdinalIgnoreCase) != true) return null;
            if (backlinks is { } target && (body is null || !LinksTo(body, target))) return null;

            var tags = ReadTags(body, tag, out var matchesTag);
            return matchesTag ? new(head.ResourceId, name, tags, status) : null;
        }
        catch (UnauthorizedAccessException) { return null; }
        catch (KeyNotFoundException) { return null; }
    }

    private static async Task<(string? Text, string? Status)?> ReadBodyAsync(
        CellBridgeDocumentService service, CellBridgeActor actor, DocumentHead head, CancellationToken ct)
    {
        if (head.Package.Length > MaxNoteBytes) return (null, "Too large to search.");
        if (head.Package.HostFileExtension is not (null or ".md" or ".txt") || head.Package.ZipIndexSha256 is not null)
            return (null, "Text is unavailable for search.");

        // Bind the read to the revision whose format and size were checked. A concurrent save
        // can publish a larger package without changing this revision.
        var scoped = actor with
        {
            AccessLimit = new(head.ResourceId, DocumentAccess.Read) { LifecycleGeneration = head.LifecycleGeneration },
        };
        var bytes = new byte[checked((int)head.Package.Length)];
        await using (var opened = await service.OpenDocumentAsync(new DocumentIdentity.Resource(head.ResourceId),
            head.LatestRevisionNumber, scoped, ct))
        {
            if (opened.Current.PathKey != head.PathKey || opened.Package != head.Package)
                return null;
            await opened.Content.ReadExactlyAsync(bytes, ct);
        }

        // Reading the stream can block. Recheck access after the bytes have been read.
        var current = await service.GetDocumentMetadataAsync(head.ResourceId, scoped, ct);
        if (current.PathKey != head.PathKey || current.LatestRevisionNumber != head.LatestRevisionNumber)
            return null;

        try
        {
            var text = StrictUtf8.GetString(bytes).TrimStart('\uFEFF');
            if (!text.Contains('\0')) return (text, null);
        }
        catch (DecoderFallbackException) { }
        return (null, "Text is unavailable for search.");
    }

    private static string[] ReadTags(string? text, string? filter, out bool matchesTag)
    {
        matchesTag = filter is null;
        var tags = new List<string>(TagDisplayLimit);
        foreach (var match in TagsInBody().EnumerateMatches(text.AsSpan()))
        {
            var value = text.AsSpan(match.Index + 1, match.Length - 1);
            matchesTag |= value.Equals(filter.AsSpan(), StringComparison.OrdinalIgnoreCase);
            if (tags.Count < TagDisplayLimit)
            {
                var tag = value.ToString().ToLowerInvariant();
                if (!tags.Contains(tag)) tags.Add(tag);
            }
            if (matchesTag && tags.Count == TagDisplayLimit) break;
        }
        return [.. tags];
    }

    private static bool LinksTo(string text, Guid target)
    {
        foreach (var match in NoteLinks().EnumerateMatches(text))
        {
            var guid = text.AsSpan(match.Index + match.Length - 37, 36);
            if (Guid.TryParseExact(guid, "D", out var id) && id == target) return true;
        }
        return false;
    }

    private static bool IsShared(string path) => path.StartsWith(SharedRoot, StringComparison.OrdinalIgnoreCase);
    private static bool IsMarkdown(string path) => Path.GetExtension(path).Equals(".md", StringComparison.OrdinalIgnoreCase);
}
