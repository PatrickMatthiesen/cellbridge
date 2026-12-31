using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task Word_declines_edits_that_exceed_storage_size_and_checkpoints_the_prior_revision(bool packedLimit)
    {
        var originalPackage = MinimalDocx.Create(OriginalWordText);
        if (packedLimit)
        {
            using var compressed = new ZipArchive(new MemoryStream(originalPackage));
            using var stored = new MemoryStream();
            using (var zip = new ZipArchive(stored, ZipArchiveMode.Create, leaveOpen: true))
                foreach (var entry in compressed.Entries)
                {
                    using var input = entry.Open();
                    using var output = zip.CreateEntry(entry.FullName, CompressionLevel.NoCompression).Open();
                    input.CopyTo(output);
                }
            originalPackage = stored.ToArray();
        }

        var text = new string('x', 2048);
        using var originalZip = new ZipArchive(new MemoryStream(originalPackage));
        var originalEntry = originalZip.GetEntry(WordDocumentPart)!;
        using var originalXml = originalEntry.Open();
        var xml = OcsWordXml.Read(originalXml, default);
        using var projectedXml = new MemoryStream();
        Assert.True(xml.Write(WithText(EditWord(xml.Document), text), projectedXml, default));
        // These fixtures have no ZIP extras or descriptors, and the replacement XML is stored.
        long packed = originalPackage.Length - originalEntry.CompressedLength + projectedXml.Length;
        long expanded = originalZip.Entries.Sum(entry => entry.Length) - originalEntry.Length + projectedXml.Length;
        long limit = Math.Max(packed, expanded) - 1;
        Assert.Equal(packedLimit, packed > limit);
        Assert.Equal(!packedLimit, expanded > limit);

        var clock = new TicketClock();
        var provider = TestStorage.Memory(new StorageLimits { MaxDocumentBytes = limit }, clock);
        await using var fixture = await Fixture.StartAsync(documentPath: WordPath, originalWorkbook: originalPackage,
            provider: provider, clock: clock);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var native = await OpenWordWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinWordAsync(ocs, ticket, native.ClientId.ToString("B"));
        var (snapshot, blobs) = await GetRevisionAsync(ocs, ticket, writer, WordPoll());
        var baseline = snapshot.GetProperty("NewRevisionId");
        var edit = EditWord(ReadWordDocument(PresentationParts(snapshot), blobs));
        var priorText = text[..^1];
        var parts = CreateWordStreams(WithText(edit, priorText));
        await StageAsync(ocs, ticket, writer, parts);
        var accepted = await AcceptUpdateAsync(ocs, ticket, writer, WordUpdate(baseline, parts));
        var pending = AssertNextRevision(baseline, accepted);
        Assert.True(JsonElement.DeepEquals(baseline, SavedRevision(accepted)));

        var oversized = CreateWordStreams(WithText(edit, text));
        using var request = SessionRequestWithBlobs(ticket, writer, "UPDATE", WordUpdate(pending, oversized), oversized);
        using var response = await ocs.SendAsync(request);
        var (declined, _) = await ReadReplyAsync(response);
        Assert.False(declined.GetProperty("ChangeAccepted").GetBoolean());
        Assert.True(JsonElement.DeepEquals(pending, declined.GetProperty("NewRevisionId")));
        Assert.True(JsonElement.DeepEquals(pending, SavedRevision(declined)));
        var saved = await owner.GetByteArrayAsync(WordPath);
        using var savedZip = new ZipArchive(new MemoryStream(saved));
        Assert.Equal(limit, Math.Max(saved.Length, savedZip.Entries.Sum(entry => entry.Length)));
        using var savedXml = savedZip.GetEntry(WordDocumentPart)!.Open();
        Assert.Equal(priorText, Assert.Single(XDocument.Load(savedXml).Descendants(WordXml + "t")).Value);

        static OcsWordDocument WithText(OcsWordDocument document, string text)
        {
            var paragraph = Assert.Single(document.Paragraphs);
            return document with { Paragraphs = [paragraph with { Runs = [Assert.Single(paragraph.Runs) with { Text = text }] }] };
        }
    }
}
