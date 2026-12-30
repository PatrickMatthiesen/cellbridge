using System.IO.Compression;
using System.Reflection;
using System.Runtime.ExceptionServices;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Client.Excel;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.TestHost;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    [Fact]
    public async Task Warm_Excel_peer_merges_two_checkpoints_without_reopening_the_package_for_metadata()
    {
        var (writerHost, packageOpens) = await StartPeerManifestHostAsync(WorkbookPath, MinimalXlsx.Create(), new());
        await using var first = writerHost;
        await using var second = await Fixture.StartAsync(shared: first);
        using var owner = first.Client("writer");
        using var writerOcs = first.Client();
        using var peerOcs = second.Client();
        await using var nativeWriter = await OpenExcelWriterAsync(owner);
        var ticket = await first.GetTicketAsync(owner);
        var writer = await JoinAsync(writerOcs, ticket, nativeWriter.ClientId.ToString("B"));
        var peer = await JoinAsync(peerOcs, ticket, "excel-peer");
        Assert.Equal(writer.SessionId, peer.SessionId);

        var (initial, originalBlobs) = await GetRevisionAsync(peerOcs, ticket, peer);
        Assert.Equal(2, initial.GetProperty("RevisionContentFormat").GetInt32());
        var originalValues = PresentationParts(initial);
        var baseline = initial.GetProperty("NewRevisionId");
        AssertWorkbookBlob(initial, originalBlobs, ReadZipMember(first.Workbook, WorkbookPart));
        int warmOpens = packageOpens.Count;
        var workbookId = GetWorkbookValue(initial).GetProperty("BlobReference").GetString()!;
        using (var request = PollBlobRequest(ticket, peer, workbookId))
        {
            var (_, blobs) = await SendOcsRequestAsync(peerOcs, request, CancellationToken.None);
            AssertPollBlob(blobs, workbookId, ReadZipMember(first.Workbook, WorkbookPart).Payload);
        }
        Assert.Equal(warmOpens, packageOpens.Count);

        var worksheet = CreateWorksheetPart();
        var firstWorkbook = RenamePeerWorkbook("First checkpoint");
        var secondWorkbook = RenamePeerWorkbook("Second checkpoint");
        var prefix = Guid.NewGuid();
        var firstSave = await SaveAsync(baseline, 1, [firstWorkbook, worksheet]);
        var secondSave = await SaveAsync(firstSave, 2, [secondWorkbook]);

        // The peer last polled the original revision, so it must pick up both saves at once.
        var opens = packageOpens.Count;
        var (sinceOriginal, noOverlayBlobs) = await GetRevisionAsync(peerOcs, ticket, peer,
            PeerMetadataPoll("revStream", baseline));
        AssertOverlay(secondSave, sinceOriginal, [secondWorkbook, worksheet]);
        Assert.Empty(noOverlayBlobs);
        var (metadata, noFullBlobs) = await GetRevisionAsync(peerOcs, ticket, peer, PeerMetadataPoll("revStream"));
        Assert.Equal(opens, packageOpens.Count);
        Assert.Empty(noFullBlobs);
        Assert.Equal(2, metadata.GetProperty("RevisionContentFormat").GetInt32());
        Assert.True(JsonElement.DeepEquals(secondSave, metadata.GetProperty("NewRevisionId")));
        Assert.True(JsonElement.DeepEquals(secondSave, metadata.GetProperty("LastKnownHostState").GetProperty("OCSRevisionId")));
        var values = PresentationParts(metadata);
        Assert.Equal(originalValues.Keys.Order(), values.Keys.Order());
        var changed = PresentationParts(sinceOriginal);
        foreach (var (key, original) in originalValues)
            Assert.True(JsonElement.DeepEquals(changed.GetValueOrDefault(key, original), values[key]), $"Unexpected value for {key}.");

        var (both, bothBlobs) = await GetRevisionAsync(peerOcs, ticket, peer, PollControl(baseline));
        AssertOverlay(secondSave, both, [secondWorkbook, worksheet]);
        AssertBlobs(bothBlobs, [secondWorkbook, worksheet]);
        Assert.Equal(opens + 1, packageOpens.Count);
        var (latest, latestBlobs) = await GetRevisionAsync(peerOcs, ticket, peer, PollControl(firstSave));
        AssertOverlay(secondSave, latest, [secondWorkbook]);
        AssertBlobs(latestBlobs, [secondWorkbook]);
        Assert.Equal(opens + 1, packageOpens.Count);

        var published = await owner.GetByteArrayAsync(WorkbookPath);
        AssertWorkbookBlob(both, bothBlobs, ReadZipMember(published, WorkbookPart));
        Assert.Equal(ExcelCellValue.Number(42), Assert.Single(ExcelWorkbook.ReadRange(published, 1, "B2")).Value);

        async Task<JsonElement> SaveAsync(JsonElement previous, int clock, UpdatePart[] parts)
        {
            await StageAsync(writerOcs, ticket, writer, parts);
            var accepted = await AcceptUpdateAsync(writerOcs, ticket, writer,
                UpdateControl(previous, writer.ClientId, prefix, clock, $"checkpoint-{clock}", parts));
            var saved = AssertNextRevision(previous, accepted);
            Assert.True(JsonElement.DeepEquals(saved, SavedRevision(accepted)));
            return saved;
        }
    }

    [Fact]
    public async Task Warm_Word_peer_retains_checkpoint_streams_and_undoes_the_published_document()
    {
        var clock = new TicketClock();
        var (writerHost, packageOpens) = await StartPeerManifestHostAsync(WordPath, MinimalDocx.Create(OriginalWordText), clock);
        await using var first = writerHost;
        await using var second = await StartWordAsync(shared: first, clock: clock);
        await first.SetEditorAccessAsync(DocumentAccess.Read | DocumentAccess.Write);
        using var owner = first.Client("writer");
        using var editor = second.Client("editor");
        using var writerOcs = first.Client();
        using var peerOcs = second.Client();
        await using var nativeWriter = await OpenWordWriterAsync(owner);
        await using var nativePeer = await OpenWordWriterAsync(editor);
        var ticket = await first.GetTicketAsync(owner);
        var peerTicket = await second.GetTicketAsync(editor);
        var writer = await JoinWordAsync(writerOcs, ticket, nativeWriter.ClientId.ToString("B"));
        var peer = await JoinWordAsync(peerOcs, peerTicket, nativePeer.ClientId.ToString("B"));
        Assert.Equal(writer.SessionId, peer.SessionId);

        var (initial, originalBlobs) = await GetRevisionAsync(peerOcs, peerTicket, peer, WordPoll());
        var baseline = initial.GetProperty("NewRevisionId");
        var original = ReadWordDocument(PresentationParts(initial), originalBlobs);
        Assert.Equal(new OcsWordRun(OriginalWordText), Assert.Single(Assert.Single(original.Paragraphs).Runs));

        var edit = CreateWordStreams(EditWord(original));
        await StageAsync(peerOcs, peerTicket, peer, edit);
        var pending = AssertNextRevision(baseline,
            await AcceptUpdateAsync(peerOcs, peerTicket, peer, WordUpdate(baseline, edit)));
        var (pendingOverlay, pendingBlobs) = await GetRevisionAsync(peerOcs, peerTicket, peer, WordPoll(baseline));
        AssertWordOverlay(pending, pendingOverlay, pendingBlobs, edit);
        Assert.True(JsonElement.DeepEquals(baseline, pendingOverlay.GetProperty("LastKnownHostState").GetProperty("OCSRevisionId")));
        var (beforeSave, beforeBlobs) = await GetRevisionAsync(peerOcs, peerTicket, peer, WordPoll());

        var (saved, noSaveBlobs) = await GetRevisionAsync(writerOcs, ticket, writer, WordPoll(pending, synchronize: true));
        AssertWordOverlay(pending, saved, noSaveBlobs, []);
        Assert.True(JsonElement.DeepEquals(pending, saved.GetProperty("LastKnownHostState").GetProperty("OCSRevisionId")));

        var opens = packageOpens.Count;
        var (metadata, noMetadataBlobs) = await GetRevisionAsync(peerOcs, peerTicket, peer, PeerMetadataPoll(WordFormat));
        Assert.Equal(opens, packageOpens.Count);
        Assert.Empty(noMetadataBlobs);
        Assert.Equal(2, metadata.GetProperty("RevisionContentFormat").GetInt32());
        Assert.True(JsonElement.DeepEquals(pending, metadata.GetProperty("NewRevisionId")));
        Assert.True(JsonElement.DeepEquals(pending, metadata.GetProperty("LastKnownHostState").GetProperty("OCSRevisionId")));
        var beforeValues = PresentationParts(beforeSave);
        var savedValues = PresentationParts(metadata);
        Assert.Equal(beforeValues.Keys.Order(), savedValues.Keys.Order());
        foreach (var (key, previous) in beforeValues)
            Assert.True(JsonElement.DeepEquals(previous, savedValues[key]), $"Unexpected value for {key}.");

        var (afterSave, afterBlobs) = await GetRevisionAsync(peerOcs, peerTicket, peer, WordPoll(baseline));
        AssertWordOverlay(pending, afterSave, afterBlobs, edit);
        AssertFullRevision(pending, beforeSave, beforeBlobs, await GetRevisionAsync(peerOcs, peerTicket, peer, WordPoll()));
        var published = await owner.GetByteArrayAsync(WordPath);
        AssertSavedWordPackage(first.Workbook, published);
        Assert.True(packageOpens.Count > opens);

        // Undo is a real edit against the newly published text. Comparing it to the old
        // document.xml instead would treat it as already synchronized and skip the save.
        var undo = CreateWordStreams(original);
        await StageAsync(peerOcs, peerTicket, peer, undo);
        var accepted = await AcceptUpdateAsync(peerOcs, peerTicket, peer, WordUpdate(pending, undo));
        var undone = AssertNextRevision(pending, accepted);
        Assert.True(JsonElement.DeepEquals(pending, SavedRevision(accepted)));
        var (synced, noSyncBlobs) = await GetRevisionAsync(peerOcs, peerTicket, peer, WordPoll(undone, synchronize: true));
        AssertWordOverlay(undone, synced, noSyncBlobs, []);
        Assert.True(JsonElement.DeepEquals(undone, synced.GetProperty("LastKnownHostState").GetProperty("OCSRevisionId")));

        using var package = new ZipArchive(new MemoryStream(await editor.GetByteArrayAsync(WordPath)));
        using var entry = package.GetEntry(WordDocumentPart)!.Open();
        var document = XDocument.Load(entry);
        Assert.Equal(OriginalWordText, Assert.Single(document.Descendants(WordXml + "t")).Value);
        foreach (var toggle in new[] { WordXml + "b", WordXml + "i" })
            Assert.All(document.Descendants(toggle), element =>
                Assert.Contains((string?)element.Attribute(WordXml + "val"), new[] { "0", "false", "off" }));
    }

    private static UpdatePart RenamePeerWorkbook(string sheetName) => CreatePart("main/" + WorkbookPart, $"""
        <workbook xmlns="{SpreadsheetNamespace}" xmlns:r="{OfficeRelationships}">
          <sheets><sheet name="{sheetName}" sheetId="1" r:id="rId1"/></sheets>
        </workbook>
        """);

    private static string PeerMetadataPoll(string format, JsonElement? revision = null) => JsonSerializer.Serialize(new
    {
        BaseRevisionId = revision is { } value ? new[] { value } : [],
        BaseFormat = format,
        RequestedFormat = format,
        BlobOptions = new { NoBlobsInResponse = true },
    });

    private static async Task<(Fixture Host, PackageOpenCounter Opens)> StartPeerManifestHostAsync(
        string path, byte[] package, TicketClock clock)
    {
        var backing = TestStorage.Memory();
        var repository = DispatchProxy.Create<IPeerManifestRepository, PackageOpenCounter>();
        var opens = (PackageOpenCounter)repository;
        opens.Backing = backing.Documents;
        var storage = new StorageProvider(repository, backing.Content, backing.Limits);
        var protection = new EphemeralDataProtectionProvider();
        var builder = WebApplication.CreateBuilder();
        builder.WebHost.UseTestServer();
        TestActor.Register(builder.Services);
        builder.Services.AddSingleton<TimeProvider>(clock);
        builder.Services.AddSingleton<IDataProtectionProvider>(protection);
        builder.Services.AddCellBridge(storage, requireDurability: false, configure: options =>
        {
            options.PublicOrigin = Origin;
            options.EnableWordCollaboration = path == WordPath;
        });
        var app = builder.Build();
        try
        {
            app.UseAuthentication();
            app.UseAuthorization();
            app.MapCellBridge();
            var documents = app.Services.GetRequiredService<CellBridgeDocumentService>();
            var head = Assert.IsType<DocumentHead>(await documents.CreateAsync(path, package, TestActor.Value));
            await app.StartAsync();
            return (new Fixture(app, new(storage, protection, head, package)), opens);
        }
        catch
        {
            await app.DisposeAsync();
            throw;
        }
    }

    public interface IPeerManifestRepository : IDocumentRepository, ICollaborationRepository;

    public class PackageOpenCounter : DispatchProxy
    {
        private int count;
        internal IDocumentRepository Backing { get; set; } = null!;
        internal int Count => Volatile.Read(ref count);

        protected override object? Invoke(MethodInfo? method, object?[]? args)
        {
            // Opening a selected ZIP reads its file graph bindings even if all blob IDs are already indexed.
            if (method!.Name == nameof(IDocumentRepository.ReadPartitionAsync) &&
                args![1] is PartitionReadRequest { PartitionKind: 0, IncludeBindings: true, StorageIndex: not null })
                Interlocked.Increment(ref count);
            try { return method.Invoke(Backing, args); }
            catch (TargetInvocationException error) when (error.InnerException is { } cause)
            {
                ExceptionDispatchInfo.Throw(cause);
                throw;
            }
        }
    }
}
