using System.Net;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    [Fact]
    public async Task Oversize_Word_checkpoint_poll_preserves_the_pending_edit_and_its_original_proof()
    {
        var clock = new TicketClock();
        await using var first = await StartWordAsync(clock: clock);
        using var owner = first.Client("writer");
        using var ocs = first.Client();
        await using var native = await OpenWordWriterAsync(owner);
        var ticket = await first.GetTicketAsync(owner);
        var writer = await JoinWordAsync(ocs, ticket, native.ClientId.ToString("B"));
        var (snapshot, blobs) = await GetRevisionAsync(ocs, ticket, writer, WordPoll());
        var baseline = snapshot.GetProperty("NewRevisionId");
        var parts = CreateWordStreams(EditWord(ReadWordDocument(PresentationParts(snapshot), blobs)));
        await StageAsync(ocs, ticket, writer, parts);
        var pending = AssertNextRevision(baseline, await AcceptUpdateAsync(ocs, ticket, writer, WordUpdate(baseline, parts)));
        var before = await first.FileKnowledgeAsync();
        clock.Now += TimeSpan.FromSeconds(3);
        var replacement = await first.GetTicketAsync(owner);
        await using var limited = await Fixture.StartAsync(shared: first, clock: clock, configure: options =>
        {
            options.EnableWordCollaboration = true;
            options.MaxRequestBytes = 1024;
        });
        using var remote = limited.Client();
        using (var request = RevisionRequest(replacement, writer, WordPoll()))
            await AssertRejectedAsync(remote, request, HttpStatusCode.RequestEntityTooLarge);
        Assert.Equal(before, await first.FileKnowledgeAsync());
        Assert.Equal(first.Workbook, await owner.GetByteArrayAsync(WordPath));

        // The rejected poll never delivered a new proof. A smaller poll using
        // the original proof must still be able to checkpoint the same edit.
        using var retry = RevisionRequest(replacement, writer, WordPoll(pending, synchronize: true));
        using var response = await remote.SendAsync(retry);
        var (saved, returned) = await ReadReplyAsync(response);
        Assert.NotEmpty(ReadResponseHeader(response, SessionTokenHeader));
        Assert.Empty(returned);
        Assert.True(JsonElement.DeepEquals(pending, saved.GetProperty("LastKnownHostState").GetProperty("OCSRevisionId")));
        Assert.NotEqual(before, await first.FileKnowledgeAsync());
    }

    [Fact]
    public async Task Oversize_UPDATE_acknowledgement_does_not_publish_a_checkpoint()
    {
        await using var first = await Fixture.StartAsync();
        using var owner = first.Client("writer");
        using var ocs = first.Client();
        await using var native = await OpenExcelWriterAsync(owner);
        var ticket = await first.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, native.ClientId.ToString("B"));
        var (snapshot, _) = await GetRevisionAsync(ocs, ticket, writer);
        var baseline = snapshot.GetProperty("NewRevisionId");
        UpdatePart[] changes = [CreateWorksheetPart()];
        await StageAsync(ocs, ticket, writer, changes);
        var edit = UpdateControl(baseline, writer.ClientId, Guid.NewGuid(), 1, "checkpoint", changes,
            getNewRevisionContent: true);
        await using var limited = await Fixture.StartAsync(shared: first,
            configure: options => options.MaxRequestBytes = Frame(edit).Length);
        using var remote = limited.Client();
        using (var request = SessionRequest(ticket, writer, "UPDATE", edit))
            await AssertRejectedAsync(remote, request, HttpStatusCode.RequestEntityTooLarge);
        Assert.Equal(first.Workbook, await owner.GetByteArrayAsync(WorkbookPath));
        var accepted = await AcceptUpdateAsync(ocs, ticket, writer, edit);
        Assert.True(JsonElement.DeepEquals(AssertNextRevision(baseline, accepted), SavedRevision(accepted)));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task Pending_revision_and_its_blobs_rehydrate_after_eviction(bool bytePressure)
    {
        const int capacity = 64 * 1024;
        await using var fixture = await Fixture.StartAsync(roomBudgetBytes: capacity);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await fixture.GetTicketAsync(owner);
        var writer = await JoinAsync(ocs, ticket, excel.ClientId.ToString("B"));
        var (initial, _) = await GetRevisionAsync(ocs, ticket, writer);
        var baseline = initial.GetProperty("NewRevisionId");
        var (pending, parts) = await AcceptPendingCellEditAsync(ocs, ticket, writer, baseline);

        Assert.True(Guid.TryParse(excel.ResourceId, out var resource));
        var registry = fixture.Services.GetRequiredService<OcsRoomRegistry>();
        var provider = fixture.Services.GetRequiredService<StorageProvider>();
        var head = Assert.IsType<DocumentControlRead>(await provider.Documents.ReadControlAsync(resource)).Head;
        using (var cached = await registry.EnterAsync(resource, default))
        {
            Assert.NotNull(cached.Room.Cursor);
            Assert.True(cached.Room.Pending);
        }

        if (bytePressure)
        {
            var budget = fixture.Services.GetRequiredService<OcsBlobBudget>();
            budget.Return(budget.Rent(capacity));
        }
        else
        {
            for (int i = 0; i < OcsRoomRegistry.MaxRooms; i++)
            {
                var other = head with { ResourceId = Guid.NewGuid() };
                using var lease = await registry.EnterAsync(other.ResourceId, default);
                var otherTicket = new OcsTicket(Guid.NewGuid(), other.ResourceId, other.LifecycleGeneration, TestActor.Value,
                    other.Security.AuthorizationPolicy, "", "", DateTimeOffset.UtcNow.AddMinutes(5));
                Assert.NotNull(lease.Room.Join(other, otherTicket, "other", null, existing: false));
            }
        }

        using (var cleared = await registry.EnterAsync(resource, default))
        {
            Assert.Null(cleared.Room.Cursor);
            Assert.True(cleared.Room.IsEmpty);
        }
        var (recovered, blobs) = await GetRevisionAsync(ocs, ticket, writer, PollControl(baseline));
        AssertOverlay(pending, recovered, parts);
        AssertBlobs(blobs, parts);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task Response_limit_includes_all_headers_blob_names_and_the_terminator(bool fits)
    {
        await using var source = await Fixture.StartAsync();
        using var owner = source.Client("writer");
        using var sourceOcs = source.Client();
        var ticket = await source.GetTicketAsync(owner);
        var session = await JoinAsync(sourceOcs, ticket);
        using var sourceRequest = RevisionRequest(ticket, session);
        using var sourceResponse = await sourceOcs.SendAsync(sourceRequest);
        var (_, sourceBlobs) = await ReadReplyAsync(sourceResponse);
        Assert.NotEmpty(sourceBlobs);
        long length = sourceResponse.Content.Headers.ContentLength!.Value;

        await using var limited = await Fixture.StartAsync(shared: source,
            configure: options => options.MaxRequestBytes = fits ? length : length - 1);
        using var ocs = limited.Client();
        using var request = RevisionRequest(ticket, session);
        if (fits)
        {
            using var response = await ocs.SendAsync(request);
            await ReadReplyAsync(response);
            Assert.Equal(await sourceResponse.Content.ReadAsByteArrayAsync(), await response.Content.ReadAsByteArrayAsync());
        }
        else
        {
            await AssertRejectedAsync(ocs, request, HttpStatusCode.RequestEntityTooLarge);
            var (_, blobs) = await GetRevisionAsync(ocs, ticket, session, """{"BlobOptions":{"NoBlobsInResponse":true}}""");
            Assert.Empty(blobs);
        }
    }

    [Fact]
    public async Task Oversize_control_response_returns_a_clean_413_without_session_headers()
    {
        await using var source = await Fixture.StartAsync();
        using var owner = source.Client("writer");
        var ticket = await source.GetTicketAsync(owner);
        await using var limited = await Fixture.StartAsync(shared: source, configure: options => options.MaxRequestBytes = 128);
        using var ocs = limited.Client();
        using var request = JoinRequest(ticket);
        await AssertRejectedAsync(ocs, request, HttpStatusCode.RequestEntityTooLarge);
        using var normal = source.Client();
        using var retry = JoinRequest(ticket, "different-client");
        using var response = await normal.SendAsync(retry);
        var (joined, _) = await ReadReplyAsync(response);
        Assert.Equal(1, joined.GetProperty("ConnectedClientCount").GetInt32());
    }

    [Fact]
    public async Task Discovery_pressure_neither_evicts_rooms_nor_consumes_upload_pages()
    {
        var clock = new TicketClock();
        var provider = TestStorage.Memory();
        var word = Assert.IsType<DocumentHead>(await new CellBridgeDocumentService(provider)
            .CreateAsync(WordPath, MinimalDocx.Create(), TestActor.Value));
        using var rooms = new OcsRoomRegistry(clock);
        var budget = new OcsBlobBudget(rooms, capacity: 1024);
        var scratch = new OcsBlobBudget(capacity: 4096);
        using var package = new OcsPackage(provider, budget, scratch);
        var ticket = new OcsTicket(Guid.NewGuid(), word.ResourceId, word.LifecycleGeneration, TestActor.Value,
            word.Security.AuthorizationPolicy, "", "", clock.Now.AddMinutes(5));
        using (var first = await rooms.EnterAsync(word.ResourceId, default))
            Assert.NotNull(first.Room.Join(word, ticket, "writer", null, existing: false));
        var pages = scratch.Rent(4096);
        try
        {
            Assert.False(await package.CanOpenAsync(word, default));
            budget.Return(budget.Rent(1024));
            using var cached = await rooms.EnterAsync(word.ResourceId, default);
            Assert.Equal(1, cached.Room.Count);
        }
        finally { scratch.Return(pages); }
        Assert.True(await package.CanOpenAsync(word, default));
    }

    [Fact]
    public async Task Word_and_PowerPoint_discovery_work_with_the_room_pool_exhausted()
    {
        var provider = TestStorage.Memory();
        var documents = new CellBridgeDocumentService(provider);
        var word = Assert.IsType<DocumentHead>(await documents.CreateAsync(WordPath, MinimalDocx.Create(), TestActor.Value));
        var slides = Assert.IsType<DocumentHead>(await documents.CreateAsync(PresentationPath, CreateOcsPresentation(), TestActor.Value));
        const int roomPoolSize = 64 * 1024;
        var budget = new OcsBlobBudget(capacity: roomPoolSize);
        using var package = new OcsPackage(provider, budget);
        var full = budget.Rent(roomPoolSize);
        try
        {
            Assert.True(await package.CanOpenAsync(word, default));
            Assert.True(await package.CanOpenAsync(slides, default));
            await Assert.ThrowsAsync<OcsCapacityException>(() => package.ReadManifestAsync(word, default).AsTask());
            await Assert.ThrowsAsync<OcsCapacityException>(() => package.ReadManifestAsync(slides, default).AsTask());
        }
        finally { budget.Return(full); }

        using var wordManifest = await package.ReadManifestAsync(word, default);
        using var slidesManifest = await package.ReadManifestAsync(slides, default);
        Assert.NotNull(wordManifest.Word);
        Assert.NotNull(slidesManifest.Presentation);
    }
}
