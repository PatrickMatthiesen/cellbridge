using System.Net;
using System.Text.Json;
using CellBridge.AspNetCore;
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
    public async Task Cold_revision_poll_reselects_the_manifest_after_another_host_checkpoints()
    {
        var backing = TestStorage.Memory();
        var content = new PausingManifestContent(backing.Content);
        var storage = new StorageProvider(backing.Documents, content, backing.Limits);
        var protection = new EphemeralDataProtectionProvider();
        var workbook = MinimalXlsx.Create();
        // A legacy ZIP index requires reading the selected package's parts to build the manifest.
        var head = Assert.IsType<DocumentHead>(await new CellBridgeDocumentService(storage)
            .CreateAsync(WorkbookPath, workbook, TestActor.Value));
        Assert.Null(head.Package.ZipCollaborationIdsSha256);

        var builder = WebApplication.CreateBuilder();
        builder.WebHost.UseTestServer();
        TestActor.Register(builder.Services);
        builder.Services.AddCellBridge(storage, requireDurability: false, configure: options => options.PublicOrigin = Origin);
        builder.Services.AddSingleton<IDataProtectionProvider>(protection);
        var app = builder.Build();
        await using var writerHost = new Fixture(app, new(storage, protection, head, workbook));
        app.UseAuthentication();
        app.UseAuthorization();
        app.MapCellBridge();
        await app.StartAsync();
        await using var coldHost = await Fixture.StartAsync(shared: writerHost);
        using var owner = writerHost.Client("writer");
        using var writerOcs = writerHost.Client();
        using var coldOcs = coldHost.Client();
        await using var excel = await OpenExcelWriterAsync(owner);
        var ticket = await writerHost.GetTicketAsync(owner);
        var writer = await JoinAsync(writerOcs, ticket, excel.ClientId.ToString("B"));
        var (initial, _) = await GetRevisionAsync(writerOcs, ticket, writer);
        var prefix = Guid.NewGuid();
        var (live, _) = await AcceptPendingCellEditAsync(writerOcs, ticket, writer, initial.GetProperty("NewRevisionId"), prefix);

        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(30));
        using var request = RevisionRequest(ticket, writer);
        content.PauseNextRead();
        var poll = coldOcs.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, timeout.Token);
        JsonElement checkpoint;
        try
        {
            await content.ReadStarted.WaitAsync(timeout.Token);
            using (await coldHost.Services.GetRequiredService<OcsRoomRegistry>().EnterAsync(head.ResourceId, timeout.Token))
                Assert.False(poll.IsCompleted);
            checkpoint = await SendPendingCellCheckpointAsync(writerOcs, ticket, writer, live, prefix);
        }
        finally { content.Resume(); }

        using var response = await poll;
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        var (revision, blobs) = await ReadReplyAsync(response);
        Assert.True(JsonElement.DeepEquals(checkpoint, revision.GetProperty("NewRevisionId")));
        var published = await owner.GetByteArrayAsync(WorkbookPath);
        AssertWorkbookBlob(revision, blobs, ReadZipMember(published, WorkbookPart));
        Assert.NotEqual(GetWorkbookValue(initial).GetProperty("BlobReference").GetString(),
            GetWorkbookValue(revision).GetProperty("BlobReference").GetString());
    }

    private sealed class PausingManifestContent(IContentStore backing) : IContentStore
    {
        private readonly TaskCompletionSource readStarted = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource resume = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private int pauseNextRead;

        public bool Durable => backing.Durable;
        public bool Shared => backing.Shared;
        internal Task ReadStarted => readStarted.Task;
        internal void PauseNextRead() => Volatile.Write(ref pauseNextRead, 1);
        internal void Resume() => resume.SetResult();

        public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default) =>
            Interlocked.Exchange(ref pauseNextRead, 0) == 1
                ? OpenAfterResumeAsync(handle, cancellationToken) : backing.OpenReadAsync(handle, cancellationToken);

        private async ValueTask<Stream> OpenAfterResumeAsync(ContentHandle handle, CancellationToken ct)
        {
            readStarted.SetResult();
            await resume.Task.WaitAsync(ct);
            return await backing.OpenReadAsync(handle, ct);
        }

        public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default) =>
            backing.WriteAsync(source, cancellationToken);
    }
}
