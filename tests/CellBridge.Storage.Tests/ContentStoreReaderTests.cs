using System.Collections.Immutable;
using System.Security.Cryptography;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.TestFixtures;

namespace CellBridge.Storage.Tests;

public sealed class ContentStoreReaderTests
{
    [Fact]
    public async Task StagingReadsOneBlockAheadAndKeepsThePendingWriteIntact()
    {
        byte[] source = [1, 2, 3, 4, 5, 6, 7, 8, 9];
        var handle = Handle(source);
        var store = new TestContent(source);
        using var output = new DelayedWriteStream();
        await using var staging = new ContentBatchStaging(output, new byte[8]);
        var read = store.StageVerifiedAsync(handle, staging, default).AsTask();
        try
        {
            Assert.False(read.IsCompleted);
            Assert.Equal(1, output.WriteCount);
            Assert.Equal(8, store.LastStream!.ReadCalls);
            Assert.Throws<StorageCorruptionException>(() => staging.OffsetOf(handle));
        }
        finally { output.Release.SetResult(); }
        await read;
        Assert.True(store.LastStream.Disposed);
        Assert.Throws<StorageCorruptionException>(() => staging.OffsetOf(handle));
        await staging.CompleteAsync(default);
        Assert.Equal(0, staging.OffsetOf(handle));
        Assert.Equal(3, output.WriteCount);
        Assert.Equal(source, output.ToArray());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task FailedStagingDrainsAnOutstandingWriteBeforeTheBufferCanBeReused(bool cancel)
    {
        using var output = new DelayedWriteStream();
        using var cancellation = new CancellationTokenSource();
        var handle = Handle([1, 2, 3, 4, 5, 6]);
        var staging = new ContentBatchStaging(output, new byte[8]);
        await staging.AppendAsync(handle, 0, new byte[] { 1, 2, 3, 4 }, default);
        var next = await staging.GetBufferAsync(2, cancellation.Token);
        try
        {
            Assert.Equal(1, output.WriteCount);
            next.Span.Fill(9);
            if (cancel)
            {
                cancellation.Cancel();
                await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
                    staging.AppendAsync(handle, 4, next[..2], cancellation.Token).AsTask());
            }
            else
                await Assert.ThrowsAsync<StorageCorruptionException>(() =>
                    staging.AppendAsync(handle, 4, next[..2], default).AsTask());
            Assert.Throws<StorageCorruptionException>(() => staging.OffsetOf(handle));
        }
        finally
        {
            var dispose = staging.DisposeAsync().AsTask();
            try { Assert.False(dispose.IsCompleted); }
            finally { output.Release.SetResult(); }
            await dispose;
        }
        if (cancel) Assert.Empty(output.ToArray());
        else Assert.Equal(new byte[] { 1, 2, 3, 4 }, output.ToArray());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task DisposalPreservesThePrimaryFailureWhenAPendingWriteAlsoFails(bool cancel)
    {
        using var output = new DelayedWriteStream();
        using var cancellation = new CancellationTokenSource();
        async Task FailRead()
        {
            await using var staging = new ContentBatchStaging(output, new byte[8]);
            var handle = Handle([1, 2, 3, 4, 5]);
            await staging.AppendAsync(handle, 0, new byte[] { 1, 2, 3, 4 }, default);
            var next = await staging.GetBufferAsync(1, cancellation.Token);
            Assert.Equal(1, output.WriteCount);
            output.Release.SetException(new IOException("secondary write failure"));
            if (cancel) cancellation.Cancel();
            await staging.AppendAsync(handle, 4, next[..1], cancellation.Token);
        }

        if (cancel)
        {
            var error = await Assert.ThrowsAnyAsync<OperationCanceledException>(FailRead);
            Assert.Equal(cancellation.Token, error.CancellationToken);
        }
        else await Assert.ThrowsAsync<StorageCorruptionException>(FailRead);
    }

    [Theory]
    [InlineData(4)]
    [InlineData(8)]
    public async Task StagingDoesNotExposeVerifiedOffsetsWhenAPendingOrFinalWriteFails(int length)
    {
        var bytes = new byte[length];
        var handle = Handle(bytes);
        using var output = new DelayedWriteStream();
        await using var staging = new ContentBatchStaging(output, new byte[8]);
        await new TestContent(bytes).StageVerifiedAsync(handle, staging, default);
        output.Release.SetException(new IOException("write failed"));
        await Assert.ThrowsAsync<IOException>(() => staging.CompleteAsync(default).AsTask());
        Assert.Throws<StorageCorruptionException>(() => staging.OffsetOf(handle));
        Assert.Equal(1, output.WriteCount);
    }

    [Fact]
    public async Task InMemoryPublicAndVerifiedReadsBothRejectAnIncorrectDigest()
    {
        var store = new InMemoryContentStore();
        var handle = await store.WriteAsync(new MemoryStream([1, 2, 3]));
        var invalid = handle with { Sha256 = new string('0', 64) };
        Assert.IsAssignableFrom<IContentVerificationSource>(store);
        await Assert.ThrowsAsync<StorageCorruptionException>(() => store.OpenReadAsync(invalid).AsTask());
        await Assert.ThrowsAsync<StorageCorruptionException>(() => store.ReadVerifiedAsync(invalid).AsTask());
        Assert.Equal(new byte[] { 1, 2, 3 }, await store.ReadVerifiedAsync(handle));
    }

    [Fact]
    public async Task HealthProbeRejectsOverlongProviderOutputAfterOneExtraByteAndDisposesSource()
    {
        var store = new TestContent([67, 66, 99, 100], writeHandle: Handle([67, 66]));
        var provider = StorageTestDocuments.Memory(store);
        await Assert.ThrowsAsync<StorageCorruptionException>(() => provider.CheckHealthAsync().AsTask());
        Assert.True(store.LastStream!.Disposed);
        Assert.Equal(3, store.LastStream.ReadCalls);
    }

    [Fact]
    public async Task HealthProbeRejectsOversizedDeclaredHandleBeforeOpeningSource()
    {
        var store = new TestContent([], writeHandle: Handle([67, 66]) with { Length = 3 });
        var provider = StorageTestDocuments.Memory(store);
        await Assert.ThrowsAsync<StorageQuotaExceededException>(() => provider.CheckHealthAsync().AsTask());
        Assert.Null(store.LastStream);
    }

    [Fact]
    public async Task VerifiedReaderHandlesShortReadsWithoutConsultingStreamLengthAndDisposesSource()
    {
        byte[] bytes = [1, 2, 3, 4, 5];
        var store = new TestContent(bytes);
        Assert.Equal(bytes, await store.ReadVerifiedAsync(Handle(bytes)));
        Assert.True(store.LastStream!.Disposed);
        Assert.Equal(6, store.LastStream.ReadCalls);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public async Task VerifiedReaderRejectsTruncatedOverlongAndWrongHashContent(int mode)
    {
        byte[] expected = [1, 2, 3];
        byte[] actual = mode switch { 0 => [1, 2], 1 => [1, 2, 3, 4, 5], _ => [3, 2, 1] };
        var store = new TestContent(actual);
        await Assert.ThrowsAsync<StorageCorruptionException>(() => store.ReadVerifiedAsync(Handle(expected)).AsTask());
        Assert.True(store.LastStream!.Disposed);
        Assert.True(store.LastStream.ReadCalls <= 4);
    }

    [Theory]
    [InlineData(-1L)]
    [InlineData(long.MaxValue)]
    public async Task InvalidLengthsFailBeforeOpeningOrAllocatingContent(long length)
    {
        var store = new TestContent([]);
        await Assert.ThrowsAsync<StorageCorruptionException>(() => store.ReadVerifiedAsync(Handle([]) with { Length = length }).AsTask());
        Assert.Null(store.LastStream);
    }

    [Fact]
    public async Task AdmissionLimitAndPreCancellationFailBeforeOpeningContent()
    {
        var store = new TestContent([]);
        await Assert.ThrowsAsync<StorageQuotaExceededException>(() => store.ReadVerifiedAsync(Handle([1, 2]), 1).AsTask());
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            store.ReadVerifiedAsync(Handle([]), cancellationToken: new(true)).AsTask());
        Assert.Null(store.LastStream);
    }

    [Fact]
    public async Task CancellationDuringShortReadsDisposesSource()
    {
        using var cancellation = new CancellationTokenSource();
        var store = new TestContent([1, 2, 3], cancellation);
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            store.ReadVerifiedAsync(Handle([1, 2, 3]), cancellationToken: cancellation.Token).AsTask());
        Assert.True(store.LastStream!.Disposed);
    }

    [Fact]
    public async Task EmptyContentStillVerifiesHashAndEof()
    {
        Assert.Empty(await new TestContent([]).ReadVerifiedAsync(Handle([])));
        await Assert.ThrowsAsync<StorageCorruptionException>(() => new TestContent([1]).ReadVerifiedAsync(Handle([])).AsTask());
    }

    [Fact]
    public async Task RestoreRejectsConflictingAliasesBeforeOpeningContent()
    {
        var content = new InMemoryContentStore();
        var state = await new DocumentStore().Put("/aliases.docx", MinimalDocx.Create()).CaptureAsync(content);
        var file = state.Partitions.Single(p => p.Kind == 0);
        var conflicting = file.Content with { Length = file.Content.Length + 1 };
        state = state with { Partitions = state.Partitions.Select(p => p.Kind == 0 ? p with { Content = conflicting } : p).ToImmutableArray() };
        var store = new TestContent([]);
        await Assert.ThrowsAsync<StorageCorruptionException>(() => StoredDocument.RestoreAsync(state, store).AsTask());
        Assert.Null(store.LastStream);
    }

    [Fact]
    public async Task RestoreRejectsDifferentVerifiedDocumentAndPartitionContent()
    {
        var content = new InMemoryContentStore();
        var state = await new DocumentStore().Put("/mismatched-content.docx", MinimalDocx.Create()).CaptureAsync(content);
        var replacementBytes = await content.ReadVerifiedAsync(state.Content);
        replacementBytes[0] ^= 0xff;
        using var source = new MemoryStream(replacementBytes, writable: false);
        var replacement = await content.WriteAsync(source);

        await Assert.ThrowsAsync<StorageCorruptionException>(() => StoredDocument.RestoreAsync(
            state with { Content = replacement }, content).AsTask());
    }

    [Fact]
    public async Task RestoredDocumentAndPartitionContentViewsRemainDefensiveCopies()
    {
        var expected = MinimalDocx.Create();
        var content = new InMemoryContentStore();
        var state = await new DocumentStore().Put("/restore-ownership.docx", expected).CaptureAsync(content);
        var restored = await StoredDocument.RestoreAsync(state, content);
        var documentView = restored.Content;
        var partitionView = restored.FilePartition.Content;
        documentView[0] ^= 0xff;
        partitionView[0] ^= 0xff;

        Assert.Equal(expected, restored.Content);
        Assert.Equal(expected, restored.FilePartition.Content);
        Assert.Equal(expected, restored.FilePartition.FileGraph.Materialize());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task RetryRejectsHashedMalformedOrTrailingResponseBytesWithoutPublishing(bool malformed)
    {
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var state = (await service.CreateAsync("/receipt.docx", MinimalDocx.Create(), TestActor.Value))!;
        var request = StorageTests.Fixture("save-first");
        StorageTests.Rebase(request, await StorageTestDocuments.GraphAsync(service, state));
        var saved = await service.ExecuteAsync(state.ResourceId, DocumentPartitionKind.FileContents, request,
            new Dictionary<string, string>(), TestActor.Value);
        var receipt = Assert.Single((await provider.Documents.ExportDocumentAsync(state.ResourceId))!.Receipts);
        var response = await provider.Content.ReadVerifiedAsync(receipt.Response!);
        using var appended = new MemoryStream(malformed ? [1, 2, 3] : [..response, 0xff]);
        var corrupted = await provider.Content.WriteAsync(appended);
        var corruptProvider = new StorageProvider(new CorruptReceipt(provider.Documents, corrupted), provider.Content);
        service = new(corruptProvider);
        var before = await provider.Documents.FindAsync(new DocumentIdentity.Resource(state.ResourceId));
        var error = await Assert.ThrowsAsync<StorageCorruptionException>(() => service.ExecuteAsync(state.ResourceId,
            DocumentPartitionKind.FileContents, request, new Dictionary<string, string>(), TestActor.Value).AsTask());
        if (malformed) Assert.NotNull(error.InnerException);
        Assert.Equal(before, await provider.Documents.FindAsync(new DocumentIdentity.Resource(state.ResourceId)));
    }

    private sealed class CorruptReceipt(IDocumentRepository inner, ContentHandle response) : RepositoryTestProxy(inner)
    {
        public override async ValueTask<SaveReceiptRead?> ReadReceiptAsync(Guid id, SaveOperationIdentity operation, CancellationToken ct = default)
        {
            var read = await Inner.ReadReceiptAsync(id, operation, ct);
            return read?.Receipt is { } receipt ? read with { Receipt = receipt with { Response = response } } : read;
        }
    }

    private static ContentHandle Handle(byte[] bytes) => new("key", bytes.LongLength, Convert.ToHexStringLower(SHA256.HashData(bytes)));

    private sealed class DelayedWriteStream : MemoryStream
    {
        public TaskCompletionSource Release { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public int WriteCount { get; private set; }

        public override async ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default)
        {
            WriteCount++;
            await Release.Task;
            await base.WriteAsync(buffer, cancellationToken);
        }
    }

    private sealed class TestContent(byte[] bytes, CancellationTokenSource? cancellation = null,
        ContentHandle? writeHandle = null) : IContentStore
    {
        public bool Durable => false;
        public bool Shared => false;
        public ShortReadStream? LastStream { get; private set; }
        public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default)
            => writeHandle is null ? throw new NotSupportedException() : ValueTask.FromResult(writeHandle);
        public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default)
            => ValueTask.FromResult<Stream>(LastStream = new(bytes, cancellation));
    }

    private sealed class ShortReadStream(byte[] bytes, CancellationTokenSource? cancellation) : Stream
    {
        private int _position;
        public bool Disposed { get; private set; }
        public int ReadCalls { get; private set; }
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new InvalidOperationException("Length must not be consulted.");
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
        {
            ReadCalls++;
            int count = Math.Min(1, Math.Min(buffer.Length, bytes.Length - _position));
            bytes.AsMemory(_position, count).CopyTo(buffer);
            _position += count;
            cancellation?.Cancel();
            return ValueTask.FromResult(count);
        }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override void Flush() => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) { Disposed = true; base.Dispose(disposing); }
    }
}
