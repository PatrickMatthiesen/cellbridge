using System.IO.Compression;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    public sealed class OcsEligibilityCacheTests
    {
        [Fact]
        public async Task PowerPoint_answers_eligibility_from_the_package_without_content_reads()
        {
            var backing = TestStorage.Memory();
            var unsupported = await CreateAsync(backing, 1, ".pptx", OfficeDocumentTemplates.CreatePowerPointPresentation(),
                enableOfficeCollaboration: true);
            var supported = await CreateAsync(backing, 2, ".pptx", CreateOcsPresentation(), enableOfficeCollaboration: true);
            Assert.Equal(false, unsupported.Package.OcsPresentationSupported);
            Assert.Equal(true, supported.Package.OcsPresentationSupported);
            var (storage, content) = TrackReads(backing);
            var budget = new OcsBlobBudget();
            using var package = new OcsPackage(storage, budget);

            Assert.False(await package.CanOpenAsync(unsupported, CancellationToken.None));
            Assert.True(await package.CanOpenAsync(supported, CancellationToken.None));
            await Assert.ThrowsAsync<OcsUnsupportedException>(() => package.ReadManifestAsync(unsupported, default).AsTask());
            Assert.Equal(0, content.Reads);
            Assert.Equal(0, budget.ReservedBytes);
        }

        [Fact]
        public async Task Legacy_PowerPoint_caches_rejection_for_a_deck_without_creation_ids()
        {
            var backing = TestStorage.Memory();
            var head = await CreateAsync(backing, 1, ".pptx", OfficeDocumentTemplates.CreatePowerPointPresentation(),
                enableOfficeCollaboration: false);
            Assert.Null(head.Package.OcsPresentationSupported);
            var (storage, content) = TrackReads(backing);
            using var package = new OcsPackage(storage, new());

            Assert.False(await package.CanOpenAsync(head, default));
            int reads = content.Reads;
            Assert.True(reads > 0);
            Assert.False(await package.CanOpenAsync(head, default));
            Assert.Equal(reads, content.Reads);
        }

        [Fact]
        public async Task Legacy_PowerPoint_manifest_reuses_discovered_aliases()
        {
            var backing = TestStorage.Memory();
            var head = await CreateAsync(backing, 1, ".pptx", CreateOcsPresentation(), enableOfficeCollaboration: false);
            Assert.Null(head.Package.OcsPresentationSupported);
            var scratch = new OcsBlobBudget(capacity: 64 * 1024);
            using var package = new OcsPackage(backing, new(), scratch);
            Assert.True(await package.CanOpenAsync(head, default));
            Assert.Equal(0, scratch.ReservedBytes);

            // A second read of the mapping parts for alias discovery would need scratch pages.
            var reserved = scratch.Rent(64 * 1024);
            try
            {
                using var manifest = await package.ReadManifestAsync(head, default);
                Assert.Contains(WireSlide, manifest.Entries.Keys);
                Assert.DoesNotContain(PresentationSlide, manifest.Entries.Keys);
            }
            finally { scratch.Return(reserved); }
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public async Task Eligibility_retries_after_budget_storage_and_cancellation_failures(bool word)
        {
            var backing = TestStorage.Memory();
            var head = word ? await CreateAsync(backing, 1, ".docx", MinimalDocx.Create()) :
                await CreateAsync(backing, 1, ".pptx", CreateOcsPresentation(), enableOfficeCollaboration: false);
            if (!word) Assert.Null(head.Package.OcsPresentationSupported);
            var (storage, content) = TrackReads(backing);
            var budget = new OcsBlobBudget();
            var scratch = new OcsBlobBudget();
            using var package = new OcsPackage(storage, budget, scratch);

            content.OnNextRead = _ => throw new OcsCapacityException();
            Assert.False(await package.CanOpenAsync(head, CancellationToken.None));
            Assert.Equal(0, budget.ReservedBytes);
            Assert.Equal(0, scratch.ReservedBytes);
            content.OnNextRead = _ => throw new InvalidDataException("Transient package read failure.");
            Assert.False(await package.CanOpenAsync(head, CancellationToken.None));
            Assert.Equal(0, budget.ReservedBytes);
            Assert.Equal(0, scratch.ReservedBytes);
            content.OnNextRead = _ => throw new StorageUnavailableException("Storage is unavailable.");
            await Assert.ThrowsAsync<StorageUnavailableException>(() => package.CanOpenAsync(head, CancellationToken.None).AsTask());
            Assert.Equal(0, budget.ReservedBytes);
            Assert.Equal(0, scratch.ReservedBytes);
            using var canceled = new CancellationTokenSource();
            content.OnNextRead = ct =>
            {
                canceled.Cancel();
                ct.ThrowIfCancellationRequested();
                return ValueTask.CompletedTask;
            };
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => package.CanOpenAsync(head, canceled.Token).AsTask());
            Assert.Equal(0, budget.ReservedBytes);
            Assert.Equal(0, scratch.ReservedBytes);
            Assert.True(await package.CanOpenAsync(head, CancellationToken.None));
            if (!word)
            {
                int reads = content.Reads;
                Assert.True(await package.CanOpenAsync(head, CancellationToken.None));
                Assert.Equal(reads, content.Reads);
            }
            Assert.Equal(0, scratch.ReservedBytes);
            package.Dispose();
            Assert.Equal(0, budget.ReservedBytes);
        }

        [Fact]
        public async Task Word_reuses_the_parsed_document_and_layout_once_for_each_resource()
        {
            var backing = TestStorage.Memory();
            var bytes = MinimalDocx.Create();
            var first = await CreateAsync(backing, 31, ".docx", bytes);
            var second = await CreateAsync(backing, 47, ".docx", bytes);
            Assert.Equal(first.Package.ZipIndexSha256, second.Package.ZipIndexSha256);
            var (storage, content) = TrackReads(backing);
            var budget = new OcsBlobBudget();
            var scratch = new OcsBlobBudget();
            using var package = new OcsPackage(storage, budget, scratch);
            Assert.True(await package.CanOpenAsync(first, CancellationToken.None));
            Assert.True(await package.CanOpenAsync(second, CancellationToken.None));
            Assert.Equal(0, scratch.ReservedBytes);
            Assert.Equal(0, budget.ReservedBytes);
            int reads = content.Reads;
            Assert.True(reads > 0);

            await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
                package.ReadManifestAsync(first, new CancellationToken(true)).AsTask());
            using (var firstManifest = await package.ReadManifestAsync(first, CancellationToken.None))
            using (var secondManifest = await package.ReadManifestAsync(second, CancellationToken.None))
            {
                Assert.Equal(reads, content.Reads);
                Assert.True(budget.ReservedBytes > 0);
                Assert.Equal(0, scratch.ReservedBytes);
                Assert.Equal(31u, ReadDocumentId(firstManifest));
                Assert.Equal(47u, ReadDocumentId(secondManifest));
                using var another = await package.ReadManifestAsync(first, CancellationToken.None);
                Assert.True(content.Reads > reads);
                Assert.NotSame(firstManifest.Word, another.Word);
                Assert.Equal(31u, ReadDocumentId(another));

                var openBytes = budget.ReservedBytes;
                package.Dispose();
                Assert.Equal(openBytes, budget.ReservedBytes);
            }
            Assert.Equal(0, budget.ReservedBytes);
        }

        [Theory]
        [InlineData(17, 0)]
        [InlineData(5, 900 * 1024)]
        public async Task Word_evicts_the_oldest_prepared_document_when_the_count_or_source_budget_is_full(
            int count, int paddingBytes)
        {
            var backing = TestStorage.Memory();
            var (storage, content) = TrackReads(backing);
            var budget = new OcsBlobBudget();
            var clock = new CacheClock();
            using var catalog = new OcsWordCatalog(storage, new(), budget, clock);
            var bytes = paddingBytes == 0 ? MinimalDocx.Create() : CreateDocxWithPaddedSettings(paddingBytes);
            var heads = new DocumentHead[count];
            for (int i = 0; i < heads.Length; i++)
            {
                heads[i] = await CreateAsync(backing, i + 1, ".docx", bytes);
                Assert.True(await catalog.CanOpenAsync(heads[i], CancellationToken.None));
                clock.Advance(TimeSpan.FromMilliseconds(1));
            }

            int reads = content.Reads;
            Assert.True(await catalog.CanOpenAsync(heads[0], CancellationToken.None));
            using (await catalog.OpenAsync(heads[1], CancellationToken.None)) Assert.Equal(reads, content.Reads);
            using (await catalog.OpenAsync(heads[^1], CancellationToken.None)) Assert.Equal(reads, content.Reads);
            using (await catalog.OpenAsync(heads[0], CancellationToken.None)) Assert.True(content.Reads > reads);
            Assert.Equal(0, budget.ReservedBytes);
        }

        [Fact]
        public async Task Word_reuses_preparation_for_delayed_joins_and_expires_it_after_one_minute()
        {
            var backing = TestStorage.Memory();
            var (storage, content) = TrackReads(backing);
            var clock = new CacheClock();
            using var catalog = new OcsWordCatalog(storage, new(), new(), clock);
            var bytes = MinimalDocx.Create();
            var oldest = await CreateAsync(backing, 1, ".docx", bytes);
            var latest = await CreateAsync(backing, 2, ".docx", bytes);
            Assert.True(await catalog.CanOpenAsync(oldest, CancellationToken.None));
            clock.Advance(TimeSpan.FromSeconds(1));
            Assert.True(await catalog.CanOpenAsync(latest, CancellationToken.None));

            clock.Advance(TimeSpan.FromSeconds(58));
            int reads = content.Reads;
            Assert.True(await catalog.CanOpenAsync(oldest, CancellationToken.None));
            Assert.Equal(reads, content.Reads);
            clock.Advance(TimeSpan.FromSeconds(1));
            using (await catalog.OpenAsync(latest, CancellationToken.None)) Assert.Equal(reads, content.Reads);
            using (await catalog.OpenAsync(oldest, CancellationToken.None)) Assert.True(content.Reads > reads);
        }

        [Fact]
        public async Task Word_releases_pages_on_duplicate_preparation_and_failed_cold_opens()
        {
            var backing = TestStorage.Memory();
            var bytes = MinimalDocx.Create();
            var head = await CreateAsync(backing, 1, ".docx", bytes);
            var (storage, content) = TrackReads(backing);
            var budget = new OcsBlobBudget();
            var scratch = new OcsBlobBudget();
            var clock = new CacheClock();
            using var catalog = new OcsWordCatalog(storage, scratch, budget, clock);
            using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
            var blocked = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            var resume = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            content.OnNextRead = async ct =>
            {
                blocked.SetResult();
                await resume.Task.WaitAsync(ct);
            };
            var pending = catalog.CanOpenAsync(head, timeout.Token).AsTask();
            try
            {
                await blocked.Task.WaitAsync(timeout.Token);
                Assert.True(await catalog.CanOpenAsync(head, timeout.Token));
                // The first result expires before the paused preparation finishes.
                clock.Advance(TimeSpan.FromMinutes(1));
            }
            finally { resume.SetResult(); }
            Assert.True(await pending);

            var preparedReads = content.Reads;
            using (await catalog.OpenAsync(head, timeout.Token)) Assert.True(budget.ReservedBytes > 0);
            Assert.Equal(preparedReads, content.Reads);
            Assert.Equal(0, budget.ReservedBytes);
            Assert.Equal(0, scratch.ReservedBytes);

            content.OnNextRead = _ => throw new OcsCapacityException();
            await Assert.ThrowsAsync<OcsCapacityException>(() => catalog.OpenAsync(head, timeout.Token).AsTask());
            Assert.Equal(0, budget.ReservedBytes);

            using var canceled = new CancellationTokenSource();
            content.OnNextRead = ct =>
            {
                canceled.Cancel();
                ct.ThrowIfCancellationRequested();
                return ValueTask.CompletedTask;
            };
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => catalog.OpenAsync(head, canceled.Token).AsTask());
            Assert.Equal(0, budget.ReservedBytes);

            content.OnNextRead = _ => throw new InvalidDataException("Transient package read failure.");
            await Assert.ThrowsAsync<InvalidDataException>(() => catalog.OpenAsync(head, timeout.Token).AsTask());
            Assert.Equal(0, scratch.ReservedBytes);
            int reads = content.Reads;
            Assert.True(await catalog.CanOpenAsync(head, timeout.Token));
            Assert.Equal(reads, content.Reads);
            using (await catalog.OpenAsync(head, timeout.Token)) Assert.True(content.Reads > reads);
            Assert.Equal(0, budget.ReservedBytes);
        }

        [Fact]
        public async Task Word_releases_pages_when_preparation_completes_after_catalog_disposal()
        {
            var backing = TestStorage.Memory();
            var head = await CreateAsync(backing, 1, ".docx", MinimalDocx.Create());
            var (storage, content) = TrackReads(backing);
            var budget = new OcsBlobBudget();
            using var catalog = new OcsWordCatalog(storage, budget, new());
            content.OnNextRead = _ =>
            {
                catalog.Dispose();
                return ValueTask.CompletedTask;
            };

            await Assert.ThrowsAsync<ObjectDisposedException>(() => catalog.CanOpenAsync(head, CancellationToken.None).AsTask());
            Assert.Equal(0, budget.ReservedBytes);
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public async Task Word_reply_keeps_its_pages_after_room_cleanup_until_delivery_or_cancellation(bool canceled)
        {
            var backing = TestStorage.Memory();
            var head = await CreateAsync(backing, 1, ".docx", MinimalDocx.Create());
            var budget = new OcsBlobBudget();
            using var package = new OcsPackage(backing, budget);
            var room = new OcsRoom();
            room.InstallManifest(await package.ReadManifestAsync(head, default));
            var expected = room.Main[OcsWord.Body];
            var reply = OcsPackage.Select(room, [new(OcsWord.Body, [expected])], new(), new { }, default);
            room.Clear();
            Assert.True(budget.ReservedBytes > 0);

            if (canceled)
            {
                await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
                    package.OpenAsync(reply, head, new CancellationToken(true)).AsTask());
            }
            else
            {
                var opened = await package.OpenAsync(reply, head, default);
                await using var lease = opened.Lease;
                await using var stream = await Assert.Single(opened.Blobs).OpenReadAsync(default);
                Assert.Equal(expected.BlobSize, stream.Length);
                var hash = new OcsBlobHash();
                var buffer = new byte[4096];
                int count;
                while ((count = await stream.ReadAsync(buffer)) > 0) hash.Append(buffer.AsSpan(0, count));
                Assert.Equal(expected.BlobReference, hash.Finish());
            }
            Assert.Equal(0, budget.ReservedBytes);
        }

        private static byte[] CreateDocxWithPaddedSettings(int paddingBytes)
        {
            using var stream = new MemoryStream();
            stream.Write(MinimalDocx.Create());
            using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
            using (var entry = zip.GetEntry("word/settings.xml")!.Open())
            {
                entry.Seek(0, SeekOrigin.End);
                using var writer = new StreamWriter(entry);
                writer.Write($"<!--{new string('x', paddingBytes)}-->");
            }
            return stream.ToArray();
        }

        private static async Task<DocumentHead> CreateAsync(StorageProvider provider, int id, string extension, byte[] bytes,
            bool enableOfficeCollaboration = false)
        {
            var documents = new CellBridgeDocumentService(provider)
            {
                OfficeCollaborationOptions = new() { EnableOfficeCollaboration = enableOfficeCollaboration },
            };
            return Assert.IsType<DocumentHead>(await documents.CreateAsync(
                new Guid(id, 0, 0, new byte[8]), $"/shared/{id}{extension}", bytes, TestActor.Value));
        }

        private static uint ReadDocumentId(OcsManifest manifest)
        {
            var word = Assert.IsType<OcsWord>(manifest.Word);
            using var body = word.GetOverride(OcsWord.Body)!.Blob.OpenRead();
            using var table = word.GetOverride(OcsWord.Table)!.Blob.OpenRead();
            return OcsWordBinaryReader.Read(body, table, CancellationToken.None,
                key => word.GetOverride(key)?.Blob.OpenRead()).DocumentId;
        }

        private static (StorageProvider, TrackingContent) TrackReads(StorageProvider backing)
        {
            var content = new TrackingContent(backing.Content);
            return (new(backing.Documents, content, backing.Limits), content);
        }

        private sealed class TrackingContent(IContentStore backing) : IContentStore
        {
            private int reads;
            private Func<CancellationToken, ValueTask>? next;

            public bool Durable => backing.Durable;
            public bool Shared => backing.Shared;
            internal int Reads => Volatile.Read(ref reads);
            internal Func<CancellationToken, ValueTask> OnNextRead { set => Volatile.Write(ref next, value); }

            public async ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken ct = default)
            {
                Interlocked.Increment(ref reads);
                if (Interlocked.Exchange(ref next, null) is { } action) await action(ct);
                return await backing.OpenReadAsync(handle, ct);
            }

            public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken ct = default) => backing.WriteAsync(source, ct);
        }

        private sealed class CacheClock : TimeProvider
        {
            private long timestamp;
            public override long TimestampFrequency => TimeSpan.TicksPerSecond;
            public override long GetTimestamp() => timestamp;
            internal void Advance(TimeSpan elapsed) => timestamp += elapsed.Ticks;
        }
    }
}
