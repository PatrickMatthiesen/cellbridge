using System.IO.Compression;
using System.Reflection;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    public sealed class OcsPackageRoomIndexTests
    {
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public async Task Reused_room_manifest_serves_package_blobs_after_rooms_clear(bool presentation)
        {
            var backing = TestStorage.Memory();
            var documents = CreateService(backing);
            var head = Assert.IsType<DocumentHead>(await documents.CreateAsync(
                presentation ? PresentationPath : WorkbookPath,
                presentation ? CreateOcsPresentation() : MinimalXlsx.Create(), TestActor.Value));
            var budget = new OcsBlobBudget();
            var (storage, reads) = TrackPackageReads(backing);
            using var package = new OcsPackage(storage, budget);
            var room = new OcsRoom();
            var peer = new OcsRoom();
            try
            {
                JoinRoom(room, head, presentation ? OcsFormats.SlidesV2 : OcsFormats.Excel);
                CopyRoomState(room, peer, budget);
                var load = package.AcquireManifest(head);
                try
                {
                    await load.WaitAsync(default);
                    room.InstallManifest(load.CopyManifest());
                }
                finally { await load.ReleaseAsync(); }

                var index = Assert.IsType<OcsPackageIndex>(room.PackageIndex);
                Assert.Equal(head.Package, index.Package);
                peer.ReuseManifest(room);
                Assert.Same(index, peer.PackageIndex);

                string key = presentation ? WireSlide : "main/" + WorkbookPart;
                var value = peer.Main[key];
                await using var selected = OcsPackage.Select(peer, [new(key, [value])], new(), new { }, default);
                Assert.Same(index, selected.Lease?.PackageIndex);

                room.Clear();
                peer.Clear();
                Assert.Null(room.PackageIndex);
                Assert.Null(peer.PackageIndex);

                int opens = reads.Count;
                int indexReads = reads.IndexReads;
                Assert.True(opens > 0);
                Assert.True(indexReads > 0);
                await AssertBlobAsync(await package.OpenAsync(selected, head, default), value);
                Assert.Equal(opens, reads.Count);
                Assert.Equal(indexReads, reads.IndexReads);
            }
            finally
            {
                peer.Clear();
                room.Clear();
            }
            Assert.Equal(0, budget.ReservedBytes);
        }

        [Fact]
        public async Task Oversized_room_index_is_not_retained_and_the_reply_still_opens()
        {
            var backing = TestStorage.Memory();
            var head = Assert.IsType<DocumentHead>(await CreateService(backing).CreateAsync(
                WorkbookPath, MinimalXlsx.Create(), TestActor.Value));
            using var registry = new OcsRoomRegistry(TimeProvider.System, maxRetainedPackageIndexWeight: 1);
            var budget = new OcsBlobBudget(registry);
            var (storage, reads) = TrackPackageReads(backing);
            using var package = new OcsPackage(storage, budget);
            using var writer = await registry.EnterAsync(head.ResourceId, default);
            JoinRoom(writer.Room, head, OcsFormats.Excel);
            var read = CommitRoom(writer.Room);
            using var reader = registry.OpenReader(head.ResourceId, default);
            var load = package.AcquireManifest(head);
            OcsRoom room;
            OcsReply reply;
            OcsValue value;
            try
            {
                await load.WaitAsync(default);
                Assert.True(reader.TryRead(null, read, budget, default, out var selection, load));
                using (selection)
                {
                    room = selection.Room;
                    Assert.True(room.HasManifest);
                    Assert.Null(room.PackageIndex);
                    Assert.Equal(0L, registry.RetainedPackageIndexWeight);
                    const string key = "main/" + WorkbookPart;
                    value = room.Main[key];
                    reply = OcsPackage.Select(room, [new(key, [value])], new(), new { }, default);
                }
            }
            finally { await load.ReleaseAsync(); }

            await using (reply)
            {
                int indexReads = reads.IndexReads;
                await AssertBlobAsync(await package.OpenAsync(reply, head, default,
                    index => reader.RememberPackageIndex(head, index)), value);
                Assert.Equal(indexReads + 1, reads.IndexReads);
            }
            Assert.Null(room.PackageIndex);
            Assert.Equal(0L, registry.RetainedPackageIndexWeight);
        }

        [Fact]
        public async Task Room_indexes_share_a_weight_budget_and_only_blob_selection_promotes_the_room()
        {
            var backing = TestStorage.Memory();
            var documents = CreateService(backing);
            var workbook = MinimalXlsx.Create();
            var first = Assert.IsType<DocumentHead>(await documents.CreateAsync("/shared/first.xlsx", workbook, TestActor.Value));
            var second = Assert.IsType<DocumentHead>(await documents.CreateAsync("/shared/second.xlsx", workbook, TestActor.Value));
            var third = Assert.IsType<DocumentHead>(await documents.CreateAsync("/shared/third.xlsx", workbook, TestActor.Value));
            var budget = new OcsBlobBudget();
            var (storage, reads) = TrackPackageReads(backing);
            using var package = new OcsPackage(storage, budget);
            var firstManifest = await package.ReadManifestAsync(first, default);
            var secondManifest = await package.ReadManifestAsync(second, default);
            var thirdManifest = await package.ReadManifestAsync(third, default);
            var firstIndex = Assert.IsType<OcsPackageIndex>(firstManifest.PackageIndex);
            var secondIndex = Assert.IsType<OcsPackageIndex>(secondManifest.PackageIndex);
            var thirdIndex = Assert.IsType<OcsPackageIndex>(thirdManifest.PackageIndex);
            int limit = firstIndex.Weight + secondIndex.Weight;
            Assert.Equal(secondIndex.Weight, thirdIndex.Weight);

            using var registry = new OcsRoomRegistry(TimeProvider.System, maxRetainedPackageIndexWeight: limit);
            using var firstWriter = await registry.EnterAsync(first.ResourceId, default);
            using var secondWriter = await registry.EnterAsync(second.ResourceId, default);
            using var thirdWriter = await registry.EnterAsync(third.ResourceId, default);
            JoinRoom(firstWriter.Room, first, OcsFormats.Excel);
            JoinRoom(secondWriter.Room, second, OcsFormats.Excel);
            JoinRoom(thirdWriter.Room, third, OcsFormats.Excel);
            var firstRead = CommitRoom(firstWriter.Room);
            var secondRead = CommitRoom(secondWriter.Room);
            CommitRoom(thirdWriter.Room);
            firstWriter.InstallManifest(firstManifest);
            secondWriter.InstallManifest(secondManifest);
            Assert.Equal((long)limit, registry.RetainedPackageIndexWeight);

            using var firstReader = registry.OpenReader(first.ResourceId, default);
            using var secondReader = registry.OpenReader(second.ResourceId, default);
            const string key = "main/" + WorkbookPart;
            Assert.True(secondReader.TryRead(null, secondRead, budget, default, out var secondSelection));
            OcsReply reply;
            OcsValue value;
            using (secondSelection)
            {
                var room = secondSelection.Room;
                Assert.Same(secondIndex, room.PackageIndex);
                Assert.Same(secondIndex, secondWriter.Room.PackageIndex);
                value = room.Main[key];
                reply = OcsPackage.Select(room, [new(key, [value])], new(), new { }, default);
                Assert.Same(secondIndex, reply.Lease?.PackageIndex);
            }
            await using var retainedReply = reply;

            Assert.True(firstReader.TryRead(null, firstRead, budget, default, out var firstSelection));
            OcsReply firstReply;
            using (firstSelection)
            {
                var room = firstSelection.Room;
                firstReply = OcsPackage.Select(room, [new(key, [room.Main[key]])], new(), new { }, default);
                Assert.Same(firstIndex, firstReply.Lease?.PackageIndex);
            }
            await firstReply.DisposeAsync();

            var secondCursor = secondRead.State!.Cursor;
            Assert.True(secondReader.TryRead(secondCursor, secondRead, budget, default, out var warmSelection));
            using (warmSelection)
            {
                var room = warmSelection.Room;
                using var options = JsonDocument.Parse("""{"BlobOptions":{"NoBlobsInResponse":true}}""");
                var poll = OcsPackage.Select(room, [new(key, [value])], OcsBlobOptions.Parse(options.RootElement),
                    new { }, default);
                Assert.Null(poll.Lease);

                // Eviction clears both views even while a reader holds the room lock.
                thirdWriter.InstallManifest(thirdManifest);
                Assert.Equal((long)limit, registry.RetainedPackageIndexWeight);
                Assert.Same(firstIndex, firstWriter.Room.PackageIndex);
                Assert.Same(thirdIndex, thirdWriter.Room.PackageIndex);
                Assert.Null(secondWriter.Room.PackageIndex);
                Assert.Null(room.PackageIndex);
                Assert.True(room.HasManifest);
                Assert.Equal(secondCursor, room.Cursor);
            }
            int indexReads = reads.IndexReads;
            await AssertBlobAsync(await package.OpenAsync(reply, second, default), value);
            Assert.Equal(indexReads, reads.IndexReads);
        }

        [Fact]
        public async Task Evicting_a_room_releases_its_index_weight_for_the_next_room()
        {
            var backing = TestStorage.Memory();
            var documents = CreateService(backing);
            var first = Assert.IsType<DocumentHead>(await documents.CreateAsync(WorkbookPath, MinimalXlsx.Create(), TestActor.Value));
            var second = Assert.IsType<DocumentHead>(await documents.CreateAsync(PresentationPath, CreateOcsPresentation(), TestActor.Value));
            using var registry = new OcsRoomRegistry(TimeProvider.System, maxRooms: 1);
            var budget = new OcsBlobBudget(registry);
            using var package = new OcsPackage(backing, budget);
            OcsRoom firstRoom;
            using (var firstWriter = await registry.EnterAsync(first.ResourceId, default))
            {
                firstRoom = firstWriter.Room;
                JoinRoom(firstRoom, first, OcsFormats.Excel);
                CommitRoom(firstRoom);
                firstWriter.InstallManifest(await package.ReadManifestAsync(first, default));
                Assert.Equal((long)Assert.IsType<OcsPackageIndex>(firstRoom.PackageIndex).Weight,
                    registry.RetainedPackageIndexWeight);
            }

            using var secondWriter = await registry.EnterAsync(second.ResourceId, default);
            Assert.Null(firstRoom.PackageIndex);
            Assert.Equal(0L, registry.RetainedPackageIndexWeight);

            JoinRoom(secondWriter.Room, second, OcsFormats.SlidesV2);
            CommitRoom(secondWriter.Room);
            secondWriter.InstallManifest(await package.ReadManifestAsync(second, default));
            Assert.Equal((long)Assert.IsType<OcsPackageIndex>(secondWriter.Room.PackageIndex).Weight,
                registry.RetainedPackageIndexWeight);
        }

        [Fact]
        public async Task Checkpoint_invalidates_room_indexes_and_a_stale_lease_opens_the_new_package()
        {
            var backing = TestStorage.Memory();
            var documents = CreateService(backing);
            var original = MinimalXlsx.Create();
            var before = Assert.IsType<DocumentHead>(await documents.CreateAsync(WorkbookPath, original, TestActor.Value));
            using var registry = new OcsRoomRegistry(TimeProvider.System);
            var budget = new OcsBlobBudget(registry);
            var (storage, reads) = TrackPackageReads(backing);
            using var package = new OcsPackage(storage, budget);
            using var roomWriter = await registry.EnterAsync(before.ResourceId, default);
            using var reader = registry.OpenReader(before.ResourceId, default);
            var room = roomWriter.Room;
            try
            {
                string participant = JoinRoom(room, before, OcsFormats.Excel);
                var read = CommitRoom(room);
                roomWriter.InstallManifest(await package.ReadManifestAsync(before, default));
                var oldIndex = Assert.IsType<OcsPackageIndex>(room.PackageIndex);
                Assert.Equal((long)oldIndex.Weight, registry.RetainedPackageIndexWeight);

                const string key = "main/xl/styles.xml";
                OcsValue value;
                OcsReply selected;
                Assert.True(reader.TryRead(null, read, budget, default, out var selection));
                using (selection)
                {
                    var peer = selection.Room;
                    Assert.Same(oldIndex, peer.PackageIndex);
                    value = peer.Main[key];
                    selected = OcsPackage.Select(peer, [new(key, [value])], new(), new { }, default);
                }
                await using var replyLease = selected;
                Assert.Same(oldIndex, selected.Lease?.PackageIndex);

                const string token = "room-index-save";
                var locks = new SharedDocumentLocks(documents);
                Assert.True((await locks.ApplyAsync(before.ResourceId, HostLockOperation.Acquire, token, TestActor.Value)).Success);
                using var replacement = new MemoryStream();
                replacement.Write(original);
                using (var zipFile = new ZipArchive(replacement, ZipArchiveMode.Update, leaveOpen: true))
                {
                    zipFile.GetEntry(WorksheetPart)!.Delete();
                    using var writer = new StreamWriter(zipFile.CreateEntry(WorksheetPart).Open());
                    writer.Write($"""
                        <worksheet xmlns="{SpreadsheetNamespace}"><sheetData>
                          <row r="2"><c r="B2"><v>42</v></c></row>
                        </sheetData></worksheet>
                        """);
                }
                replacement.Position = 0;
                await documents.SaveWholeFileAsync(before.ResourceId, replacement, token, TestActor.Value, token);
                var control = await backing.Documents.ReadControlAsync(before.ResourceId);
                Assert.NotNull(control);
                var after = control.Head;
                Assert.Equal(before.ContentVersion + 1, after.ContentVersion);
                Assert.NotEqual(oldIndex.Package, after.Package);

                var zip = Assert.IsType<ValidatedZipIndex>(await backing.Documents.ReadPackageIndexAsync(
                    after.ResourceId, after.LifecycleGeneration, after.Package.PackageDigest));
                var sheet = Assert.Single(zip.Entries, entry => entry.FullName == WorksheetPart);
                var attributes = new OcsZipAttributes(sheet.CompressionMethod, sheet.Crc32,
                    (uint)sheet.UncompressedBytes, (uint)sheet.CompressedSize);
                var updated = new OcsValue(Assert.IsType<string>(sheet.CollaborationBlobId), sheet.CompressedSize,
                    attributes.Encode());
                const string changedKey = "main/" + WorksheetPart;
                var update = new OcsUpdate("checkpoint", room.Revision, [new(changedKey, updated, attributes)],
                    null, false, "checkpoint");
                room.Apply(participant, update, [], null, null, after.ContentVersion, [changedKey]);
                var checkpoint = CommitRoom(room);
                Assert.Null(room.PackageIndex);
                Assert.Equal(0L, registry.RetainedPackageIndexWeight);
                Assert.True(reader.TryRead(read.State!.Cursor, checkpoint, budget, default, out var updatedSelection));
                using (updatedSelection)
                {
                    Assert.Equal(updated, updatedSelection.Room.Main[changedKey]);
                    Assert.Null(updatedSelection.Room.PackageIndex);
                }

                int opens = reads.Count;
                int indexReads = reads.IndexReads;
                await AssertBlobAsync(await package.OpenAsync(selected, after, default,
                    index => reader.RememberPackageIndex(after, index)), value);
                Assert.Equal(opens + 1, reads.Count);
                Assert.Equal(indexReads + 1, reads.IndexReads);

                Assert.True(reader.TryRead(checkpoint.State!.Cursor, checkpoint, budget, default, out var warmSelection));
                using (warmSelection)
                {
                    var index = Assert.IsType<OcsPackageIndex>(warmSelection.Room.PackageIndex);
                    Assert.Equal(after.Package, index.Package);
                    Assert.Equal((long)index.Weight, registry.RetainedPackageIndexWeight);
                }
            }
            finally { room.Clear(); }
            Assert.Equal(0L, registry.RetainedPackageIndexWeight);
        }

        [Fact]
        public async Task PowerPoint_manifest_uses_verified_aliases_without_discovery_pages()
        {
            var backing = TestStorage.Memory();
            var head = Assert.IsType<DocumentHead>(await CreateService(backing).CreateAsync(
                PresentationPath, CreateOcsPresentation(), TestActor.Value));
            var zip = Assert.IsType<ValidatedZipIndex>(await backing.Documents.ReadPackageIndexAsync(
                head.ResourceId, head.LifecycleGeneration, head.Package.PackageDigest));
            Assert.True(zip.HasVerifiedPresentationAliases(head.Package));
            Assert.Equal(WireSlide, zip.ToPresentationAliasDictionary()[PresentationSlide]);

            var budget = new OcsBlobBudget();
            using var package = new OcsPackage(backing, budget, new(capacity: 0));
            using (var manifest = await package.ReadManifestAsync(head, default))
            {
                Assert.Equal(head.Package, Assert.IsType<OcsPackageIndex>(manifest.PackageIndex).Package);
                Assert.Contains(WireSlide, manifest.Entries.Keys);
                Assert.DoesNotContain(PresentationSlide, manifest.Entries.Keys);
            }
            Assert.Equal(0, budget.ReservedBytes);
        }

        private static CellBridgeDocumentService CreateService(StorageProvider storage) =>
            new(storage) { OfficeCollaborationOptions = new() { EnableOfficeCollaboration = true } };

        private static string JoinRoom(OcsRoom room, DocumentHead head, string format)
        {
            var ticket = new OcsTicket(Guid.NewGuid(), head.ResourceId, head.LifecycleGeneration, TestActor.Value,
                head.Security.AuthorizationPolicy, Origin + head.Path, Origin, DateTimeOffset.UtcNow.AddMinutes(5));
            return Assert.IsType<string>(room.Join(head, ticket, "editor", null, false, format));
        }

        private static void CopyRoomState(OcsRoom source, OcsRoom peer, OcsBlobBudget budget)
        {
            var change = source.PrepareChange();
            source.Committed(change);
            peer.Refresh(new(change.Next, true, change.Records, change.Removed), budget, default);
        }

        private static CollaborationRead CommitRoom(OcsRoom room)
        {
            var change = room.PrepareChange();
            room.Committed(change);
            return new(change.Next, false, change.Records, change.Removed);
        }

        private static async Task AssertBlobAsync(OcsReply reply, OcsValue value)
        {
            Assert.Equal(200, reply.Status);
            await using var stream = await Assert.Single(reply.Blobs).OpenReadAsync(default);
            Assert.Equal(value.BlobSize, stream.Length);
            using var bytes = new MemoryStream();
            await stream.CopyToAsync(bytes);
            var hash = new OcsBlobHash();
            hash.Append(bytes.ToArray());
            Assert.Equal(value.BlobReference, hash.Finish());
        }

        private static (StorageProvider Storage, PackageReadCounter Reads) TrackPackageReads(StorageProvider backing)
        {
            var repository = DispatchProxy.Create<IDocumentRepository, PackageReadCounter>();
            var reads = (PackageReadCounter)repository;
            reads.Backing = backing.Documents;
            return (new(repository, backing.Content, backing.Limits), reads);
        }

        public class PackageReadCounter : PackageOpenCounter
        {
            internal int IndexReads { get; private set; }

            protected override object? Invoke(MethodInfo? method, object?[]? args)
            {
                if (method?.Name == nameof(IDocumentRepository.ReadPackageIndexAsync)) IndexReads++;
                return base.Invoke(method, args);
            }
        }
    }
}
