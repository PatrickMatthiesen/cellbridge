using System.IO.Compression;
using System.Reflection;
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
        public async Task Checkpoint_invalidates_room_indexes_and_a_stale_lease_opens_the_new_package()
        {
            var backing = TestStorage.Memory();
            var documents = CreateService(backing);
            var original = MinimalXlsx.Create();
            var before = Assert.IsType<DocumentHead>(await documents.CreateAsync(WorkbookPath, original, TestActor.Value));
            var budget = new OcsBlobBudget();
            var (storage, reads) = TrackPackageReads(backing);
            using var package = new OcsPackage(storage, budget);
            var room = new OcsRoom();
            var peer = new OcsRoom();
            try
            {
                string participant = JoinRoom(room, before, OcsFormats.Excel);
                CopyRoomState(room, peer, budget);
                room.InstallManifest(await package.ReadManifestAsync(before, default));
                peer.ReuseManifest(room);
                var oldIndex = Assert.IsType<OcsPackageIndex>(room.PackageIndex);
                Assert.Same(oldIndex, peer.PackageIndex);

                const string key = "main/xl/styles.xml";
                var value = peer.Main[key];
                await using var selected = OcsPackage.Select(peer, [new(key, [value])], new(), new { }, default);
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
                var change = room.PrepareChange();
                room.Committed(change);
                peer.ApplyCommitted(new(change.Next, false, change.Records, change.Removed), room);
                Assert.Equal(updated, peer.Main[changedKey]);
                Assert.Null(room.PackageIndex);
                Assert.Null(peer.PackageIndex);

                int opens = reads.Count;
                int indexReads = reads.IndexReads;
                await AssertBlobAsync(await package.OpenAsync(selected, after, default), value);
                Assert.Equal(opens + 1, reads.Count);
                Assert.Equal(indexReads + 1, reads.IndexReads);
            }
            finally
            {
                peer.Clear();
                room.Clear();
            }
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
