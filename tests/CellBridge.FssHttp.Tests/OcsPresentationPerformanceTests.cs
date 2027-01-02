using System.IO.Compression;
using System.IO.Packaging;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Client;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    public sealed partial class OcsPerformanceTests
    {
        private const string SecondPresentationSlide = "ppt/slides/slide2.xml";
        private const string SecondWireSlide = "ppt/slides/slide_101_11223344.xml";

        [Fact]
        public async Task PowerPoint_slide_save_and_revision_poll_skip_known_media_as_it_grows()
        {
            const string mediaPart = "ppt/media/test.bmp";
            var template = CreateOcsPresentation();
            var small = await SaveAndPollAsync(128);
            var large = await SaveAndPollAsync(2048);

            // Both saves upload the same slide. Allow for more chunk metadata as the media grows.
            Assert.True(large.Save <= small.Save + 1024 * 1024,
                $"Saving with larger media allocated {large.Save:N0} bytes versus {small.Save:N0} bytes.");
            Assert.True(large.Poll <= small.Poll + 256 * 1024,
                $"Polling with larger media allocated {large.Poll:N0} bytes versus {small.Poll:N0} bytes.");

            async Task<(long Save, long Poll)> SaveAndPollAsync(int mediaHeight)
            {
                var package = WithBitmap(template, PresentationSlide, mediaPart, mediaHeight);
                await using var scenario = await StartAsync(package, PresentationPath, mediaPart);
                var startup = JsonSerializer.Serialize(new
                {
                    RequestedFormat = PresentationFormat,
                    BlobOptions = new
                    {
                        ExclusionFilter = new[] { new { MinimumBlobSize = new[] { scenario.Media.CompressedSize } } },
                    },
                });
                var (baseline, blobs) = await GetRevisionAsync(scenario.Client, scenario.Ticket, scenario.Session, startup);
                var parts = PresentationParts(baseline);
                var media = parts[mediaPart];
                Assert.Equal(scenario.Media.CompressedSize, media.GetProperty("BlobSize").GetInt64());
                var slide = ReadPresentationBlob(parts[WireSlide], blobs);
                var title = Assert.Single(slide.Descendants(DrawingXml + "t"));
                Assert.Equal(InitialTitle, title.Value);
                title.Value = UpdatedTitle;

                UpdatePart[] changes = [CreatePart(WireSlide, slide.ToString(SaveOptions.DisableFormatting))];
                var revision = baseline.GetProperty("NewRevisionId");
                var update = PresentationUpdate(revision, changes);
                var save = await MeasureAsync(scenario, "PowerPoint slide save", async () =>
                {
                    await StageAsync(scenario.Client, scenario.Ticket, scenario.Session, changes);
                    return await AcceptUpdateAsync(scenario.Client, scenario.Ticket, scenario.Session, update);
                });
                var saved = AssertNextRevision(revision, save.Result);
                Assert.True(JsonElement.DeepEquals(saved, SavedRevision(save.Result)));
                Assert.Equal(0, save.Cost.MediaReads);
                Assert.InRange(save.Cost.BytesRead, 0, 128 * 1024);
                Assert.InRange(save.Cost.BytesWritten, 1, 128 * 1024);
                Assert.InRange(save.Allocations, 0, 3 * 1024 * 1024);

                var poll = JsonSerializer.Serialize(new
                {
                    RequestedFormat = PresentationFormat,
                    BlobOptions = new
                    {
                        AlreadyKnownBlobs = parts.Values.Select(part => part.GetProperty("BlobReference").GetString())
                            .Distinct().ToArray(),
                    },
                });
                // Request the full dictionary so the known media is eligible for filtering.
                var polled = await MeasureAsync(scenario, "PowerPoint revision with known blobs", () =>
                    GetRevisionAsync(scenario.Client, scenario.Ticket, scenario.Session, poll));
                var (control, changedBlobs) = polled.Result;
                Assert.Equal(2, control.GetProperty("RevisionContentFormat").GetInt32());
                Assert.True(JsonElement.DeepEquals(saved, control.GetProperty("NewRevisionId")));
                Assert.True(JsonElement.DeepEquals(media, PresentationParts(control)[mediaPart]));
                AssertBlobs(changedBlobs, changes);
                Assert.Equal(0, polled.Cost.MediaReads);
                Assert.InRange(polled.Cost.BytesRead, 1, 64 * 1024);
                Assert.Equal(0, polled.Cost.BytesWritten);
                Assert.InRange(polled.Allocations, 0, 512 * 1024);

                return (save.Allocations, polled.Allocations);
            }
        }

        [Fact]
        public async Task PowerPoint_warm_peer_poll_after_a_slide_checkpoint_skips_unrelated_slide_xml()
        {
            await using var scenario = await StartAsync(CreatePresentationWithLargeSecondSlide(), PresentationPath,
                SecondPresentationSlide);
            await using var peer = await Fixture.StartAsync(shared: scenario.Fixture);
            using var peerClient = peer.Client();
            var (baseline, blobs) = await GetRevisionAsync(peerClient, scenario.Ticket, scenario.Session, PresentationPoll());
            var parts = PresentationParts(baseline);
            var unrelated = parts[SecondWireSlide];
            Assert.True(unrelated.GetProperty("BlobSize").GetInt64() >= 1024 * 1024);
            Assert.Contains(blobs, blob => unrelated.GetProperty("BlobReference").ValueEquals(blob.Reference));
            var slide = ReadPresentationBlob(parts[WireSlide], blobs);
            Assert.Single(slide.Descendants(DrawingXml + "t")).Value = UpdatedTitle;

            UpdatePart[] changes = [CreatePart(WireSlide, slide.ToString(SaveOptions.DisableFormatting))];
            var revision = baseline.GetProperty("NewRevisionId");
            var save = await MeasureAsync(scenario, "PowerPoint slide checkpoint", async () =>
            {
                await StageAsync(scenario.Client, scenario.Ticket, scenario.Session, changes);
                return await AcceptUpdateAsync(scenario.Client, scenario.Ticket, scenario.Session,
                    PresentationUpdate(revision, changes));
            });
            var saved = AssertNextRevision(revision, save.Result);
            Assert.True(JsonElement.DeepEquals(saved, SavedRevision(save.Result)));
            Assert.Equal(0, save.Cost.MediaReads);
            Assert.InRange(save.Cost.BytesRead, 0, 128 * 1024);

            var poll = JsonSerializer.Serialize(new
            {
                RequestedFormat = PresentationFormat,
                BlobOptions = new { AlreadyKnownBlobs = blobs.Select(blob => blob.Reference).ToArray() },
            });
            var polled = await MeasureAsync(scenario, "Warm PowerPoint peer revision with known blobs", () =>
                GetRevisionAsync(peerClient, scenario.Ticket, scenario.Session, poll));
            var (control, changedBlobs) = polled.Result;
            Assert.Equal(2, control.GetProperty("RevisionContentFormat").GetInt32());
            Assert.True(JsonElement.DeepEquals(saved, control.GetProperty("NewRevisionId")));
            Assert.True(JsonElement.DeepEquals(unrelated, PresentationParts(control)[SecondWireSlide]));
            AssertBlobs(changedBlobs, changes);
            Assert.Equal(0, polled.Cost.MediaReads);
            Assert.InRange(polled.Cost.BytesRead, 0, 128 * 1024);
            Assert.Equal(0, polled.Cost.BytesWritten);
        }

        [Fact]
        public async Task PowerPoint_incremental_title_edit_preserves_aliases_without_reading_the_second_slide()
        {
            var original = CreatePresentationWithLargeSecondSlide();
            var edited = EditPresentation(original, package => EditSlide(package, PresentationSlide,
                slide => Assert.Single(slide.Descendants(DrawingXml + "t")).Value = UpdatedTitle));

            var aliases = await ValidatePresentationEditAsync(original, edited, trackSecondSlide: true);
            Assert.Equal(WireSlide, aliases[PresentationSlide]);
            Assert.Equal(SecondWireSlide, aliases[SecondPresentationSlide]);
        }

        [Fact]
        public async Task PowerPoint_incremental_edit_defers_alias_discovery_for_an_unsupported_deck()
        {
            var original = EditPresentation(CreatePresentationWithLargeSecondSlide(), package =>
                EditSlide(package, SecondPresentationSlide,
                    slide => Assert.Single(slide.Descendants(Presentation2010Xml + "creationId")).Remove()));
            var edited = EditPresentation(original, package => EditSlide(package, PresentationSlide,
                slide => Assert.Single(slide.Descendants(DrawingXml + "t")).Value = UpdatedTitle));
            var content = new BatchContent(new InMemoryContentStore());
            var provider = new StorageProvider(new InMemoryDocumentRepository(content), content);
            await using var fixture = await Fixture.StartAsync(enabled: true, originalWorkbook: original,
                documentPath: PresentationPath, provider: provider);
            var head = fixture.Head;
            Assert.Equal(false, head.Package.OcsPresentationSupported);
            await using (var selection = Assert.IsType<ChunkMapStream>(
                await provider.OpenSelectedPackageAsync(head, head.Package, default)))
                TrackSecondSlide(content, selection, Assert.IsType<ValidatedZipIndex>(selection.ZipIndex));

            using var owner = fixture.Client("writer");
            await using var writer = await OpenPresentationWriterAsync(owner);
            var start = content.Snapshot();
            var commit = await writer.TryCommitAsync(writer.GetSnapshot().Revision, edited);
            Assert.Equal(CellBridgeCommitStatus.Committed, commit.Status);
            Assert.Equal(0, (content.Snapshot() - start).MediaBytesRead);

            var saved = Assert.IsType<DocumentControlRead>(await provider.Documents.ReadControlAsync(head.ResourceId)).Head;
            Assert.Null(saved.Package.OcsPresentationSupported);
            var index = Assert.IsType<ValidatedZipIndex>(await provider.Documents.ReadPackageIndexAsync(
                saved.ResourceId, saved.LifecycleGeneration, saved.Package.PackageDigest));
            Assert.Null(index.PresentationAliases);

            using var ocs = new OcsPackage(provider, new());
            start = content.Snapshot();
            Assert.False(await ocs.CanOpenAsync(saved, default));
            Assert.True((content.Snapshot() - start).MediaBytesRead > 0);
            start = content.Snapshot();
            Assert.False(await ocs.CanOpenAsync(saved, default));
            Assert.Equal(0, (content.Snapshot() - start).Reads);
        }

        [Fact]
        public async Task PowerPoint_incremental_slide_addition_reuses_the_existing_slides_creation_ids()
        {
            const string thirdSlide = "ppt/slides/slide3.xml";
            const string thirdWireSlide = "ppt/slides/slide_102_55667788.xml";
            var original = CreatePresentationWithLargeSecondSlide();
            var edited = EditPresentation(original, package => AddPresentationSlide(package,
                thirdSlide, 258, 0x55667788, CompressionOption.Normal, "Third slide"));

            var aliases = await ValidatePresentationEditAsync(original, edited, trackSecondSlide: true);
            foreach (var (part, wire) in new[]
            {
                (PresentationSlide, WireSlide), (SecondPresentationSlide, SecondWireSlide), (thirdSlide, thirdWireSlide),
            })
            {
                Assert.Equal(wire, aliases[part]);
                Assert.Equal(OcsPresentationNames.RelationshipsPath(wire), aliases[OcsPresentationNames.RelationshipsPath(part)]);
            }
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public async Task PowerPoint_incremental_edit_revalidates_the_creation_id(bool removeCreationId)
        {
            var original = CreateOcsPresentation();
            var edited = EditPresentation(original, package => EditSlide(package, PresentationSlide, slide =>
            {
                var creationId = Assert.Single(slide.Descendants(Presentation2010Xml + "creationId"));
                if (removeCreationId) creationId.Remove();
                else creationId.SetAttributeValue("val", 0x11223344);
            }));

            var aliases = await ValidatePresentationEditAsync(original, edited, supported: !removeCreationId);
            if (!removeCreationId)
            {
                const string wire = "ppt/slides/slide_100_11223344.xml";
                Assert.Equal(wire, aliases[PresentationSlide]);
                Assert.Equal(OcsPresentationNames.RelationshipsPath(wire),
                    aliases[OcsPresentationNames.RelationshipsPath(PresentationSlide)]);
            }
        }

        [Fact]
        public async Task PowerPoint_incremental_edit_rejects_a_creation_id_that_disagrees_with_the_wire_name()
        {
            var original = EditPresentation(CreateOcsPresentation(), package =>
            {
                var oldSlide = package.GetPart(new Uri("/" + PresentationSlide, UriKind.Relative));
                var renamed = CreateSlideWithLayout(package, oldSlide, WireSlide, CompressionOption.Normal);
                using (var input = oldSlide.GetStream(FileMode.Open, FileAccess.Read))
                using (var output = renamed.GetStream(FileMode.Create, FileAccess.Write)) input.CopyTo(output);

                var main = package.GetPart(new Uri("/ppt/presentation.xml", UriKind.Relative));
                var relationship = Assert.Single(main.GetRelationshipsByType(OfficeRelationships + "/slide"));
                main.DeleteRelationship(relationship.Id);
                main.CreateRelationship(PackUriHelper.GetRelativeUri(main.Uri, renamed.Uri),
                    TargetMode.Internal, OfficeRelationships + "/slide", relationship.Id);
                package.DeletePart(oldSlide.Uri);
            });
            var edited = EditPresentation(original, package => EditSlide(package, WireSlide,
                slide => Assert.Single(slide.Descendants(Presentation2010Xml + "creationId")).SetAttributeValue("val", 0x11223344)));

            await ValidatePresentationEditAsync(original, edited, supported: false);
        }

        [Theory]
        [InlineData("PPT/SLIDES/SLIDE_100_A1B2C3D4.XML")]
        [InlineData("ppt/slides/_rels/slide_100_A1B2C3D4.xml.RELS")]
        public async Task PowerPoint_incremental_edit_rejects_part_names_that_collide_with_existing_aliases(string collision)
        {
            var original = CreateOcsPresentation();
            using var bytes = new MemoryStream();
            bytes.Write(original);
            bytes.Position = 0;
            using (var zip = new ZipArchive(bytes, ZipArchiveMode.Update, leaveOpen: true))
                zip.CreateEntry(collision);

            await ValidatePresentationEditAsync(original, bytes.ToArray(), supported: false);
        }

        private static async Task<Dictionary<string, string>> ValidatePresentationEditAsync(
            byte[] original, byte[] edited, bool supported = true, bool trackSecondSlide = false)
        {
            var content = new BatchContent(new InMemoryContentStore());
            var provider = new StorageProvider(new InMemoryDocumentRepository(content), content);
            var documents = new CellBridgeDocumentService(provider)
            {
                OfficeCollaborationOptions = new() { EnableOfficeCollaboration = true },
            };
            var head = Assert.IsType<DocumentHead>(await documents.CreateAsync(PresentationPath, original, TestActor.Value));
            var fresh = Assert.IsType<DocumentHead>(await documents.CreateAsync("/shared/edited.pptx", edited, TestActor.Value));
            Assert.Equal(true, head.Package.OcsPresentationSupported);
            Assert.Equal(supported, fresh.Package.OcsPresentationSupported);
            await using var parent = Assert.IsType<ChunkMapStream>(
                await provider.OpenSelectedPackageAsync(head, head.Package, default));
            await using var candidate = Assert.IsType<ChunkMapStream>(
                await provider.OpenSelectedPackageAsync(fresh, fresh.Package, default));
            var parentIndex = Assert.IsType<ValidatedZipIndex>(parent.ZipIndex);
            var freshIndex = Assert.IsType<ValidatedZipIndex>(candidate.ZipIndex);
            Assert.True(parentIndex.HasVerifiedPresentationAliases(head.Package));

            if (trackSecondSlide)
                TrackSecondSlide(content, candidate, freshIndex);

            var start = content.Snapshot();
            var index = await OfficePackageValidation.ValidateChunkedDocumentAsync(candidate, PresentationPath,
                provider.Limits.MaxDocumentBytes, parentIndex, default, collectCollaborationIds: true, parentPackage: head.Package);
            if (trackSecondSlide)
                Assert.Equal(0, (content.Snapshot() - start).MediaBytesRead);
            Assert.Equal(supported, index.PresentationAliases.HasValue);
            Assert.Equal(freshIndex.PresentationAliases?.ToArray(), index.PresentationAliases?.ToArray());
            return index.ToPresentationAliasDictionary();
        }

        private static void TrackSecondSlide(BatchContent content, ChunkMapStream source, ValidatedZipIndex index)
        {
            var second = Assert.Single(index.Entries, entry => entry.FullName == SecondPresentationSlide);
            long payloadStart = second.LocalHeaderOffset + second.LocalHeaderLength;
            long payloadEnd = payloadStart + second.CompressedSize;
            Assert.True(second.CompressedSize >= 768 * 1024);
            content.MediaKeys = source.ChunkMap.Slices.Where(slice =>
                slice.StartOffset < payloadEnd && slice.StartOffset + slice.Length > payloadStart)
                .Select(slice => slice.ElementHandle.Key).ToHashSet(StringComparer.Ordinal);
            Assert.NotEmpty(content.MediaKeys);
        }

        private static byte[] CreatePresentationWithLargeSecondSlide()
        {
            var text = new byte[768 * 1024];
            new Random(2).NextBytes(text);
            return EditPresentation(CreateOcsPresentation(), package => AddPresentationSlide(package, SecondPresentationSlide,
                257, 0x11223344, CompressionOption.NotCompressed, Convert.ToBase64String(text)));
        }

        private static byte[] EditPresentation(byte[] original, Action<Package> edit)
        {
            using var bytes = new MemoryStream();
            bytes.Write(original);
            bytes.Position = 0;
            using (var package = Package.Open(bytes, FileMode.Open, FileAccess.ReadWrite)) edit(package);
            return bytes.ToArray();
        }

        private static void EditSlide(Package package, string path, Action<XDocument> edit)
        {
            var part = package.GetPart(new Uri("/" + path, UriKind.Relative));
            XDocument slide;
            using (var input = part.GetStream(FileMode.Open, FileAccess.Read)) slide = XDocument.Load(input);
            edit(slide);
            using var output = part.GetStream(FileMode.Create, FileAccess.Write);
            slide.Save(output);
        }

        private static PackagePart CreateSlideWithLayout(Package package, PackagePart source, string path,
            CompressionOption compression)
        {
            var part = package.CreatePart(new Uri("/" + path, UriKind.Relative), source.ContentType, compression);
            var layout = Assert.Single(source.GetRelationshipsByType(OfficeRelationships + "/slideLayout"));
            part.CreateRelationship(layout.TargetUri, TargetMode.Internal, layout.RelationshipType, layout.Id);
            return part;
        }

        private static void AddPresentationSlide(Package package, string path, uint id, uint creationId,
            CompressionOption compression, string title)
        {
            var first = package.GetPart(new Uri("/" + PresentationSlide, UriKind.Relative));
            var added = CreateSlideWithLayout(package, first, path, compression);

            XDocument slide;
            using (var input = first.GetStream(FileMode.Open, FileAccess.Read)) slide = XDocument.Load(input);
            Assert.Single(slide.Descendants(Presentation2010Xml + "creationId")).SetAttributeValue("val", creationId);
            Assert.Single(slide.Descendants(DrawingXml + "t")).Value = title;
            using (var output = added.GetStream(FileMode.Create, FileAccess.Write)) slide.Save(output);

            var main = package.GetPart(new Uri("/ppt/presentation.xml", UriKind.Relative));
            var relationship = main.CreateRelationship(PackUriHelper.GetRelativeUri(main.Uri, added.Uri),
                TargetMode.Internal, OfficeRelationships + "/slide");
            XDocument presentation;
            using (var input = main.GetStream(FileMode.Open, FileAccess.Read)) presentation = XDocument.Load(input);
            presentation.Root!.Element(PresentationXml + "sldIdLst")!.Add(new XElement(PresentationXml + "sldId",
                new XAttribute("id", id), new XAttribute(XName.Get("id", OfficeRelationships), relationship.Id)));
            using (var output = main.GetStream(FileMode.Create, FileAccess.Write)) presentation.Save(output);
        }
    }
}
