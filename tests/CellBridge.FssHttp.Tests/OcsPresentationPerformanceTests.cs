using System.IO.Packaging;
using System.Text.Json;
using System.Xml.Linq;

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
            await StageAsync(scenario.Client, scenario.Ticket, scenario.Session, changes);
            var accepted = await AcceptUpdateAsync(scenario.Client, scenario.Ticket, scenario.Session,
                PresentationUpdate(revision, changes));
            var saved = AssertNextRevision(revision, accepted);
            Assert.True(JsonElement.DeepEquals(saved, SavedRevision(accepted)));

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

        private static byte[] CreatePresentationWithLargeSecondSlide()
        {
            using var bytes = new MemoryStream();
            bytes.Write(CreateOcsPresentation());
            bytes.Position = 0;
            using (var package = Package.Open(bytes, FileMode.Open, FileAccess.ReadWrite))
            {
                var first = package.GetPart(new Uri("/" + PresentationSlide, UriKind.Relative));
                var second = package.CreatePart(new Uri("/" + SecondPresentationSlide, UriKind.Relative),
                    first.ContentType, CompressionOption.NotCompressed);
                var layout = Assert.Single(first.GetRelationshipsByType(OfficeRelationships + "/slideLayout"));
                second.CreateRelationship(layout.TargetUri, TargetMode.Internal, layout.RelationshipType, layout.Id);

                XDocument slide;
                using (var input = first.GetStream(FileMode.Open, FileAccess.Read)) slide = XDocument.Load(input);
                Assert.Single(slide.Descendants(Presentation2010Xml + "creationId")).SetAttributeValue("val", 0x11223344);
                var text = new byte[768 * 1024];
                new Random(2).NextBytes(text);
                Assert.Single(slide.Descendants(DrawingXml + "t")).Value = Convert.ToBase64String(text);
                using (var output = second.GetStream(FileMode.Create, FileAccess.Write)) slide.Save(output);

                var main = package.GetPart(new Uri("/ppt/presentation.xml", UriKind.Relative));
                var relationship = main.CreateRelationship(PackUriHelper.GetRelativeUri(main.Uri, second.Uri),
                    TargetMode.Internal, OfficeRelationships + "/slide");
                XDocument presentation;
                using (var input = main.GetStream(FileMode.Open, FileAccess.Read)) presentation = XDocument.Load(input);
                presentation.Root!.Element(PresentationXml + "sldIdLst")!.Add(new XElement(PresentationXml + "sldId",
                    new XAttribute("id", 257), new XAttribute(XName.Get("id", OfficeRelationships), relationship.Id)));
                using (var output = main.GetStream(FileMode.Create, FileAccess.Write)) presentation.Save(output);
            }
            return bytes.ToArray();
        }
    }
}
