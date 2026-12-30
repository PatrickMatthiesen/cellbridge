using System.Buffers.Binary;
using System.Diagnostics;
using System.IO.Compression;
using System.IO.Packaging;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Client;
using CellBridge.FssHttp;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.TestFixtures;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.TestHost;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using Xunit.Abstractions;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    [Collection("OCS performance")]
    public sealed partial class OcsPerformanceTests(ITestOutputHelper output)
    {
        private const string MediaPart = "xl/media/test.bmp";
        private const string NoBlobs = """{"BlobOptions":{"NoBlobsInResponse":true}}""";

        [Theory]
        [InlineData("GET_REVISION")]
        [InlineData("UPDATE")]
        public async Task Repeated_idle_requests_do_not_read_or_write_content(string operation)
        {
            const int count = 128;
            await using var scenario = await StartAsync(2048);
            var baseline = await GetRevisionAsync(scenario.Client, scenario.Ticket, scenario.Session, NoBlobs);
            var revision = baseline.Control.GetProperty("NewRevisionId");
            var poll = PollControl(revision);
            var prefix = Guid.NewGuid();
            var samples = new double[count];
            for (int i = 0; i < 8; i++) await RequestAsync(i);
            var measurement = await MeasureAsync(scenario, $"{count} idle {operation} requests", async () =>
            {
                for (int i = 0; i < count; i++)
                {
                    long start = Stopwatch.GetTimestamp();
                    await RequestAsync(i + 8);
                    samples[i] = Stopwatch.GetElapsedTime(start).TotalMilliseconds;
                }
                return true;
            });
            Assert.Equal(0, measurement.Cost.Reads);
            Assert.Equal(0, measurement.Cost.Writes);
            Assert.InRange(measurement.Allocations / count, 0, 256 * 1024);
            Array.Sort(samples);
            output.WriteLine($"{operation} TestServer p50 = {samples[count / 2]:F3} ms, " +
                $"p95 = {samples[(int)(count * 0.95)]:F3} ms, {measurement.Allocations / count:N0} allocated bytes/request.");

            async Task RequestAsync(int number)
            {
                var control = operation == "GET_REVISION" ? poll :
                    UpdateControl(revision, scenario.Session.ClientId, prefix, number + 1, $"idle-{number}", []);
                using var request = SessionRequest(scenario.Ticket, scenario.Session, operation, control);
                using var response = await scenario.Client.SendAsync(request);
                var (reply, blobs) = await ReadReplyAsync(response);
                Assert.Empty(blobs);
                if (operation == "GET_REVISION") AssertOverlay(revision, reply, []);
                else Assert.Empty(reply.EnumerateObject());
            }
        }

        [Fact]
        public async Task Fresh_manifest_uses_persisted_identifiers_without_reading_payloads()
        {
            await using var scenario = await StartAsync(2048);
            using var fresh = new OcsPackage(scenario.Provider, new());
            var restored = await MeasureAsync(scenario, "New host", () =>
                fresh.ReadManifestAsync(scenario.Head, CancellationToken.None).AsTask());
            Assert.Equal(0, restored.Cost.Reads);
            Assert.Equal(0, restored.Cost.Writes);
            Assert.Contains("main/" + MediaPart, restored.Result.Entries.Keys);
        }

        [Fact]
        public async Task Fresh_manifest_reads_the_original_payloads_of_legacy_indexes()
        {
            await using var scenario = await StartAsync(128, batched: true, legacyZipIndex: true);
            Assert.Null(scenario.Head.Package.ZipCollaborationIdsSha256);
            using var fresh = new OcsPackage(scenario.Provider, new());
            var rebuilt = await MeasureAsync(scenario, "New host, legacy ZIP index", () =>
                fresh.ReadManifestAsync(scenario.Head, CancellationToken.None).AsTask());
            Assert.True(rebuilt.Cost.MediaReads > 0);
            Assert.Equal(0, rebuilt.Cost.Writes);
            var media = rebuilt.Result.Entries["main/" + MediaPart];
            var expected = new CellBridge.FssHttpB.OfficeCollaboration.OcsBlobHash();
            var original = ReadZipMember(scenario.Fixture.Workbook, MediaPart);
            expected.Append(original.Payload.Span);
            Assert.Equal(expected.Finish(), media.BlobReference);
        }

        [Fact]
        public async Task Word_builds_its_wire_package_without_reading_unrelated_DOCX_parts()
        {
            const string relationships = "word/_rels/document.xml.rels";
            // Small XML parts can share a storage handle. Put the relationships
            // on their own chunk so a read of document.xml cannot count as one.
            using var package = new MemoryStream();
            package.Write(MinimalDocx.Create(OriginalWordText));
            using (var zip = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true))
            {
                var entry = zip.GetEntry(relationships)!;
                XDocument links;
                using (var input = entry.Open()) links = XDocument.Load(input);
                entry.Delete();
                links.Root!.Add(new XComment(new string('x', 128 * 1024)));
                using var output = zip.CreateEntry(relationships, CompressionLevel.NoCompression).Open();
                links.Save(output);
            }
            await using var scenario = await StartAsync(package.ToArray(), WordPath, relationships,
                batched: true, legacyZipIndex: true);
            Assert.Null(scenario.Head.Package.ZipCollaborationIdsSha256);

            var first = await MeasureAsync(scenario, "First Word GET_REVISION, legacy ZIP index", () =>
                GetRevisionAsync(scenario.Client, scenario.Ticket, scenario.Session, WordPoll()));
            // Discovery already parsed the XML and validated the binary layout.
            Assert.Equal(0, first.Cost.Reads);
            Assert.Equal(0, first.Cost.MediaReads);
            Assert.Equal(0, first.Cost.Writes);
            var (snapshot, blobs) = first.Result;
            var values = PresentationParts(snapshot);
            Assert.DoesNotContain("pkg/" + relationships, values.Keys);
            var document = ReadWordDocument(values, blobs);
            Assert.Equal(OriginalWordText, Assert.Single(Assert.Single(document.Paragraphs).Runs).Text);

            var repeat = await MeasureAsync(scenario, "Warm Word GET_REVISION with all blobs", () =>
                GetRevisionAsync(scenario.Client, scenario.Ticket, scenario.Session, WordPoll()));
            Assert.Equal(0, repeat.Cost.Reads);
            Assert.Equal(0, repeat.Cost.Writes);
            AssertFullRevision(snapshot.GetProperty("NewRevisionId"), snapshot, blobs, repeat.Result);
        }

        [Fact]
        public async Task Revision_batches_small_parts_without_fetching_known_media()
        {
            await using var scenario = await StartAsync(2048, batched: true);
            var content = Assert.IsType<BatchContent>(scenario.Content);
            var baseline = await GetRevisionAsync(scenario.Client, scenario.Ticket, scenario.Session, NoBlobs);
            var media = Assert.Single(Items(baseline.Control), item => item.GetProperty("Key").ValueEquals("main/" + MediaPart));
            var reference = Assert.Single(media.GetProperty("Value").EnumerateArray()).GetProperty("BlobReference").GetString();
            var filter = JsonSerializer.Serialize(new { BlobOptions = new { AlreadyKnownBlobs = new[] { reference } } });
            content.Batches.Clear();
            var selected = await MeasureAsync(scenario, "GET_REVISION (small parts in one batch)",
                () => GetRevisionAsync(scenario.Client, scenario.Ticket, scenario.Session, filter));
            Assert.True(selected.Result.Blobs.Count > 1);
            Assert.DoesNotContain(selected.Result.Blobs, blob => blob.Reference == reference);
            Assert.Equal(0, selected.Cost.MediaReads);
            Assert.True(Assert.Single(content.Batches) > 1);
        }

        [Fact]
        public async Task Warm_get_revision_skips_untouched_media_and_streams_only_the_selected_part()
        {
            await using var scenario = await StartAsync(2048);
            var first = await MeasureAsync(scenario, "GET_REVISION (first after upload, no blobs)",
                () => GetRevisionAsync(scenario.Client, scenario.Ticket, scenario.Session, NoBlobs));
            Assert.Equal(0, first.Cost.Reads);
            Assert.Equal(0, first.Cost.BytesRead);
            var baseline = first.Result;
            Assert.Empty(baseline.Blobs);
            var media = Assert.Single(Items(baseline.Control), item => item.GetProperty("Key").ValueEquals("main/" + MediaPart));
            Assert.Equal(scenario.Media.CompressedSize,
                Assert.Single(media.GetProperty("Value").EnumerateArray()).GetProperty("BlobSize").GetInt64());

            var references = Items(baseline.Control).Select(item =>
                Assert.Single(item.GetProperty("Value").EnumerateArray()).GetProperty("BlobReference").GetString()!).Distinct().ToArray();
            var workbookReference = GetWorkbookValue(baseline.Control).GetProperty("BlobReference").GetString();
            var known = JsonSerializer.Serialize(new { BlobOptions = new { AlreadyKnownBlobs = references } });
            var selected = JsonSerializer.Serialize(new
            {
                BlobOptions = new { AlreadyKnownBlobs = references.Where(reference => reference != workbookReference).ToArray() },
            });

            var noBlobs = await MeasureAsync(scenario, "GET_REVISION (no blobs)",
                () => GetRevisionAsync(scenario.Client, scenario.Ticket, scenario.Session, NoBlobs));
            var allKnown = await MeasureAsync(scenario, "GET_REVISION (all known)",
                () => GetRevisionAsync(scenario.Client, scenario.Ticket, scenario.Session, known));
            var workbookOnly = await MeasureAsync(scenario, "GET_REVISION (workbook selected)",
                () => GetRevisionAsync(scenario.Client, scenario.Ticket, scenario.Session, selected));

            foreach (var request in new[] { noBlobs, allKnown, workbookOnly })
            {
                Assert.Equal(2, request.Result.Control.GetProperty("RevisionContentFormat").GetInt32());
                Assert.True(JsonElement.DeepEquals(baseline.Control.GetProperty("RevisionContent"),
                    request.Result.Control.GetProperty("RevisionContent")));
                Assert.Equal(0, request.Cost.MediaReads);
                Assert.Equal(0, request.Cost.BytesWritten);
                Assert.InRange(request.Allocations, 0, 512 * 1024);
            }
            Assert.Empty(noBlobs.Result.Blobs);
            Assert.Empty(allKnown.Result.Blobs);
            Assert.Equal(0, noBlobs.Cost.Reads);
            Assert.Equal(0, allKnown.Cost.Reads);
            Assert.Single(workbookOnly.Result.Blobs);
            AssertWorkbookBlob(workbookOnly.Result.Control, workbookOnly.Result.Blobs,
                ReadZipMember(scenario.Fixture.Workbook, WorkbookPart));
            Assert.InRange(workbookOnly.Cost.BytesRead, 1, 64 * 1024);
        }

        [Fact]
        public async Task Checkpoint_and_changed_revision_keep_media_cold_as_it_grows()
        {
            var replacementBytes = RewriteWorkbookPart(MinimalXlsx.Create(), CompressionLevel.NoCompression, "Updated");
            var replacement = ReadZipMember(replacementBytes, WorkbookPart);
            var replacementValue = await GetReplacementValueAsync(replacementBytes);
            var small = await PublishAndReadChangeAsync(128, replacement, replacementValue);
            var large = await PublishAndReadChangeAsync(2048, replacement, replacementValue);

            foreach (var (save, overlay) in new[] { small, large })
            {
                Assert.Equal(0, save.Cost.MediaReads);
                Assert.InRange(save.Cost.BytesRead, 0, 128 * 1024);
                Assert.InRange(save.Cost.BytesWritten, 1, 128 * 1024);
                Assert.InRange(save.Allocations, 0, 3 * 1024 * 1024);
                Assert.Equal(0, overlay.Cost.MediaReads);
                Assert.InRange(overlay.Cost.BytesRead, 1, 64 * 1024);
                Assert.Equal(0, overlay.Cost.BytesWritten);
                Assert.InRange(overlay.Allocations, 0, 512 * 1024);
            }
            // Leave room for metadata growth without allowing a copy of the entire media payload.
            Assert.InRange(large.Save.Allocations - small.Save.Allocations, long.MinValue, 2 * 1024 * 1024);
        }

        [Fact]
        public async Task Plain_cell_and_its_checkpoint_never_read_the_embedded_image()
        {
            await using var scenario = await StartAsync(2048);
            var client = scenario.Client;
            var ticket = scenario.Ticket;
            var session = scenario.Session;
            var prefix = Guid.NewGuid();
            var baseline = await GetRevisionAsync(client, ticket, session, NoBlobs);
            var start = baseline.Control.GetProperty("NewRevisionId");
            var parts = CreateRevisionParts();
            var update = UpdateControl(start, session.ClientId, prefix, 1, "live-cell", parts);
            using var edit = SessionRequestWithBlobs(ticket, session, "UPDATE", update, parts);
            var live = await MeasureAsync(scenario, "UPDATE (pending cell)", async () =>
            {
                using var response = await client.SendAsync(edit);
                return (await ReadReplyAsync(response)).Control;
            });
            var pending = AssertNextRevision(start, live.Result);
            Assert.Equal(0, live.Cost.MediaReads);
            Assert.Equal(0, live.Cost.Writes);
            Assert.Equal(0, live.Cost.BytesRead);
            Assert.InRange(live.Allocations, 0, 2 * 1024 * 1024);

            var saved = await MeasureAsync(scenario, "Native cell save", async () =>
            {
                UpdatePart[] changes = [CreateRevisionIndex(saved: true), CreateWorksheetPart(), CreateSavedWorkbookPart()];
                var save = UpdateControl(pending, session.ClientId, prefix, 2, "save-cell", changes);
                using var request = SessionRequestWithBlobs(ticket, session, "UPDATE", save, changes);
                using var response = await client.SendAsync(request);
                return (await ReadReplyAsync(response)).Control;
            });
            AssertNextRevision(pending, saved.Result);
            Assert.Equal(0, saved.Cost.MediaReads);
            Assert.InRange(saved.Cost.BytesRead, 1, 128 * 1024);
            Assert.InRange(saved.Cost.BytesWritten, 1, 128 * 1024);
            Assert.InRange(saved.Allocations, 0, 3 * 1024 * 1024);
            var current = Assert.IsType<DocumentControlRead>(await scenario.Provider.Documents.ReadControlAsync(scenario.Head.ResourceId));
            Assert.Equal(scenario.Head.ContentVersion + 1, current.Head.ContentVersion);
            var media = await ReadMediaEntryAsync(scenario.Provider, current.Head);
            Assert.True(scenario.Media.LocalRecordSlices.AsSpan().SequenceEqual(media.LocalRecordSlices.AsSpan()));
        }

        private async Task<(Measurement<JsonElement> Save, Measurement<(JsonElement Control, List<Blob> Blobs)> Overlay)>
            PublishAndReadChangeAsync(int mediaHeight, ZipMember replacement, OcsValue value)
        {
            await using var scenario = await StartAsync(mediaHeight);
            var baseline = await GetRevisionAsync(scenario.Client, scenario.Ticket, scenario.Session, NoBlobs);
            var revision = baseline.Control.GetProperty("NewRevisionId");
            Assert.NotEqual(GetWorkbookValue(baseline.Control).GetProperty("BlobReference").GetString(), value.BlobReference);

            var update = JsonSerializer.Serialize(new
            {
                RequestId = "workbook-checkpoint",
                BaseRevisionId = new[] { revision },
                UpdateDictionaryFormat = 1,
                UpdateDictionary = new { Items = new[] { new OcsItem("main/" + WorkbookPart, [value]) } },
            });
            using var request = SessionRequest(scenario.Ticket, scenario.Session, "UPDATE", update);
            request.Content!.Dispose();
            request.Content = OcsContent(AddBlobFrame(Frame(update), value.BlobReference, replacement.Payload.Span));
            var save = await MeasureAsync(scenario, "UPDATE (checkpoint)", async () =>
            {
                using var response = await scenario.Client.SendAsync(request);
                var (control, blobs) = await ReadReplyAsync(response);
                Assert.Empty(blobs);
                return control;
            });
            Assert.True(save.Result.GetProperty("ChangeAccepted").GetBoolean());
            var current = Assert.IsType<DocumentControlRead>(await scenario.Provider.Documents.ReadControlAsync(scenario.Head.ResourceId));
            Assert.True(current.Head.ContentVersion > scenario.Head.ContentVersion);
            var media = await ReadMediaEntryAsync(scenario.Provider, current.Head);
            Assert.Equal(scenario.Media.UncompressedSha256, media.UncompressedSha256);
            Assert.True(scenario.Media.LocalRecordSlices.AsSpan().SequenceEqual(media.LocalRecordSlices.AsSpan()));

            string poll = JsonSerializer.Serialize(new { BaseRevisionId = new[] { revision } });
            var overlay = await MeasureAsync(scenario, "GET_REVISION (changed overlay)",
                () => GetRevisionAsync(scenario.Client, scenario.Ticket, scenario.Session, poll));
            Assert.Equal(1, overlay.Result.Control.GetProperty("RevisionContentFormat").GetInt32());
            Assert.True(JsonElement.DeepEquals(save.Result.GetProperty("NewRevisionId"),
                overlay.Result.Control.GetProperty("NewRevisionId")));
            Assert.Single(Items(overlay.Result.Control));
            Assert.Single(overlay.Result.Blobs);
            AssertWorkbookBlob(overlay.Result.Control, overlay.Result.Blobs, replacement);
            using var fresh = new OcsPackage(scenario.Provider, new());
            var restored = await MeasureAsync(scenario, "New host after checkpoint", () =>
                fresh.ReadManifestAsync(current.Head, CancellationToken.None).AsTask());
            Assert.Equal(0, restored.Cost.Reads);
            Assert.Equal(value, restored.Result.Entries["main/" + WorkbookPart]);
            return (save, overlay);
        }

        private async Task<Measurement<T>> MeasureAsync<T>(Scenario scenario, string operation, Func<Task<T>> action)
        {
            // TestServer and the package paths can resume on another thread.
            var initial = scenario.Content.Snapshot();
            long before = GC.GetTotalAllocatedBytes(precise: true);
            var result = await action();
            long allocations = GC.GetTotalAllocatedBytes(precise: true) - before;
            var cost = scenario.Content.Snapshot() - initial;
            output.WriteLine($"{operation}, {scenario.Media.FullName} ({scenario.Media.CompressedSize:N0} bytes): " +
                $"{cost.Reads} reads / {cost.BytesRead:N0} bytes, " +
                $"{cost.Writes} writes / {cost.BytesWritten:N0} bytes, " +
                $"{cost.MediaReads} tracked part reads / {cost.MediaBytesRead:N0} bytes, {allocations:N0} bytes allocated.");
            return new(result, cost, allocations);
        }

        private static JsonElement.ArrayEnumerator Items(JsonElement control) =>
            control.GetProperty("RevisionContent").GetProperty("Items").EnumerateArray();

        private static async Task<OcsValue> GetReplacementValueAsync(byte[] replacement)
        {
            // Generate the compressed payload identifier against a separate store so the
            // changed part has not already been written to the measured store.
            var provider = TestStorage.Memory();
            var head = Assert.IsType<DocumentHead>(await new CellBridgeDocumentService(provider)
                .CreateAsync(WorkbookPath, replacement, TestActor.Value));
            using var package = new OcsPackage(provider, new());
            using var manifest = await package.ReadManifestAsync(head, CancellationToken.None);
            return manifest.Entries["main/" + WorkbookPart];
        }

        private static byte[] AddBlobFrame(byte[] control, string reference, ReadOnlySpan<byte> payload)
        {
            var name = JsonSerializer.SerializeToUtf8Bytes(new { BlobId = reference });
            int offset = control.Length - FrameHeaderBytes;
            var frame = new byte[control.Length + FrameHeaderBytes + name.Length + payload.Length];
            control.AsSpan(0, offset).CopyTo(frame);
            var header = frame.AsSpan(offset, FrameHeaderBytes);
            BinaryPrimitives.WriteUInt32BigEndian(header, BlobFrame);
            BinaryPrimitives.WriteUInt32BigEndian(header[4..], (uint)name.Length);
            BinaryPrimitives.WriteUInt64BigEndian(header[8..], (ulong)payload.Length);
            name.CopyTo(frame.AsSpan(offset + FrameHeaderBytes));
            payload.CopyTo(frame.AsSpan(offset + FrameHeaderBytes + name.Length));
            control.AsSpan(offset).CopyTo(frame.AsSpan(frame.Length - FrameHeaderBytes));
            return frame;
        }

        private static Task<Scenario> StartAsync(int mediaHeight, bool batched = false, bool legacyZipIndex = false) =>
            StartAsync(WithBitmap(MinimalXlsx.Create(), "xl/worksheets/sheet1.xml", MediaPart, mediaHeight),
                WorkbookPath, MediaPart, batched, legacyZipIndex);

        private static async Task<Scenario> StartAsync(byte[] package, string documentPath, string mediaPart,
            bool batched = false, bool legacyZipIndex = false)
        {
            var backing = new InMemoryContentStore();
            var content = batched ? new BatchContent(backing) : new CountingContent(backing);
            var provider = new StorageProvider(new InMemoryDocumentRepository(content), content);
            var builder = WebApplication.CreateBuilder();
            builder.WebHost.UseTestServer();
            builder.Logging.ClearProviders();
            TestActor.Register(builder.Services);
            builder.Services.AddCellBridge(provider, requireDurability: false, configure: options =>
            {
                options.PublicOrigin = Origin;
                options.EnableWordCollaboration = documentPath.EndsWith(".docx", StringComparison.OrdinalIgnoreCase);
            });
            builder.Services.AddSingleton<IDataProtectionProvider>(new EphemeralDataProtectionProvider());

            var app = builder.Build();
            try
            {
                app.UseAuthentication();
                app.UseAuthorization();
                app.MapCellBridge();
                var documents = legacyZipIndex ? new CellBridgeDocumentService(provider) :
                    app.Services.GetRequiredService<CellBridgeDocumentService>();
                var head = Assert.IsType<DocumentHead>(await documents.CreateAsync(documentPath, package, TestActor.Value));
                var clientId = Guid.NewGuid().ToString("B");
                var acquire = new FssHttpSubRequest
                {
                    Type = SubRequestType.SchemaLock,
                    SubRequestDataAttributes =
                    {
                        ["SchemaLockRequestType"] = "GetLock",
                        ["SchemaLockID"] = CellBridgeDocumentSession.ExcelSchemaLockId,
                        ["ClientID"] = clientId,
                        ["Timeout"] = "3600",
                    },
                };
                var locked = await provider.Documents.ExecuteControlAsync(
                    new DocumentControlCommand.Office(head.ResourceId, TestStorage.Admit(head), acquire));
                Assert.True(locked.Changed, locked.ErrorCode);
                head = locked.Current.Head;

                await using var selected = (ChunkMapStream)await provider.OpenSelectedPackageAsync(head, head.Package, default);
                var media = Assert.Single(selected.ZipIndex!.Entries, entry => entry.FullName == mediaPart);
                long payloadStart = media.LocalHeaderOffset + media.LocalHeaderLength;
                long payloadEnd = payloadStart + media.CompressedSize;
                content.MediaKeys = selected.ChunkMap.Slices.Where(slice =>
                    slice.StartOffset < payloadEnd && slice.StartOffset + slice.Length > payloadStart)
                    .Select(slice => slice.ElementHandle.Key).ToHashSet(StringComparer.Ordinal);
                Assert.NotEmpty(content.MediaKeys);

                await app.StartAsync();
                var fixture = new Fixture(app, new(provider, app.Services.GetRequiredService<IDataProtectionProvider>(),
                    head, package));
                using var owner = fixture.Client("writer");
                var ticket = await fixture.GetTicketAsync(owner);
                var client = fixture.Client();
                try
                {
                    var session = documentPath switch
                    {
                        PresentationPath => await JoinPresentationAsync(client, ticket, clientId),
                        WordPath => await JoinWordAsync(client, ticket, clientId),
                        _ => await JoinAsync(client, ticket, clientId),
                    };
                    return new(fixture, provider, content, head, media, client, ticket, session);
                }
                catch
                {
                    client.Dispose();
                    throw;
                }
            }
            catch
            {
                await app.DisposeAsync();
                throw;
            }
        }

        private static async Task<ValidatedZipEntry> ReadMediaEntryAsync(StorageProvider provider, DocumentHead head)
        {
            var index = await provider.Documents.ReadPackageIndexAsync(head.ResourceId, head.LifecycleGeneration,
                head.Package.PackageDigest);
            return Assert.Single(Assert.IsType<ValidatedZipIndex>(index).Entries, entry => entry.FullName == MediaPart);
        }

        private static byte[] WithBitmap(byte[] template, string ownerPart, string mediaPart, int height)
        {
            const int width = 1024, headerLength = 54;
            var bitmap = new byte[headerLength + width * height * 3];
            "BM"u8.CopyTo(bitmap);
            BinaryPrimitives.WriteInt32LittleEndian(bitmap.AsSpan(2), bitmap.Length);
            BinaryPrimitives.WriteInt32LittleEndian(bitmap.AsSpan(10), headerLength);
            BinaryPrimitives.WriteInt32LittleEndian(bitmap.AsSpan(14), 40);
            BinaryPrimitives.WriteInt32LittleEndian(bitmap.AsSpan(18), width);
            BinaryPrimitives.WriteInt32LittleEndian(bitmap.AsSpan(22), height);
            BinaryPrimitives.WriteInt16LittleEndian(bitmap.AsSpan(26), 1);
            BinaryPrimitives.WriteInt16LittleEndian(bitmap.AsSpan(28), 24);
            new Random(2).NextBytes(bitmap.AsSpan(headerLength));
            using var bytes = new MemoryStream();
            bytes.Write(template);
            bytes.Position = 0;
            using (var package = Package.Open(bytes, FileMode.Open, FileAccess.ReadWrite))
            {
                var owner = package.GetPart(new Uri("/" + ownerPart, UriKind.Relative));
                var image = package.CreatePart(new Uri("/" + mediaPart, UriKind.Relative), "image/bmp",
                    CompressionOption.NotCompressed);
                owner.CreateRelationship(PackUriHelper.GetRelativeUri(owner.Uri, image.Uri), TargetMode.Internal,
                    OfficeRelationships + "/image");
                using var payload = image.GetStream();
                payload.Write(bitmap);
            }
            return bytes.ToArray();
        }

        private sealed record Scenario(Fixture Fixture, StorageProvider Provider, CountingContent Content,
            DocumentHead Head, ValidatedZipEntry Media, HttpClient Client, Ticket Ticket, Session Session) : IAsyncDisposable
        {
            public ValueTask DisposeAsync()
            {
                Client.Dispose();
                return Fixture.DisposeAsync();
            }
        }

        private sealed record Measurement<T>(T Result, StorageCost Cost, long Allocations);

        private readonly record struct StorageCost(long Reads, long BytesRead, long Writes, long BytesWritten,
            long MediaReads, long MediaBytesRead)
        {
            public static StorageCost operator -(StorageCost end, StorageCost start) => new(
                end.Reads - start.Reads, end.BytesRead - start.BytesRead, end.Writes - start.Writes,
                end.BytesWritten - start.BytesWritten, end.MediaReads - start.MediaReads, end.MediaBytesRead - start.MediaBytesRead);
        }

        // The verified readers consume a full content handle. Count handle lengths
        // at the storage boundary and preserve the in-memory provider's prepared writes.
        private class CountingContent(InMemoryContentStore inner) : IContentStore, IContentVerificationSource, IPreparedContentWriter
        {
            private long reads, bytesRead, writes, bytesWritten, mediaReads, mediaBytesRead;
            internal HashSet<string> MediaKeys { get; set; } = [];
            public bool Durable => inner.Durable;
            public bool Shared => inner.Shared;

            internal StorageCost Snapshot() => new(Interlocked.Read(ref reads), Interlocked.Read(ref bytesRead),
                Interlocked.Read(ref writes), Interlocked.Read(ref bytesWritten),
                Interlocked.Read(ref mediaReads), Interlocked.Read(ref mediaBytesRead));

            public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default)
            {
                CountRead(handle);
                return inner.OpenReadAsync(handle, cancellationToken);
            }

            ValueTask<Stream> IContentVerificationSource.OpenReadForVerificationAsync(ContentHandle handle, CancellationToken ct)
            {
                CountRead(handle);
                return ((IContentVerificationSource)inner).OpenReadForVerificationAsync(handle, ct);
            }

            public async ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default)
            {
                var handle = await inner.WriteAsync(source, cancellationToken);
                CountWrite(handle);
                return handle;
            }

            async ValueTask IPreparedContentWriter.WritePreparedAsync(PreparedContent[] batch, CancellationToken ct)
            {
                await ((IPreparedContentWriter)inner).WritePreparedAsync(batch, ct);
                foreach (var item in batch)
                    CountWrite(item.Handle);
            }

            protected ValueTask<IReadOnlyDictionary<string, byte[]>> ReadBatchAsync(
                IReadOnlyCollection<ContentHandle> handles, CancellationToken cancellationToken)
            {
                foreach (var handle in handles) CountRead(handle);
                return inner.ReadManyVerifiedAsync(handles, cancellationToken: cancellationToken);
            }

            private void CountRead(ContentHandle handle)
            {
                Interlocked.Increment(ref reads);
                Interlocked.Add(ref bytesRead, handle.Length);
                if (!MediaKeys.Contains(handle.Key)) return;
                Interlocked.Increment(ref mediaReads);
                Interlocked.Add(ref mediaBytesRead, handle.Length);
            }

            private void CountWrite(ContentHandle handle)
            {
                Interlocked.Increment(ref writes);
                Interlocked.Add(ref bytesWritten, handle.Length);
            }
        }

        private sealed class BatchContent(InMemoryContentStore backing) : CountingContent(backing), IContentBatchReader
        {
            internal List<int> Batches { get; } = [];

            public ValueTask<IReadOnlyDictionary<string, byte[]>> ReadManyAsync(
                IReadOnlyCollection<ContentHandle> handles, CancellationToken cancellationToken = default)
            {
                Batches.Add(handles.Count);
                return ReadBatchAsync(handles, cancellationToken);
            }
        }
    }
}

[CollectionDefinition("OCS performance", DisableParallelization = true)]
public sealed class OcsPerformanceCollection;
