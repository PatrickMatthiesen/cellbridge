using System.IO.Compression;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Client.Excel;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.TestFixtures;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    public sealed partial class OcsPerformanceTests
    {
        [Fact]
        public async Task A_detached_worksheet_with_a_real_sheet_uid_cannot_supply_a_live_edit()
        {
            // Both packages have an unlisted worksheet with the UID of the visible sheet.
            // Only that unlisted part changed. There is no edit to the visible grid.
            var source = WorkbookWithSheetUid(Guid.NewGuid());
            var content = new InMemoryContentStore();
            var provider = new StorageProvider(new InMemoryDocumentRepository(content), content);
            var documents = new CellBridgeDocumentService(provider);
            var before = await documents.CreateAsync(WorkbookPath, WithExtraSheet(1), TestActor.Value);
            var after = await documents.CreateAsync("/candidate.xlsx", WithExtraSheet(2), TestActor.Value);
            Assert.NotNull(before);
            Assert.NotNull(after);
            await using var oldPackage = Assert.IsType<ChunkMapStream>(
                await provider.OpenSelectedPackageAsync(before, before.Package, default));
            await using var newPackage = Assert.IsType<ChunkMapStream>(
                await provider.OpenSelectedPackageAsync(after, after.Package, default));
            Assert.Null(await OcsExcelWorkbookEdit.ReadAsync(provider, before, oldPackage.ZipIndex!,
                newPackage.ZipIndex!, () => new ChunkMapStream(newPackage.ChunkMap, provider.Content,
                    provider.Limits.MaxObjectBytes), default));

            byte[] WithExtraSheet(int value)
            {
                using var buffer = new MemoryStream();
                buffer.Write(source);
                using (var zip = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true))
                {
                    var worksheet = ReadExcelXml(zip, WorksheetPart);
                    XNamespace x = worksheet.Name.Namespace;
                    worksheet.Element(x + "sheetData")!.Add(new XElement(x + "row", new XAttribute("r", 1),
                        new XElement(x + "c", new XAttribute("r", "A1"), new XElement(x + "v", value))));
                    using var part = zip.CreateEntry("xl/worksheets/sheet2.xml").Open();
                    worksheet.Save(part, SaveOptions.DisableFormatting);
                }
                return buffer.ToArray();
            }
        }

        [Fact]
        public async Task Excel_cell_projection_reads_only_small_chunks_with_large_unchanged_media()
        {
            var sheetId = Guid.Parse("10C2D3EF-18A5-4A2F-A2FA-4CF0B0934A96");
            var before = WithBitmap(WorkbookWithSheetUid(sheetId), WorksheetPart, MediaPart, 2048);
            var value = ExcelCellValue.Number(42);
            var edit = ExcelWorkbook.MergeCells(before, before, 1, [new("B2", value)]);
            Assert.Equal(ExcelWriteStatus.Success, edit.Status);
            var after = Assert.IsType<byte[]>(edit.Package);

            var content = new BatchContent(new InMemoryContentStore());
            var provider = new StorageProvider(new InMemoryDocumentRepository(content), content);
            var documents = new CellBridgeDocumentService(provider);
            var head = Assert.IsType<DocumentHead>(await documents.CreateAsync(WorkbookPath, before, TestActor.Value));
            var next = Assert.IsType<DocumentHead>(await documents.CreateAsync("/candidate.xlsx", after, TestActor.Value));

            await using var previous = Assert.IsType<ChunkMapStream>(
                await provider.OpenSelectedPackageAsync(head, head.Package, default));
            await using var candidate = Assert.IsType<ChunkMapStream>(
                await provider.OpenSelectedPackageAsync(next, next.Package, default));
            var previousIndex = Assert.IsType<ValidatedZipIndex>(previous.ZipIndex);
            var candidateIndex = Assert.IsType<ValidatedZipIndex>(candidate.ZipIndex);
            var oldMedia = Assert.Single(previousIndex.Entries, entry => entry.FullName == MediaPart);
            var newMedia = Assert.Single(candidateIndex.Entries, entry => entry.FullName == MediaPart);
            var oldInterior = MediaInterior(previous, oldMedia).ToArray();
            var newInterior = MediaInterior(candidate, newMedia).ToArray();
            Assert.True(oldInterior.Sum(handle => handle.Length) >= 5 * 1024 * 1024);
            Assert.True(newInterior.Sum(handle => handle.Length) >= 5 * 1024 * 1024);
            content.MediaKeys = oldInterior.Concat(newInterior).Select(handle => handle.Key).ToHashSet(StringComparer.Ordinal);

            // Fixture creation and the client edit are outside the server projection measurement.
            content.Batches.Clear();
            var initial = content.Snapshot();
            long allocatedBefore = GC.GetTotalAllocatedBytes(precise: true);
            var projected = await OcsExcelWorkbookEdit.ReadAsync(provider, head, previousIndex, candidateIndex,
                () => new ChunkMapStream(candidate.ChunkMap, content, provider.Limits.MaxObjectBytes), default);
            long allocations = GC.GetTotalAllocatedBytes(precise: true) - allocatedBefore;
            var cost = content.Snapshot() - initial;
            output.WriteLine($"Projection read {cost.Reads} chunks ({cost.BytesRead:N0} bytes) in {content.Batches.Count} batches, " +
                $"read {cost.MediaReads} media-only chunks ({cost.MediaBytesRead:N0} bytes), wrote {cost.BytesWritten:N0} bytes, " +
                $"and allocated {allocations:N0} bytes. Unchanged media payload: {oldMedia.CompressedSize:N0} bytes.");

            var sheet = Assert.Single(Assert.IsType<OcsExcelWorkbookEdit>(projected).Sheets);
            Assert.Equal(sheetId, sheet.Id);
            Assert.Equal(new OcsExcelCellChange("B2", "n", "42"), Assert.Single(sheet.Cells));
            Assert.Equal(value, Assert.Single(ExcelWorkbook.ReadRange(after, 1, "B2")).Value);
            Assert.Equal(oldMedia.UncompressedSha256, newMedia.UncompressedSha256);
            Assert.True(before.AsSpan((int)oldMedia.LocalHeaderOffset, oldMedia.LocalRecordLength)
                .SequenceEqual(after.AsSpan((int)newMedia.LocalHeaderOffset, newMedia.LocalRecordLength)));
            Assert.Equal(0, cost.MediaReads);
            Assert.InRange(cost.BytesRead, 1, 128 * 1024);
            Assert.Equal(2, content.Batches.Count);
            Assert.Equal(cost.Reads, content.Batches.Sum());
            Assert.Equal(0, cost.Writes);
            Assert.InRange(allocations, 0, 1024 * 1024);
        }

        private static IEnumerable<ContentHandle> MediaInterior(ChunkMapStream package, ValidatedZipEntry media)
        {
            // Boundary chunks can also contain ZIP records outside the image payload.
            long start = media.LocalHeaderOffset + media.LocalHeaderLength;
            long end = start + media.CompressedSize;
            return package.ChunkMap.Slices.Where(slice => slice.StartOffset >= start && slice.StartOffset + slice.Length <= end)
                .Select(slice => slice.ElementHandle).Distinct();
        }

        private static byte[] WorkbookWithSheetUid(Guid sheetId)
        {
            using var bytes = new MemoryStream();
            bytes.Write(MinimalXlsx.Create());
            using (var zip = new ZipArchive(bytes, ZipArchiveMode.Update, leaveOpen: true))
            {
                var existing = zip.GetEntry(WorksheetPart)!;
                XElement sheet;
                using (var part = existing.Open())
                    sheet = XElement.Load(part);
                XNamespace revision = RevisionNamespace;
                sheet.SetAttributeValue(XNamespace.Xmlns + "xr", revision);
                sheet.SetAttributeValue(revision + "uid", sheetId.ToString("B"));
                existing.Delete();
                using var replacement = zip.CreateEntry(WorksheetPart).Open();
                sheet.Save(replacement, SaveOptions.DisableFormatting);
            }
            return bytes.ToArray();
        }
    }
}
