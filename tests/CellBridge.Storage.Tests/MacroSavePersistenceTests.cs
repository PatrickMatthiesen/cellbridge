using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using static CellBridge.Storage.Tests.MacroPackagePreservationTests;

namespace CellBridge.Storage.Tests;

public sealed class MacroSavePersistenceTests
{
    [Fact]
    public async Task PutChangesKeepsOriginalVbaWithRecompiledCacheAndRenumberedRelationship()
    {
        var (original, _, relationships, project) = CreatePackage(".xlsm");
        var module = new VbaProjectComparisonTests.Module("Module1", "' CellBridge test\r\n");
        original[project] = VbaProjectComparisonTests.MakeProject([module]);
        var worksheet = InertMacroOfficePackage.Worksheet;
        original[worksheet] = Replace(original[worksheet], "<sheetData/>",
            """<sheetData><row r="1"><c r="A1"><v>0</v></c></row></sheetData>""");
        var bytes = InertMacroOfficePackage.WriteParts(original);
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/Book.xlsm", bytes, TestActor.Value));
        var client = await StorageTestDocuments.GraphAsync(service, head);
        var stale = SyntheticWorkload.Save(client, bytes, "full", 9, new Random(9));
        var secondary = new ExGuid(1, new Guid("6385c870-7f8d-428c-9445-de467fcdaebf"));

        for (int edit = 1; edit <= 2; edit++)
        {
            var candidate = InertMacroOfficePackage.ReadParts(bytes);
            candidate[project] = VbaProjectComparisonTests.MakeProject([module], cacheBytes: edit * 120);
            candidate[relationships] = Replace(candidate[relationships], $"Id=\"rId{98 + edit}\"", $"Id=\"rId{99 + edit}\"");
            candidate[worksheet] = Replace(candidate[worksheet], $"<v>{edit - 1}</v>", $"<v>{edit}</v>");
            var request = SyntheticWorkload.Save(client, InertMacroOfficePackage.WriteParts(candidate), "full", edit, new Random(edit));
            byte[] revisionData = [0x50, 0x4b, (byte)edit];
            AddRevisionStream(request.DataElementPackage!, secondary, revisionData);
            // Desktop Office prepares its next save from the previous proposal without querying the server again.
            var put = Assert.IsType<PutChangesSubRequestData>(Assert.Single(request.SubRequests).Data);
            client = PartitionGraphSnapshot.Create(request.DataElementPackage!.DataElements, put.StorageIndex);

            var saved = await ExecuteAsync(service, head.ResourceId, request);
            var response = Assert.Single(saved.Response.SubResponses);
            Assert.False(response.Status, $"PutChanges failed ({response.Error?.ErrorCode}): {response.Error?.ErrorMessage}");
            var receipt = Assert.Single(saved.AcceptedSaves);
            Assert.False(receipt.IsReplay);
            Assert.Equal(head.LatestRevisionNumber + 1, saved.State.LatestRevisionNumber);

            var replay = await ExecuteAsync(service, head.ResourceId, request);
            Assert.Equal(receipt with { IsReplay = true }, Assert.Single(replay.AcceptedSaves));
            Assert.Equal(saved.Response.ToByteArray(), replay.Response.ToByteArray());
            head = await service.GetDocumentMetadataAsync(head.ResourceId, TestActor.Value);
            Assert.Equal(saved.State.LatestRevisionNumber, head.LatestRevisionNumber);
            Assert.Equal(edit, head.Counters.SaveReceipts);
            Assert.Equal(receipt.Package, head.Package);

            candidate[project] = original[project];
            bytes = await AssertPackageAsync(provider, head.Package, candidate);
            var stored = await StorageTestDocuments.GraphAsync(service, head);
            Assert.Equal(bytes, stored.Materialize());
            var revision = stored.Elements.Where(element => element.DataElementType == DataElementType.RevisionManifestDataElementData)
                .Select(IndexedGraphRecords.ReadRevision).Single(manifest => manifest.Revision.Equals(stored.Revision));
            var stream = Assert.Single(revision.Roots, root => root.Root.Equals(secondary));
            var groups = stored.Elements.Where(element => revision.ObjectGroups.Contains(element.DataElementExtendedGuid));
            Assert.Equal(revisionData, ObjectGroupGraph.FromDataElements(groups).Materialize(stream.Object));
        }

        var rejected = await ExecuteAsync(service, head.ResourceId, stale);
        Assert.Empty(rejected.AcceptedSaves);
        Assert.Equal((ulong)CellErrorCode.CoherencyFailure, Assert.Single(rejected.Response.SubResponses).Error?.ErrorCode);
        await VerifyRecoveryAsync(provider, head.ResourceId);
    }

    [Fact]
    public async Task WholeFileSaveKeepsOriginalWordVbaPartsWithReserializedXmlAndRenumberedRelationship()
    {
        var (original, main, relationships, project) = CreatePackage(".docm");
        var bytes = InertMacroOfficePackage.WriteParts(original);
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/Report.docm", bytes, TestActor.Value));
        const string lockToken = "write";
        Assert.True((await new SharedDocumentLocks(service).ApplyAsync(head.ResourceId,
            HostLockOperation.Acquire, lockToken, TestActor.Value)).Success);
        var text = "Hello from CellBridge!";

        for (int edit = 1; edit <= 2; edit++)
        {
            var candidate = InertMacroOfficePackage.ReadParts(bytes);
            var editedText = $"Word paragraph {edit}";
            candidate[main] = Replace(candidate[main], text, editedText);
            candidate[relationships] = Replace(candidate[relationships], $"Id=\"rId{98 + edit}\"", $"Id=\"rId{99 + edit}\"");
            candidate[WordDataPath] = Replace(candidate[WordDataPath], "<v:eventDocOpen/>", "<v:eventDocOpen />");
            candidate[WordRelationships] = [.. "<?xml version='1.0'?>\r\n"u8, .. candidate[WordRelationships]];
            using var upload = new MemoryStream(InertMacroOfficePackage.WriteParts(candidate));
            var key = $"word-edit-{edit}";

            var saved = await service.SaveWholeFileAsync(head.ResourceId, upload, key, TestActor.Value, lockToken);
            Assert.False(saved.IsReplay);
            Assert.Equal(head.LatestRevisionNumber + 1, saved.Revision.RevisionNumber);
            upload.Position = 0;
            var replay = await service.SaveWholeFileAsync(head.ResourceId, upload, key, TestActor.Value, lockToken);
            Assert.True(replay.IsReplay);
            Assert.Equal(saved.Revision.RevisionNumber, replay.Revision.RevisionNumber);
            Assert.Equal(saved.Revision.Package, replay.Revision.Package);
            head = await service.GetDocumentMetadataAsync(head.ResourceId, TestActor.Value);
            Assert.Equal(saved.Revision.RevisionNumber, head.LatestRevisionNumber);
            Assert.Equal(edit, head.Counters.WholeFileSaveReceipts);
            Assert.Equal(saved.Revision.Package, head.Package);

            candidate[project] = original[project];
            candidate[WordDataPath] = original[WordDataPath];
            candidate[WordRelationships] = original[WordRelationships];
            bytes = await AssertPackageAsync(provider, head.Package, candidate);
            text = editedText;
        }

        await VerifyRecoveryAsync(provider, head.ResourceId);
    }

    private static void AddRevisionStream(DataElementPackage package, ExGuid root, byte[] bytes)
    {
        var group = new ExGuid(1, Guid.NewGuid());
        var content = new ExGuid(2, group.Guid);
        package.DataElements.Add(StorageManifestBuilder.BuildObjectGroupDataElement(
            group, new(group.Guid, 1), content, (ulong)bytes.Length, bytes));
        var revision = package.DataElements.Single(element => element.DataElementType == DataElementType.RevisionManifestDataElementData);
        var writer = new BinaryWriterEx();
        Append(StreamObjectTypeHeaderStart.RevisionManifestRootDeclare, root, content);
        Append(StreamObjectTypeHeaderStart.RevisionManifestObjectGroupReferences, group);
        revision.Data = [.. revision.Data!, .. writer.ToArray()];

        void Append(StreamObjectTypeHeaderStart type, params ExGuid[] ids)
        {
            var body = new BinaryWriterEx();
            foreach (var id in ids) id.Serialize(body);
            var data = body.ToArray();
            new StreamObjectHeaderStart16Bit(type, data.Length).Serialize(writer);
            writer.WriteBytes(data);
        }
    }

    private static ValueTask<CellExecution> ExecuteAsync(CellBridgeDocumentService service, Guid id, FsshttpbCellRequest request) =>
        service.ExecuteAsync(id, DocumentPartitionKind.FileContents, request, new Dictionary<string, string>(), TestActor.Value);

    private static async Task<byte[]> AssertPackageAsync(StorageProvider provider, DocumentPackage package,
        Dictionary<string, byte[]> expected)
    {
        var bytes = await StorageTestDocuments.PackageAsync(provider, package);
        var actual = InertMacroOfficePackage.ReadParts(bytes);
        Assert.Equal(expected.Count, actual.Count);
        foreach (var (name, content) in expected)
            Assert.True(actual.TryGetValue(name, out var saved) && content.AsSpan().SequenceEqual(saved), $"Part differs: {name}");
        return bytes;
    }

    private static async Task VerifyRecoveryAsync(StorageProvider provider, Guid id)
    {
        var snapshot = Assert.IsType<NormalizedDocumentSnapshot>(await provider.Documents.ExportDocumentAsync(id));
        await new NormalizedSnapshotGraphSource(snapshot, provider.Content, provider.Limits).VerifyPackagesAsync();
    }
}
