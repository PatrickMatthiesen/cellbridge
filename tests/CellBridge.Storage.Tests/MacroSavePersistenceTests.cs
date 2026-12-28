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
            client = PartitionGraphSnapshot.Create(request.DataElementPackage!.DataElements, Put(request).StorageIndex);

            var saved = await ExecuteAsync(service, head.ResourceId, request);
            var receipt = AssertAccepted(saved, head);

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

        AssertCoherencyFailure(await ExecuteAsync(service, head.ResourceId, stale));
        await VerifyRecoveryAsync(provider, head.ResourceId);
    }

    [Fact]
    public async Task PutChangesAcceptsChainedEditAgainstTheOriginalVbaProposalWithoutRefetch()
    {
        var (original, _, _, project) = CreatePackage(".xlsm");
        var module = new VbaProjectComparisonTests.Module("Module1", "' CellBridge test\r\n");
        original[project] = VbaProjectComparisonTests.MakeProject([module]);
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/Chained.xlsm",
            InertMacroOfficePackage.WriteParts(original), TestActor.Value));
        var initial = await StorageTestDocuments.GraphAsync(service, head);
        var firstEdit = EditWorksheet(original, project, module, 1);
        var first = SyntheticWorkload.Save(initial, InertMacroOfficePackage.WriteParts(firstEdit), "full", 1, new Random(1));
        var client = PartitionGraphSnapshot.Create(first.DataElementPackage!.DataElements, Put(first).StorageIndex);
        var firstSave = await ExecuteAsync(service, head.ResourceId, first);
        AssertAccepted(firstSave, head);
        firstEdit[project] = original[project];
        await AssertPackageAsync(provider, firstSave.State.Package, firstEdit);

        var nextEdit = EditWorksheet(original, project, module, 2);
        var nextBytes = InertMacroOfficePackage.WriteParts(nextEdit);
        var delta = ChainedWorksheetEdit(client, nextBytes);
        var put = Put(delta);
        var originalMapping = Assert.Single(StorageIndexPatch.Read(client.StorageIndexes.Single(index =>
            index.DataElementExtendedGuid.Equals(client.StorageIndex))), mapping => Equals(mapping.Revision, client.Revision));
        foreach (var id in new[] { put.ExpectedStorageIndex, put.StorageIndex })
            Assert.Contains(originalMapping, StorageIndexPatch.Read(delta.DataElementPackage!.DataElements.Single(element =>
                element.DataElementExtendedGuid.Equals(id))));
        var latestClient = client.Merge(delta.DataElementPackage!.DataElements, put.StorageIndex);
        Assert.Equal(nextBytes, latestClient.Materialize());

        // The association must survive a new service instance using the same store.
        service = new CellBridgeDocumentService(provider);
        var saved = await ExecuteAsync(service, head.ResourceId, delta);
        var receipt = AssertAccepted(saved, firstSave.State);
        var applied = StorageIndexPatch.Read(Assert.Single(firstSave.Response.DataElementPackage!.DataElements));
        var replacement = Assert.Single(applied, mapping => Equals(mapping.Revision, client.Revision));
        Assert.NotEqual(originalMapping.Target, replacement.Target);
        Assert.Contains(replacement, StorageIndexPatch.Read(Assert.Single(saved.Response.DataElementPackage!.DataElements)));
        var replay = await ExecuteAsync(service, head.ResourceId, delta);
        Assert.Equal(receipt with { IsReplay = true }, Assert.Single(replay.AcceptedSaves));
        Assert.Equal(saved.Response.ToByteArray(), replay.Response.ToByteArray());

        var stale = SyntheticWorkload.Save(client, nextBytes, "full", 3, new Random(3));
        AssertCoherencyFailure(await ExecuteAsync(service, head.ResourceId, stale));

        await RejectEchoAsync(4, changeBoth: false, mapping => mapping with { Target = originalMapping.Target });
        await RejectEchoAsync(5, changeBoth: true, mapping => mapping with { Target = originalMapping.Target });
        await RejectEchoAsync(6, changeBoth: true, mapping => mapping with { Serial = SerialNumber.Null });

        head = await service.GetDocumentMetadataAsync(head.ResourceId, TestActor.Value);
        Assert.Equal(saved.State.Package, head.Package);
        Assert.Equal(2, head.Counters.SaveReceipts);
        nextEdit[project] = original[project];
        var bytes = await AssertPackageAsync(provider, head.Package, nextEdit);
        Assert.Equal(bytes, (await StorageTestDocuments.GraphAsync(service, head)).Materialize());
        await VerifyRecoveryAsync(provider, head.ResourceId);

        // Even when both indexes agree, the mapping must match the one accepted for this revision.
        async Task RejectEchoAsync(int attempt, bool changeBoth, Func<StorageIndexMapping, StorageIndexMapping> change)
        {
            var wrong = SyntheticWorkload.Save(latestClient, nextBytes, "delta-chain", attempt, new Random(attempt));
            var wrongPut = Put(wrong);
            foreach (var index in wrong.DataElementPackage!.DataElements.Where(element =>
                element.DataElementExtendedGuid.Equals(wrongPut.ExpectedStorageIndex) ||
                changeBoth && element.DataElementExtendedGuid.Equals(wrongPut.StorageIndex)))
                index.Data = StorageIndexPatch.Serialize(StorageIndexPatch.Read(index).Select(mapping =>
                    Equals(mapping.Revision, latestClient.Revision) ? change(mapping) : mapping));
            AssertCoherencyFailure(await ExecuteAsync(service, head.ResourceId, wrong));
        }
    }

    [Fact]
    public async Task PutChangesPreservesBothDeclaredRootsInTheSameMacroFileCell()
    {
        var (original, _, _, project) = CreatePackage(".xlsm");
        var module = new VbaProjectComparisonTests.Module("Module1", "' CellBridge test\r\n");
        original[project] = VbaProjectComparisonTests.MakeProject([module]);
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/TwoRoots.xlsm",
            InertMacroOfficePackage.WriteParts(original), TestActor.Value));
        var client = await StorageTestDocuments.GraphAsync(service, head);
        var candidate = EditWorksheet(original, project, module, 1);
        var request = SyntheticWorkload.Save(client, InertMacroOfficePackage.WriteParts(candidate), "full", 1, new Random(1));
        var package = request.DataElementPackage!;
        var secondary = new ExGuid(1, new Guid("6385c870-7f8d-428c-9445-de467fcdaebf"));
        byte[] secondaryBytes = [0x50, 0x4b, 0x2a];
        AddRevisionStream(package, secondary, secondaryBytes);
        var manifest = Assert.Single(package.DataElements, element => element.DataElementType == DataElementType.StorageManifestDataElementData);
        AppendRecord(manifest, StreamObjectTypeHeaderStart.StorageManifestRootDeclare, writer =>
        {
            secondary.Serialize(writer);
            client.FileCell.Serialize(writer);
        });

        var saved = await ExecuteAsync(service, head.ResourceId, request);
        AssertAccepted(saved, head);
        head = await service.GetDocumentMetadataAsync(head.ResourceId, TestActor.Value);
        candidate[project] = original[project];
        var bytes = await AssertPackageAsync(provider, head.Package, candidate);
        var stored = await StorageTestDocuments.GraphAsync(service, head);
        Assert.Equal(bytes, stored.Materialize());
        var elements = stored.Elements;
        var storedIndex = stored.StorageIndexes.Single(index => index.DataElementExtendedGuid.Equals(stored.StorageIndex));
        var manifestId = PartitionGraphSnapshot.ReadStorageManifestId(storedIndex);
        var storedManifest = Assert.Single(elements, element => element.DataElementExtendedGuid.Equals(manifestId));
        var storedRevision = elements.Where(element => element.DataElementType == DataElementType.RevisionManifestDataElementData)
            .Select(IndexedGraphRecords.ReadRevision).Single(revision => Equals(revision.Revision, stored.Revision));
        VerifyRoots(storedManifest, storedRevision, elements, stored.RootObject!);

        var recovery = await VerifyRecoveryAsync(provider, head.ResourceId);
        var root = head.Package.Root;
        var mappings = recovery.Mappings(root.Scope, root.StorageIndex);
        var recoveredManifest = await recovery.ReadElementAsync(root.Scope,
            Assert.Single(mappings, mapping => mapping.Key.Kind == IndexedMappingKind.Manifest).Target);
        var recoveredRevision = IndexedGraphRecords.ReadRevision(await recovery.ReadElementAsync(root.Scope,
            Assert.Single(mappings, mapping => mapping.Key.Revision == root.Revision).Target));
        var recoveredGroups = await Task.WhenAll(recoveredRevision.ObjectGroups.Select(group =>
            recovery.ReadElementAsync(root.Scope, IndexedDocumentGraph.Capture(group)).AsTask()));
        VerifyRoots(recoveredManifest, recoveredRevision, recoveredGroups, IndexedDocumentGraph.Restore(root.RootObject));

        void VerifyRoots(DataElement storage, ProtocolRevisionRecord revision, IEnumerable<DataElement> elements, ExGuid fileObject)
        {
            var file = new ExGuid(2, StorageManifestBuilder.RootExtendedGuid);
            var declarations = IndexedGraphRecords.ReadStorageManifest(storage).Roots;
            Assert.Equal(2, declarations.Count);
            Assert.Contains(new StorageRootReference(file, client.FileCell), declarations);
            Assert.Contains(new StorageRootReference(secondary, client.FileCell), declarations);
            Assert.Equal(2, revision.Roots.Count);
            Assert.Equal(fileObject, Assert.Single(revision.Roots, root => root.Root.Equals(file)).Object);
            var stream = Assert.Single(revision.Roots, root => root.Root.Equals(secondary));
            var groups = elements.Where(element => revision.ObjectGroups.Contains(element.DataElementExtendedGuid));
            Assert.Equal(secondaryBytes, ObjectGroupGraph.FromDataElements(groups).Materialize(stream.Object));
        }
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

    private static Dictionary<string, byte[]> EditWorksheet(Dictionary<string, byte[]> original, string project,
        VbaProjectComparisonTests.Module module, int edit)
    {
        var worksheet = InertMacroOfficePackage.Worksheet;
        return new(original)
        {
            [project] = VbaProjectComparisonTests.MakeProject([module], cacheBytes: edit * 120),
            [worksheet] = Replace(original[worksheet], "<sheetData/>",
                $"""<sheetData><row r="1"><c r="A1"><v>{edit}</v></c></row></sheetData>"""),
        };
    }

    private static FsshttpbCellRequest ChainedWorksheetEdit(PartitionGraphSnapshot client, byte[] bytes)
    {
        var delta = SyntheticWorkload.Save(client, bytes, "delta-chain", 2, new Random(2));
        var full = SyntheticWorkload.Save(client, bytes, "full", 2, new Random(2));
        var elements = delta.DataElementPackage!.DataElements;
        var manifest = Assert.Single(elements, element => element.DataElementType == DataElementType.RevisionManifestDataElementData);
        var chained = IndexedGraphRecords.ReadRevision(manifest);
        var edited = IndexedGraphRecords.ReadRevision(Assert.Single(full.DataElementPackage!.DataElements,
            element => element.DataElementType == DataElementType.RevisionManifestDataElementData));
        var root = Assert.Single(edited.Roots);
        // The synthetic delta reuses the previous file root by default. Keep its base and mappings and supply the edited root.
        elements[elements.IndexOf(manifest)] = StorageManifestBuilder.BuildRevisionManifestDataElement(
            manifest.DataElementExtendedGuid, manifest.SerialNumber, chained.Revision, chained.BaseRevision,
            root.Root, root.Object, chained.ObjectGroups.Concat(edited.ObjectGroups));
        elements.AddRange(full.DataElementPackage.DataElements.Where(element => element.DataElementType == DataElementType.ObjectGroupDataElementData));
        return delta;
    }

    private static PutChangesSubRequestData Put(FsshttpbCellRequest request) =>
        Assert.IsType<PutChangesSubRequestData>(Assert.Single(request.SubRequests).Data);

    private static AcceptedSave AssertAccepted(CellExecution saved, DocumentHead previous)
    {
        var response = Assert.Single(saved.Response.SubResponses);
        Assert.False(response.Status, $"PutChanges failed ({response.Error?.ErrorCode}): {response.Error?.ErrorMessage}");
        var receipt = Assert.Single(saved.AcceptedSaves);
        Assert.False(receipt.IsReplay);
        Assert.Equal(previous.LatestRevisionNumber + 1, saved.State.LatestRevisionNumber);
        return receipt;
    }

    private static void AssertCoherencyFailure(CellExecution rejected)
    {
        Assert.Empty(rejected.AcceptedSaves);
        Assert.Equal((ulong)CellErrorCode.CoherencyFailure, Assert.Single(rejected.Response.SubResponses).Error?.ErrorCode);
    }

    private static void AddRevisionStream(DataElementPackage package, ExGuid root, byte[] bytes)
    {
        var group = new ExGuid(1, Guid.NewGuid());
        var content = new ExGuid(2, group.Guid);
        package.DataElements.Add(StorageManifestBuilder.BuildObjectGroupDataElement(
            group, new(group.Guid, 1), content, (ulong)bytes.Length, bytes));
        var revision = package.DataElements.Single(element => element.DataElementType == DataElementType.RevisionManifestDataElementData);
        AppendRecord(revision, StreamObjectTypeHeaderStart.RevisionManifestRootDeclare, writer =>
        {
            root.Serialize(writer);
            content.Serialize(writer);
        });
        AppendRecord(revision, StreamObjectTypeHeaderStart.RevisionManifestObjectGroupReferences, group.Serialize);
    }

    private static void AppendRecord(DataElement element, StreamObjectTypeHeaderStart type, Action<BinaryWriterEx> writeBody)
    {
        var body = new BinaryWriterEx();
        writeBody(body);
        var data = body.ToArray();
        var header = new BinaryWriterEx();
        new StreamObjectHeaderStart16Bit(type, data.Length).Serialize(header);
        element.Data = [.. element.Data!, .. header.ToArray(), .. data];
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

    private static async Task<NormalizedSnapshotGraphSource> VerifyRecoveryAsync(StorageProvider provider, Guid id)
    {
        var snapshot = Assert.IsType<NormalizedDocumentSnapshot>(await provider.Documents.ExportDocumentAsync(id));
        var source = new NormalizedSnapshotGraphSource(snapshot, provider.Content, provider.Limits);
        await source.VerifyPackagesAsync();
        return source;
    }
}
