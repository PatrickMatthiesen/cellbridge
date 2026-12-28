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

    [Theory]
    [InlineData(".xlsm")]
    [InlineData(".docm")]
    [InlineData(".pptm")]
    public async Task HeavyMacroSavesPreserveUntouchedMediaChunksWithoutReadingOrRecompressingThem(string extension)
    {
        const int mediaCount = 12;
        const int mediaBytesEach = 1024 * 1024;
        var (original, mainPart, relationships, project) = CreatePackage(extension);
        var module = new VbaProjectComparisonTests.Module("Module1", "' Scaling test\r\n");
        original[project] = VbaProjectComparisonTests.MakeProject([module]);
        var dir = mainPart[..mainPart.IndexOf('/')];
        var rng = new Random(2026);
        for (int i = 0; i < mediaCount; i++)
        {
            var blob = new byte[mediaBytesEach];
            rng.NextBytes(blob);
            original[$"{dir}/media/heavy{i:D2}.bin"] = blob;
        }

        var initialBytes = WritePartsWithStoredMedia(original);
        var counting = new CountingMacroContentStore(new CellBridge.Storage.InMemory.InMemoryContentStore());
        var provider = new StorageProvider(new CellBridge.Storage.InMemory.InMemoryDocumentRepository(counting), counting);
        var service = new CellBridgeDocumentService(provider);
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync($"/shared/Heavy{extension}", initialBytes, TestActor.Value));
        var client = await StorageTestDocuments.GraphAsync(service, head);

        // 1) Unchanged-VBA delta save: must not read untouched media or re-write media chunks.
        var unchangedEdits = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        if (extension == ".xlsm")
            unchangedEdits[InertMacroOfficePackage.Worksheet] = Replace(original[InertMacroOfficePackage.Worksheet],
                "<sheetData/>", """<sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData>""");
        else
            unchangedEdits[mainPart] = [.. original[mainPart], .. "<!-- unchanged vba edit -->"u8];

        var unchangedCandidate = ReplaceZipEntriesVerbatim(initialBytes, unchangedEdits);
        var unchangedReq = BuildChunkReusingDelta(client, unchangedCandidate);
        counting.Reset();
        var unchangedSaved = await ExecuteAsync(service, head.ResourceId, unchangedReq);
        AssertAccepted(unchangedSaved, head);
        Assert.True(counting.BytesRead < 512 * 1024,
            $"Unchanged-VBA delta save read {counting.BytesRead} bytes from storage on a 12 MiB {extension}.");
        Assert.True(counting.BytesWritten < 512 * 1024,
            $"Unchanged-VBA delta save wrote {counting.BytesWritten} bytes to storage on a 12 MiB {extension}.");
        var afterUnchangedBytes = await StorageTestDocuments.PackageAsync(provider, unchangedSaved.State.Package);
        AssertMediaRawRecordsIdentical(initialBytes, afterUnchangedBytes);

        // 2) VBA-preservation rewrite save: must preserve raw media records bit-for-bit,
        //    keep chunk deduplication, and never read untouched media from storage.
        head = unchangedSaved.State;
        client = await StorageTestDocuments.GraphAsync(service, head);
        var preserveEdits = new Dictionary<string, byte[]>(StringComparer.Ordinal)
        {
            [project] = VbaProjectComparisonTests.MakeProject([module], cacheBytes: 160),
            [relationships] = Replace(original[relationships], "Id=\"rId99\"", "Id=\"rId101\""),
        };
        if (extension == ".xlsm")
            preserveEdits[InertMacroOfficePackage.Worksheet] = Replace(original[InertMacroOfficePackage.Worksheet],
                "<sheetData/>", """<sheetData><row r="1"><c r="A1"><v>99</v></c></row></sheetData>""");
        else
            preserveEdits[mainPart] = [.. original[mainPart], .. "<!-- preserved vba edit -->"u8];
        if (extension == ".docm")
        {
            preserveEdits[WordDataPath] = Replace(original[WordDataPath], "<v:eventDocOpen/>", "<v:eventDocOpen />");
            preserveEdits[WordRelationships] = [.. "<?xml version='1.0'?>\r\n"u8, .. original[WordRelationships]];
        }

        var preserveCandidate = ReplaceZipEntriesVerbatim(afterUnchangedBytes, preserveEdits);
        var preserveReq = BuildChunkReusingDelta(client, preserveCandidate);
        counting.Reset();
        var preserveSaved = await ExecuteAsync(service, head.ResourceId, preserveReq);
        AssertAccepted(preserveSaved, head);
        Assert.True(counting.BytesRead < 512 * 1024,
            $"VBA-preservation delta save read {counting.BytesRead} bytes from storage on a 12 MiB {extension}.");
        Assert.True(counting.BytesWritten < 512 * 1024,
            $"VBA-preservation delta save wrote {counting.BytesWritten} bytes to storage on a 12 MiB {extension} (chunk dedup broken).");

        var afterPreserveBytes = await StorageTestDocuments.PackageAsync(provider, preserveSaved.State.Package);
        AssertMediaRawRecordsIdentical(initialBytes, afterPreserveBytes);
        var preservedParts = InertMacroOfficePackage.ReadParts(afterPreserveBytes);
        Assert.Equal(original[project], preservedParts[project]);
        if (extension == ".docm")
        {
            Assert.Equal(original[WordDataPath], preservedParts[WordDataPath]);
            Assert.Equal(original[WordRelationships], preservedParts[WordRelationships]);
        }
        await VerifyRecoveryAsync(provider, head.ResourceId);
    }

    private static byte[] WritePartsWithStoredMedia(Dictionary<string, byte[]> parts)
    {
        using var ms = new MemoryStream();
        using (var zip = new System.IO.Compression.ZipArchive(ms, System.IO.Compression.ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var (name, bytes) in parts.OrderBy(p => p.Key.Contains("/media/", StringComparison.Ordinal) ? 0 : 1).ThenBy(p => p.Key, StringComparer.Ordinal))
            {
                var level = name.Contains("/media/", StringComparison.Ordinal)
                    ? System.IO.Compression.CompressionLevel.NoCompression
                    : System.IO.Compression.CompressionLevel.Optimal;
                var entry = zip.CreateEntry(name, level);
                entry.LastWriteTime = new DateTimeOffset(2025, 1, 1, 0, 0, 0, TimeSpan.Zero);
                using var dest = entry.Open();
                dest.Write(bytes);
            }
        }
        return ms.ToArray();
    }

    private static byte[] ReplaceZipEntriesVerbatim(byte[] zipBytes, Dictionary<string, byte[]> replacements)
    {
        int eocd = OfficePackageValidation.FindEnd(zipBytes);
        int cdOffset = System.Buffers.Binary.BinaryPrimitives.ReadInt32LittleEndian(zipBytes.AsSpan(eocd + 16));
        int cdCount = System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(eocd + 10));
        var entries = new List<(string Name, int CdOff, int CdLen, int LocalOff)>(cdCount);
        int pos = cdOffset;
        for (int i = 0; i < cdCount; i++)
        {
            int nLen = System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(pos + 28));
            int eLen = System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(pos + 30));
            int cLen = System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(pos + 32));
            int localOff = System.Buffers.Binary.BinaryPrimitives.ReadInt32LittleEndian(zipBytes.AsSpan(pos + 42));
            entries.Add((System.Text.Encoding.UTF8.GetString(zipBytes, pos + 46, nLen), pos, 46 + nLen + eLen + cLen, localOff));
            pos += 46 + nLen + eLen + cLen;
        }
        var byLocal = entries.OrderBy(e => e.LocalOff).ToList();
        var localLengths = new Dictionary<string, int>(StringComparer.Ordinal);
        for (int i = 0; i < byLocal.Count; i++)
            localLengths[byLocal[i].Name] = (i + 1 < byLocal.Count ? byLocal[i + 1].LocalOff : cdOffset) - byLocal[i].LocalOff;

        using var repMs = new MemoryStream();
        using (var repZip = new System.IO.Compression.ZipArchive(repMs, System.IO.Compression.ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var (name, data) in replacements)
            {
                var entry = repZip.CreateEntry(name, System.IO.Compression.CompressionLevel.Optimal);
                entry.LastWriteTime = new DateTimeOffset(2025, 1, 1, 0, 0, 0, TimeSpan.Zero);
                using var s = entry.Open();
                s.Write(data);
            }
        }
        var repBytes = repMs.ToArray();
        int repEocd = OfficePackageValidation.FindEnd(repBytes);
        int repCdOff = System.Buffers.Binary.BinaryPrimitives.ReadInt32LittleEndian(repBytes.AsSpan(repEocd + 16));
        int repCount = System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(repBytes.AsSpan(repEocd + 10));
        var repList = new List<(string Name, int CdOff, int CdLen, int LocalOff)>(repCount);
        pos = repCdOff;
        for (int i = 0; i < repCount; i++)
        {
            int nLen = System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(repBytes.AsSpan(pos + 28));
            int eLen = System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(repBytes.AsSpan(pos + 30));
            int cLen = System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(repBytes.AsSpan(pos + 32));
            int localOff = System.Buffers.Binary.BinaryPrimitives.ReadInt32LittleEndian(repBytes.AsSpan(pos + 42));
            repList.Add((System.Text.Encoding.UTF8.GetString(repBytes, pos + 46, nLen), pos, 46 + nLen + eLen + cLen, localOff));
            pos += 46 + nLen + eLen + cLen;
        }
        var repMap = new Dictionary<string, (int CdOff, int CdLen, int LocalOff, int LocalLen)>(StringComparer.Ordinal);
        for (int i = 0; i < repList.Count; i++)
            repMap[repList[i].Name] = (repList[i].CdOff, repList[i].CdLen, repList[i].LocalOff,
                (i + 1 < repList.Count ? repList[i + 1].LocalOff : repCdOff) - repList[i].LocalOff);

        using var outMs = new MemoryStream(zipBytes.Length + 4096);
        var newOffsets = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (var e in byLocal)
        {
            newOffsets[e.Name] = (int)outMs.Position;
            if (repMap.TryGetValue(e.Name, out var rep)) outMs.Write(repBytes, rep.LocalOff, rep.LocalLen);
            else outMs.Write(zipBytes, e.LocalOff, localLengths[e.Name]);
        }
        int newCdOff = (int)outMs.Position;
        foreach (var e in entries)
        {
            byte[] cdRec = repMap.TryGetValue(e.Name, out var rep)
                ? repBytes.AsSpan(rep.CdOff, rep.CdLen).ToArray()
                : zipBytes.AsSpan(e.CdOff, e.CdLen).ToArray();
            System.Buffers.Binary.BinaryPrimitives.WriteInt32LittleEndian(cdRec.AsSpan(42), newOffsets[e.Name]);
            outMs.Write(cdRec);
        }
        int newCdSize = (int)outMs.Position - newCdOff;
        var eocdRec = zipBytes.AsSpan(eocd).ToArray();
        System.Buffers.Binary.BinaryPrimitives.WriteInt32LittleEndian(eocdRec.AsSpan(12), newCdSize);
        System.Buffers.Binary.BinaryPrimitives.WriteInt32LittleEndian(eocdRec.AsSpan(16), newCdOff);
        outMs.Write(eocdRec);
        return outMs.ToArray();
    }

    private static FsshttpbCellRequest BuildChunkReusingDelta(PartitionGraphSnapshot current, byte[] nextBytes)
    {
        var prevIndex = current.StorageIndexes.Single(e => e.DataElementExtendedGuid.Equals(current.StorageIndex));
        var cellMapping = StorageIndexPatch.Read(prevIndex).Single(m => m.Cell is not null && m.Cell.Equals(current.FileCell));

        var existingByHash = new Dictionary<string, (ExGuid GroupId, ExGuid ObjId, int Length)>(StringComparer.Ordinal);
        foreach (var el in current.Elements.Where(e => e.DataElementType == DataElementType.ObjectGroupDataElementData))
        {
            var reader = new BinaryReaderEx(el.Data!);
            var objs = new List<ExGuid>();
            int idx = 0;
            while (reader.Remaining > 0)
            {
                int p = reader.Position;
                byte first = reader.ReadByte();
                reader.Position = p;
                if ((first & 3) is 1 or 3) { StreamObjectHeaderEnd.Parse(reader); continue; }
                var hdr = StreamObjectHeaderStart.Parse(reader);
                if (hdr.Type == StreamObjectTypeHeaderStart.ObjectGroupObjectDeclare)
                {
                    var body = new BinaryReaderEx(reader.ReadMemory(hdr.Length));
                    objs.Add(ExGuid.Deserialize(body));
                }
                else if (hdr.Type == StreamObjectTypeHeaderStart.ObjectGroupObjectData)
                {
                    var body = new BinaryReaderEx(reader.ReadMemory(hdr.Length));
                    int oc = (int)Compact64bitInt.Deserialize(body).Value;
                    for (int i = 0; i < oc; i++) _ = ExGuid.Deserialize(body);
                    int cc = (int)Compact64bitInt.Deserialize(body).Value;
                    for (int i = 0; i < cc; i++) _ = CellId.Deserialize(body);
                    var data = BinaryItem.Deserialize(body).Content;
                    if (idx < objs.Count && data.Length > 0)
                        existingByHash.TryAdd(Convert.ToHexStringLower(System.Security.Cryptography.SHA256.HashData(data)),
                            (el.DataElementExtendedGuid, objs[idx], data.Length));
                    idx++;
                }
                else if (hdr.Length > 0) reader.Skip(hdr.Length);
            }
        }

        var chunks = PlanZipChunks(nextBytes);
        var serialGuid = Guid.NewGuid();
        ulong serial = 0;
        SerialNumber NextSerial() => new(serialGuid, ++serial);
        ExGuid Fresh() => new(1, Guid.NewGuid());
        var newElements = new List<DataElement>();
        var groupIds = new HashSet<ExGuid>();
        var leaves = new List<ExGuid>();
        foreach (var (offset, len) in chunks)
        {
            var span = nextBytes.AsSpan(offset, len);
            var h = Convert.ToHexStringLower(System.Security.Cryptography.SHA256.HashData(span));
            if (existingByHash.TryGetValue(h, out var reused) && reused.Length == len)
            {
                leaves.Add(reused.ObjId);
                groupIds.Add(reused.GroupId);
            }
            else
            {
                var gId = Fresh();
                var oId = Fresh();
                newElements.Add(StorageManifestBuilder.BuildObjectGroupDataElement(gId, NextSerial(), oId, (ulong)len, span.ToArray()));
                leaves.Add(oId);
                groupIds.Add(gId);
            }
        }
        var rootGroupId = Fresh();
        var rootObjId = Fresh();
        var rootGroup = BuildRootGroup(rootGroupId, NextSerial(), rootObjId, leaves);
        newElements.Add(rootGroup);
        groupIds.Add(rootGroupId);

        var newRevId = Fresh();
        var newRevManifestId = Fresh();
        newElements.Add(StorageManifestBuilder.BuildRevisionManifestDataElement(
            newRevManifestId, NextSerial(), newRevId, current.Revision!,
            new ExGuid(2, StorageManifestBuilder.RootExtendedGuid), rootObjId, groupIds));
        var newCellManifestId = Fresh();
        newElements.Add(StorageManifestBuilder.BuildCellManifestDataElement(newCellManifestId, NextSerial(), newRevId));
        var expectedIndexId = Fresh();
        var proposedIndexId = Fresh();
        newElements.Add(new(DataElementType.StorageIndexDataElementData, expectedIndexId, SerialNumber.Null)
        { Data = StorageIndexPatch.Serialize([cellMapping]) });
        newElements.Add(new(DataElementType.StorageIndexDataElementData, proposedIndexId, NextSerial())
        {
            Data = StorageIndexPatch.Serialize([
                new StorageIndexMapping(StreamObjectTypeHeaderStart.StorageIndexCellMapping, null, current.FileCell, newCellManifestId, NextSerial()),
                new StorageIndexMapping(StreamObjectTypeHeaderStart.StorageIndexRevisionMapping, newRevId, null, newRevManifestId, NextSerial()),
            ]),
        });
        var req = new FsshttpbCellRequest { DataElementPackage = new() { DataElements = newElements } };
        req.SubRequests.Add(new(RequestTypes.PutChanges)
        {
            RequestId = 1,
            Data = new PutChangesSubRequestData { StorageIndex = proposedIndexId, ExpectedStorageIndex = expectedIndexId, Flags = 0x38 },
        });
        return req;
    }

    private static List<(int Offset, int Length)> PlanZipChunks(byte[] zipBytes)
    {
        int eocd = OfficePackageValidation.FindEnd(zipBytes);
        int cdOffset = System.Buffers.Binary.BinaryPrimitives.ReadInt32LittleEndian(zipBytes.AsSpan(eocd + 16));
        int cdCount = System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(eocd + 10));
        var locals = new List<int>(cdCount);
        int pos = cdOffset;
        for (int i = 0; i < cdCount; i++)
        {
            int nLen = System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(pos + 28));
            int eLen = System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(pos + 30));
            int cLen = System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(pos + 32));
            locals.Add(System.Buffers.Binary.BinaryPrimitives.ReadInt32LittleEndian(zipBytes.AsSpan(pos + 42)));
            pos += 46 + nLen + eLen + cLen;
        }
        locals.Sort();
        var boundaries = new List<int>();
        for (int i = 0; i < locals.Count; i++)
        {
            int next = i + 1 < locals.Count ? locals[i + 1] : cdOffset;
            if (next - locals[i] >= 65536)
            {
                if (locals[i] > 0) boundaries.Add(locals[i]);
                boundaries.Add(next);
            }
        }
        boundaries.Add(cdOffset);
        var chunks = new List<(int, int)>();
        int cursor = 0;
        foreach (var b in boundaries.Distinct().Order())
        {
            while (b - cursor > 1024 * 1024) { chunks.Add((cursor, 1024 * 1024)); cursor += 1024 * 1024; }
            if (b > cursor) { chunks.Add((cursor, b - cursor)); cursor = b; }
        }
        while (zipBytes.Length - cursor > 1024 * 1024) { chunks.Add((cursor, 1024 * 1024)); cursor += 1024 * 1024; }
        if (zipBytes.Length > cursor) chunks.Add((cursor, zipBytes.Length - cursor));
        return chunks;
    }

    private static DataElement BuildRootGroup(ExGuid groupId, SerialNumber serial, ExGuid rootObj, List<ExGuid> leaves)
    {
        var w = new BinaryWriterEx();
        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.ObjectGroupDeclarations, 0).Serialize(w);
        var decl = new BinaryWriterEx();
        rootObj.Serialize(decl);
        new Compact64bitInt(1).Serialize(decl);
        new Compact64bitInt(0).Serialize(decl);
        new Compact64bitInt((ulong)leaves.Count).Serialize(decl);
        new Compact64bitInt(0).Serialize(decl);
        var declBytes = decl.ToArray();
        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.ObjectGroupObjectDeclare, declBytes.Length).Serialize(w);
        w.WriteBytes(declBytes);
        new StreamObjectHeaderEnd8Bit(StreamObjectTypeHeaderEnd.ObjectGroupDeclarations).Serialize(w);

        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.ObjectGroupData, 0).Serialize(w);
        var data = new BinaryWriterEx();
        new Compact64bitInt((ulong)leaves.Count).Serialize(data);
        foreach (var leaf in leaves) leaf.Serialize(data);
        new Compact64bitInt(0).Serialize(data);
        new BinaryItem([]).Serialize(data);
        var dataBytes = data.ToArray();
        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.ObjectGroupObjectData, dataBytes.Length).Serialize(w);
        w.WriteBytes(dataBytes);
        new StreamObjectHeaderEnd8Bit(StreamObjectTypeHeaderEnd.ObjectGroupData).Serialize(w);
        return new(DataElementType.ObjectGroupDataElementData, groupId, serial) { Data = w.ToArray() };
    }

    private static void AssertMediaRawRecordsIdentical(byte[] beforeZip, byte[] afterZip)
    {
        var before = ExtractMediaRecords(beforeZip);
        var after = ExtractMediaRecords(afterZip);
        Assert.NotEmpty(before);
        Assert.Equal(before.Count, after.Count);
        foreach (var (name, bytes) in before)
            Assert.True(after.TryGetValue(name, out var other) && bytes.AsSpan().SequenceEqual(other),
                $"Raw local record changed for untouched media entry '{name}'.");

        static Dictionary<string, byte[]> ExtractMediaRecords(byte[] zipBytes)
        {
            int eocd = OfficePackageValidation.FindEnd(zipBytes);
            int cdOffset = System.Buffers.Binary.BinaryPrimitives.ReadInt32LittleEndian(zipBytes.AsSpan(eocd + 16));
            int cdCount = System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(eocd + 10));
            var list = new List<(string Name, int LocalOff)>(cdCount);
            int pos = cdOffset;
            for (int i = 0; i < cdCount; i++)
            {
                int nLen = System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(pos + 28));
                int eLen = System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(pos + 30));
                int cLen = System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(pos + 32));
                int localOff = System.Buffers.Binary.BinaryPrimitives.ReadInt32LittleEndian(zipBytes.AsSpan(pos + 42));
                list.Add((System.Text.Encoding.UTF8.GetString(zipBytes, pos + 46, nLen), localOff));
                pos += 46 + nLen + eLen + cLen;
            }
            list.Sort((a, b) => a.LocalOff.CompareTo(b.LocalOff));
            var result = new Dictionary<string, byte[]>(StringComparer.Ordinal);
            for (int i = 0; i < list.Count; i++)
            {
                if (!list[i].Name.Contains("/media/", StringComparison.Ordinal)) continue;
                int nextOff = i + 1 < list.Count ? list[i + 1].LocalOff : cdOffset;
                result[list[i].Name] = zipBytes.AsSpan(list[i].LocalOff, nextOff - list[i].LocalOff).ToArray();
            }
            return result;
        }
    }

    private sealed class CountingMacroContentStore(IContentStore inner) : IContentStore
    {
        private long _bytesRead, _bytesWritten;
        public bool Durable => inner.Durable;
        public bool Shared => inner.Shared;
        public long BytesRead => Volatile.Read(ref _bytesRead);
        public long BytesWritten => Volatile.Read(ref _bytesWritten);
        public void Reset() { _bytesRead = 0; _bytesWritten = 0; }
        public async ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken ct = default)
        {
            var handle = await inner.WriteAsync(source, ct);
            Interlocked.Add(ref _bytesWritten, handle.Length);
            return handle;
        }
        public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken ct = default)
        {
            Interlocked.Add(ref _bytesRead, handle.Length);
            return inner.OpenReadAsync(handle, ct);
        }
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
