using System.Collections.Immutable;
using System.Text;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.TestFixtures;
using CellBridge.Tests;
using static System.Buffers.Binary.BinaryPrimitives;

namespace CellBridge.Storage.Tests;

public sealed class NotesStorageTests
{
    [Theory]
    [InlineData(".md")]
    [InlineData(".txt")]
    [InlineData(".one")]
    [InlineData(".onetoc2")]
    public async Task HostFileRoundTripsThroughSaveHistoryRestoreAndPortableRecovery(string extension)
    {
        var source = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(source);
        bool text = extension is ".txt" or ".md";
        var originalBytes = text ? [] : OneNoteFixture.Create(extension);
        // Split a multibyte character across the validator's buffer and span graph chunks.
        var replacement = text ? Encoding.UTF8.GetBytes(new string('a', 16383) + "æ\r\n" + new string('b', 128 * 1024))
            : OneNoteFixture.Create(extension, 1);
        var initial = Assert.IsType<DocumentHead>(await service.CreateAsync("/note" + extension.ToUpperInvariant(),
            originalBytes, TestActor.Value));
        Assert.Equal(extension, initial.Package.HostFileExtension);
        Assert.Equal(originalBytes, await StorageTestDocuments.PackageAsync(source, initial.Package));
        await AcquireAsync(service, initial);
        var saved = await SaveAsync(service, initial, replacement, "write");
        Assert.False(saved.IsReplay);
        Assert.Equal(initial.Package.Root.Cell, saved.Revision.Package.Root.Cell);
        Assert.Equal(initial.LatestRevisionNumber + 1, saved.Revision.RevisionNumber);
        Assert.Equal(replacement, await StorageTestDocuments.PackageAsync(source, saved.Revision.Package));
        if (text)
        {
            var cleared = await SaveAsync(service, initial, [], "clear", revision: saved.Revision.RevisionNumber);
            Assert.Empty(await StorageTestDocuments.PackageAsync(source, cleared.Revision.Package));
        }
        Assert.True((await new SharedDocumentLocks(service).ApplyAsync(initial.ResourceId, HostLockOperation.Release,
            "host", TestActor.Value)).Success);
        var history = await service.ListRevisionsAsync(initial.ResourceId, TestActor.Value);
        var restored = await service.RestoreRevisionAsync(initial.ResourceId, initial.LatestRevisionNumber,
            history[0].RevisionNumber, "restore", TestActor.Value);
        Assert.Equal(extension, restored.Revision.Package.HostFileExtension);
        Assert.Equal(originalBytes, await StorageTestDocuments.PackageAsync(source, restored.Revision.Package));

        using var files = new PortabilityTests.TemporaryFiles();
        var target = StorageTestDocuments.Memory();
        await new PortableArchive().MigrateAsync(source, target, files.Path("notes.zip"), PortabilityTests.Context);
        var snapshot = Assert.IsType<NormalizedDocumentSnapshot>(await target.Documents.ExportDocumentAsync(initial.ResourceId));
        Assert.Empty(snapshot.PackageIndexes);
        Assert.Equal(restored.Revision.Package, snapshot.Current.Head.Package);
        Assert.All(snapshot.ApplicationRevisions, revision => Assert.Equal(extension, revision.Package.HostFileExtension));
        Assert.Equal(originalBytes, await StorageTestDocuments.PackageAsync(target, restored.Revision.Package));
        Assert.Equal(replacement, await StorageTestDocuments.PackageAsync(target, saved.Revision.Package));
        var replay = await SaveAsync(new(target), initial, replacement, "write");
        Assert.True(replay.IsReplay);
        Assert.Equal(saved.Revision.Package, replay.Revision.Package);
    }

    [Theory]
    [InlineData(".MD")]
    [InlineData(".txt")]
    public async Task FirstConditionalEditValidatesAndTypesAnExistingOpaqueNote(string extension)
    {
        var store = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(new(new LegacyNoteRepository(store.Documents), store.Content));
        var created = (await service.CreateAsync("/note" + extension, "old"u8.ToArray(), TestActor.Value))!;
        var initial = (await store.Documents.ReadControlAsync(created.ResourceId))!.Head;
        Assert.True(initial.Package.IsOpaqueHostContent);
        await Assert.ThrowsAsync<InvalidDataException>(() => SaveAsync(service, initial, [0xff], "invalid", token: null));
        var saved = await SaveAsync(service, initial, "new"u8.ToArray(), "edit", token: null);
        Assert.Equal(extension.ToLowerInvariant(), saved.Revision.Package.HostFileExtension);
        Assert.False(saved.Revision.Package.IsOpaqueHostContent);
        Assert.Equal(2UL, saved.Revision.RevisionNumber);
        await Assert.ThrowsAsync<WholeFileSaveConflictException>(() =>
            SaveAsync(service, initial, "stale"u8.ToArray(), "stale", token: null));
    }

    // Older stores created text files without an extension on the package descriptor.
    private sealed class LegacyNoteRepository(IDocumentRepository inner) : RepositoryTestProxy(inner)
    {
        public override ValueTask<CreateResult> CreateAsync(PreparedDocumentCreate create, CancellationToken ct = default)
        {
            var package = create.Head.Package with { IsOpaqueHostContent = true, HostFileExtension = null };
            return base.CreateAsync(create with
            {
                Head = create.Head with { Package = package },
                InitialRevision = create.InitialRevision with { Package = package },
            }, ct);
        }
    }

    [Fact]
    public async Task ConditionalReceiptBindsExpectationsAndUnconditionalSavesKeepTheirOwnDigest()
    {
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var initial = Assert.IsType<DocumentHead>(await service.CreateAsync("/note.md", "old"u8.ToArray(), TestActor.Value));
        var bytes = "new"u8.ToArray();
        await Assert.ThrowsAsync<WholeFileSaveConflictException>(() =>
            SaveAsync(service, initial, bytes, "wrong-lifecycle", lifecycle: initial.LifecycleGeneration + 1));
        await Assert.ThrowsAsync<WholeFileSaveConflictException>(() =>
            SaveAsync(service, initial, bytes, "wrong-revision", revision: initial.LatestRevisionNumber + 1));
        await Assert.ThrowsAsync<DocumentOperationLockException>(() => SaveAsync(service, initial, bytes, "no-lock"));

        await AcquireAsync(service, initial);
        var saved = await SaveAsync(service, initial, bytes, "write");
        var noOp = await SaveAsync(service, initial, bytes, "no-op", revision: saved.Revision.RevisionNumber);
        Assert.False(noOp.IsReplay);
        Assert.Equal(saved.Revision.Package, noOp.Revision.Package);
        var replay = await SaveAsync(service, initial, bytes, "write");
        Assert.True(replay.IsReplay);
        Assert.Equal(saved.Revision.Package, replay.Revision.Package);
        await Assert.ThrowsAsync<WholeFileSaveConflictException>(() =>
            SaveAsync(service, initial, bytes, "write", revision: noOp.Revision.RevisionNumber));
        await Assert.ThrowsAsync<WholeFileSaveConflictException>(() => SaveAsync(service, initial, bytes, "no-op"));
        await Assert.ThrowsAsync<WholeFileSaveConflictException>(() => SaveAsync(service, initial, bytes, "stale-identical"));
        await Assert.ThrowsAsync<WholeFileSaveConflictException>(() => SaveAsync(service, initial, "other"u8.ToArray(), "write"));
        await Assert.ThrowsAsync<WholeFileSaveConflictException>(() => SaveAsync(service, initial, bytes, "write", token: "other"));

        using var input = new MemoryStream(bytes);
        await Assert.ThrowsAsync<WholeFileSaveConflictException>(() =>
            service.SaveWholeFileAsync(initial.ResourceId, input, "write", TestActor.Value, "host").AsTask());
        input.Position = 0;
        var legacy = await service.SaveWholeFileAsync(initial.ResourceId, input, "legacy", TestActor.Value, "host");
        Assert.Equal(noOp.Revision.Package, legacy.Revision.Package);
        await Assert.ThrowsAsync<WholeFileSaveConflictException>(() =>
            SaveAsync(service, initial, bytes, "legacy", revision: noOp.Revision.RevisionNumber));
        var snapshot = (await provider.Documents.ExportDocumentAsync(initial.ResourceId))!;
        Assert.Equal(2, snapshot.ApplicationRevisions.Length);
        Assert.Equal(3, snapshot.Receipts.Length);
    }

    [Theory]
    [InlineData("content", false)]
    [InlineData("content", true)]
    [InlineData("retry", false)]
    [InlineData("metadata", true)]
    [InlineData("delete", false)]
    public async Task ConditionalSaveRechecksCurrentVersionAtPublication(string race, bool noOp)
    {
        var provider = StorageTestDocuments.Memory();
        var winner = new CellBridgeDocumentService(provider);
        byte[] original = race == "metadata" ? [] : "original"u8.ToArray();
        var initial = Assert.IsType<DocumentHead>(await winner.CreateAsync("/race.txt", original, TestActor.Value));
        if (race != "metadata") await AcquireAsync(winner, initial);
        var pendingBytes = noOp ? original : "pending"u8.ToArray();
        var gated = new PausedPublication(provider.Documents);
        var pending = SaveAsync(new(new(gated, provider.Content)), initial, pendingBytes, "pending",
            token: race == "metadata" ? null : "host");
        try
        {
            var publication = await gated.Prepared.Task.WaitAsync(TimeSpan.FromSeconds(10));
            Assert.Equal(initial.LifecycleGeneration, publication.Fence.LifecycleGeneration);
            Assert.Equal(initial.LatestRevisionNumber, publication.Fence.ExpectedRevisionNumber);
            switch (race)
            {
                case "content":
                    await SaveAsync(winner, initial, "winner"u8.ToArray(), "winner");
                    break;
                case "retry":
                    await SaveAsync(winner, initial, pendingBytes, "pending");
                    break;
                case "metadata":
                    var metadata = await winner.ExecuteAsync(initial.ResourceId, DocumentPartitionKind.Metadata,
                        StorageTestDocuments.MetadataRequest(new GraphFixture([1, 2, 3], blob: true)),
                        ImmutableDictionary<string, string>.Empty, TestActor.Value);
                    Assert.False(Assert.Single(metadata.Response.SubResponses).Status);
                    Assert.Equal(initial.ContentVersion, metadata.State.ContentVersion);
                    Assert.Equal(initial.LatestRevisionNumber + 1, metadata.State.LatestRevisionNumber);
                    break;
                case "delete":
                    Assert.True((await new SharedDocumentLocks(winner).ApplyAsync(initial.ResourceId,
                        HostLockOperation.Release, "host", TestActor.Value)).Success);
                    var head = (await provider.Documents.ReadControlAsync(initial.ResourceId))!.Head;
                    Assert.True((await provider.Documents.ChangeLifecycleAsync(
                        new DocumentLifecycleCommand.Delete(head.ResourceId, head.LifecycleGeneration, head.StateVersion))).Applied);
                    break;
            }
        }
        finally { gated.Continue.TrySetResult(); }

        if (race == "retry")
            Assert.True((await pending.WaitAsync(TimeSpan.FromSeconds(10))).IsReplay);
        else
            await Assert.ThrowsAsync<WholeFileSaveConflictException>(() => pending.WaitAsync(TimeSpan.FromSeconds(10)));
        if (race == "delete")
            await Assert.ThrowsAsync<WholeFileSaveConflictException>(() => SaveAsync(winner, initial, pendingBytes, "pending"));
        var snapshot = (await provider.Documents.ExportDocumentAsync(initial.ResourceId))!;
        Assert.Equal(race == "retry" ? 1 : 0, snapshot.Receipts.Count(r => r.Operation.OperationKey == "pending"));
    }

    [Fact]
    public async Task ExtensionValidationProtectsOfficeAndOnlyAdmitsHostFileWrites()
    {
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var note = Assert.IsType<DocumentHead>(await service.CreateAsync("/note.md", "valid"u8.ToArray(), TestActor.Value));
        var office = Assert.IsType<DocumentHead>(await service.CreateAsync("/office.xlsm", InertMacroOfficePackage.Create(), TestActor.Value));
        var unknown = Assert.IsType<DocumentHead>(await service.CreateAsync("/file.bin", "opaque"u8.ToArray(), TestActor.Value));
        foreach (var destination in new[] { "other.txt", "other.one", "other.docx", "other.bin" })
            await Assert.ThrowsAsync<DocumentOperationLockException>(() =>
                service.RenameDocumentAsync(note.ResourceId, destination, TestActor.Value).AsTask());
        await Assert.ThrowsAsync<DocumentOperationLockException>(() =>
            service.MoveDocumentAsync(office.ResourceId, "/other/note.md", TestActor.Value).AsTask());
        await Assert.ThrowsAsync<DocumentOperationLockException>(() =>
            service.RenameDocumentAsync(unknown.ResourceId, "other.md", TestActor.Value).AsTask());
        await Assert.ThrowsAsync<DocumentOperationLockException>(() =>
            service.RenameDocumentAsync(office.ResourceId, "hidden.bin", TestActor.Value).AsTask());
        var renamed = await service.RenameDocumentAsync(note.ResourceId, "renamed.MD", TestActor.Value);
        Assert.Equal(note.Package, renamed.Package);

        var native = await service.ExecuteAsync(note.ResourceId, DocumentPartitionKind.FileContents,
            await StorageTestDocuments.SaveRequestAsync(service, renamed, "native"u8.ToArray()),
            ImmutableDictionary<string, string>.Empty, TestActor.Value);
        Assert.Equal((ulong)CellErrorCode.RequestNotSupported, Assert.Single(native.Response.SubResponses).Error!.ErrorCode);
        Assert.Equal(note.Package, native.State.Package);

        await AcquireAsync(service, renamed);
        await Assert.ThrowsAsync<InvalidDataException>(() => SaveAsync(service, renamed, InertMacroOfficePackage.Create(), "zip"));
        await AcquireAsync(service, office);
        await Assert.ThrowsAsync<InvalidDataException>(() => SaveAsync(service, office, "plain"u8.ToArray(), "text"));
        await Assert.ThrowsAsync<InvalidDataException>(() => SaveAsync(service, office, MinimalXlsx.Create(), "standard"));
        var macroParts = InertMacroOfficePackage.ReadParts(InertMacroOfficePackage.Create());
        macroParts[InertMacroOfficePackage.WorkbookProject] = "different inert bytes"u8.ToArray();
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            SaveAsync(service, office, InertMacroOfficePackage.WriteParts(macroParts), "changed-vba"));
        await AcquireAsync(service, unknown);
        await Assert.ThrowsAsync<InvalidDataException>(() => SaveAsync(service, unknown, "plain"u8.ToArray(), "unknown"));
    }

    [Fact]
    public async Task InvalidNotesNeverPublishAndRecoveryRevalidatesTheReconstructedBytes()
    {
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var note = Assert.IsType<DocumentHead>(await service.CreateAsync("/note.txt", [], TestActor.Value));
        var section = Assert.IsType<DocumentHead>(await service.CreateAsync("/section.one", OneNoteFixture.Create(".one"), TestActor.Value));
        await AcquireAsync(service, note);
        await AcquireAsync(service, section);
        foreach (byte[] bytes in new byte[][] { [0x61, 0x00], [0xc0, 0x80], [0xe2, 0x82], [0xff] })
        {
            await Assert.ThrowsAsync<InvalidDataException>(() => SaveAsync(service, note, bytes, "invalid"));
            await Assert.ThrowsAsync<InvalidDataException>(() => service.CreateAsync("/invalid.md", bytes, TestActor.Value).AsTask());
        }
        var overflow = OneNoteFixture.Create(".one");
        WriteUInt64LittleEndian(overflow.AsSpan(0xac), ulong.MaxValue - 1);
        var wrongLength = OneNoteFixture.Create(".one");
        WriteUInt64LittleEndian(wrongLength.AsSpan(0xc4), (ulong)wrongLength.Length - 1);
        var requiredChunkMissing = OneNoteFixture.Create(".one");
        requiredChunkMissing.AsSpan(0xa0, 12).Clear();
        var wrongVersion = OneNoteFixture.Create(".one");
        WriteUInt32LittleEndian(wrongVersion.AsSpan(0x44), 0x1b);
        var nestedZip = OneNoteFixture.Create(".one").Concat(MinimalXlsx.Create()).ToArray();
        WriteUInt64LittleEndian(nestedZip.AsSpan(0xc4), (ulong)nestedZip.Length);
        foreach (var bytes in new[] { OneNoteFixture.Create(".onetoc2"), OneNoteFixture.Create(".one")[..1023],
                     overflow, wrongLength, requiredChunkMissing, wrongVersion, nestedZip })
            await Assert.ThrowsAsync<InvalidDataException>(() => SaveAsync(service, section, bytes, "invalid"));
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            service.CreateAsync("/hidden.bin", OneNoteFixture.Create(".one"), TestActor.Value).AsTask());
        Assert.Equal(1UL, (await provider.Documents.ReadControlAsync(section.ResourceId))!.Head.LatestRevisionNumber);
        Assert.Empty((await provider.Documents.ExportDocumentAsync(note.ResourceId))!.Receipts);

        var opaque = Assert.IsType<DocumentHead>(await service.CreateAsync("/opaque.bin", [0xff, 0], TestActor.Value));
        var snapshot = (await provider.Documents.ExportDocumentAsync(opaque.ResourceId))!;
        var package = opaque.Package with { IsOpaqueHostContent = false, HostFileExtension = ".txt" };
        const string forgedPath = "/opaque.txt";
        var forgedHead = opaque with { Package = package, Path = forgedPath, PathKey = StorageIds.PathKey(forgedPath) };
        var forged = snapshot with
        {
            Current = snapshot.Current with { Head = forgedHead },
            ApplicationRevisions = [snapshot.ApplicationRevisions[0] with { Package = package }],
            PathClaims = [forgedHead.PathKey],
        };
        forged = forged with { Current = forged.Current with { Head = forgedHead with
        { Counters = forgedHead.Counters with { StoredBytes = NormalizedDocumentRecovery.StoredBytes(forged) } } } };
        NormalizedDocumentRecovery.Validate(forged, provider.Limits);
        var recovery = new InMemoryDocumentRepository(provider.Content);
        var receipt = new RecoveryReceipt(Guid.NewGuid(), new string('a', 64), 1, 1);
        await Assert.ThrowsAsync<StorageCorruptionException>(() => recovery.ImportRecoveryAsync(new([forged], []), receipt).AsTask());
        Assert.Null(await recovery.FindAsync(new DocumentIdentity.Resource(opaque.ResourceId)));
        var graph = new NormalizedSnapshotGraphSource(forged, provider.Content, provider.Limits);
        await Assert.ThrowsAsync<StorageCorruptionException>(() => graph.VerifyPackagesAsync(portableEntryLimit: 256).AsTask());
    }

    private static async Task AcquireAsync(CellBridgeDocumentService service, DocumentHead head) =>
        Assert.True((await new SharedDocumentLocks(service).ApplyAsync(head.ResourceId, HostLockOperation.Acquire,
            "host", TestActor.Value)).Success);

    private static async Task<WholeFileSaveResult> SaveAsync(CellBridgeDocumentService service, DocumentHead initial, byte[] bytes,
        string key, long? lifecycle = null, ulong? revision = null, string? token = "host")
    {
        using var input = new MemoryStream(bytes);
        return await service.SaveWholeFileIfCurrentAsync(initial.ResourceId, input, key, TestActor.Value,
            lifecycle ?? initial.LifecycleGeneration, revision ?? initial.LatestRevisionNumber, token);
    }

    private sealed class PausedPublication(IDocumentRepository inner) : RepositoryTestProxy(inner)
    {
        internal TaskCompletionSource<PreparedDocumentPublication> Prepared { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        internal TaskCompletionSource Continue { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);

        public override async ValueTask<PublicationResult> PublishAsync(PreparedDocumentPublication publication, CancellationToken ct = default)
        {
            Prepared.TrySetResult(publication);
            await Continue.Task.WaitAsync(ct);
            return await base.PublishAsync(publication, ct);
        }
    }
}
