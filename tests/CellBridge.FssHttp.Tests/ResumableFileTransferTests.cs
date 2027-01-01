using System.IO.Compression;
using System.Security.Cryptography;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.FssHttp.Tests;

public sealed class ResumableFileTransferTests : IDisposable
{
    private const int Block = ResumableFileTransfer.BlockSize;
    private static readonly CellBridgeActor Actor = TestActor.Value;
    private readonly DirectoryInfo directory = Directory.CreateTempSubdirectory();
    private readonly StorageProvider provider = TestStorage.Memory(new StorageLimits { MaxObjectBytes = 2 << 20 });

    public void Dispose() => directory.Delete(recursive: true);

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task RestartRechecksBlocksAndDropsUncommittedTails(bool corrupt)
    {
        var service = new CellBridgeDocumentService(provider);
        var bytes = Document();
        var transfer = Transfer(bytes);
        var interrupted = transfer with { OpenRead = (_, _) => Range(bytes, 0, 2 * Block + 97) };
        await Assert.ThrowsAsync<EndOfStreamException>(() =>
            service.ImportResumableAsync("/book.docx", interrupted, Actor.Identity, Actor).AsTask());
        Assert.Empty(await provider.Documents.ListAsync(0, 1));
        var part = Assert.Single(directory.GetFiles("*.part"));
        Assert.Equal(2 * Block, part.Length);
        await using (var data = part.OpenWrite())
        {
            if (corrupt)
            {
                data.Position = Block + 42;
                data.WriteByte((byte)(bytes[Block + 42] ^ 1));
            }
            data.SetLength(2 * Block + 17);
        }
        await using (var journal = Assert.Single(directory.GetFiles("*.blocks")).Open(FileMode.Append))
            journal.WriteByte(123);

        long resumed = -1;
        var retry = transfer with { OpenRead = (offset, _) => Range(bytes, resumed = offset, bytes.Length) };
        var restarted = new CellBridgeDocumentService(provider);
        var head = await restarted.ImportResumableAsync("/book.docx", retry, Actor.Identity, Actor);
        Assert.NotNull(head);
        Assert.Equal(corrupt ? Block : 2 * Block, resumed);
        Assert.Equal(bytes, await TestStorage.ReadPackageAsync(provider, head.Package));
        Assert.Empty(directory.GetFiles());
        var noRead = transfer with { OpenRead = (_, _) => throw new InvalidOperationException() };
        Assert.Null(await restarted.ImportResumableAsync("/book.docx", noRead, Actor.Identity, Actor));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task ExistingImportCleansOnlyMatchingCheckpoints(bool matches)
    {
        var service = new CellBridgeDocumentService(provider);
        var bytes = Document(5);
        var transfer = Transfer(bytes);
        var interrupted = transfer with { OpenRead = (_, _) => Range(bytes, 0, Block) };
        await Assert.ThrowsAsync<EndOfStreamException>(() =>
            service.ImportResumableAsync("/existing.docx", interrupted, Actor.Identity, Actor).AsTask());
        if (!matches) bytes[^1] ^= 1; // Same length, different ZIP comment.
        Assert.NotNull(await service.ImportAsync("/existing.docx", bytes, Actor.Identity, Actor));
        var noRead = transfer with { OpenRead = (_, _) => throw new InvalidOperationException() };
        Assert.Null(await service.ImportResumableAsync("/existing.docx", noRead, Actor.Identity, Actor));
        Assert.Equal(matches ? 0 : 2, directory.GetFiles().Length);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task ImportRechecksTheWinnerWhenAnotherWriterCreatesThePathDuringTransfer(bool matches)
    {
        var service = new CellBridgeDocumentService(provider);
        var bytes = MinimalDocx.Create("transfer");
        var transfer = Transfer(bytes) with
        {
            OpenRead = async (offset, _) =>
            {
                var winner = matches ? bytes : MinimalDocx.Create("different");
                Assert.NotNull(await service.ImportAsync("/race.docx", winner, Actor.Identity, Actor));
                return await Range(bytes, offset, bytes.Length);
            },
        };
        Assert.Null(await service.ImportResumableAsync("/race.docx", transfer, Actor.Identity, Actor));
        Assert.Equal(matches ? 0 : 2, directory.GetFiles().Length);
    }

    [Fact]
    public async Task CommittedImportSurvivesAChangeInCheckpointDirectoryPermissions()
    {
        if (OperatingSystem.IsWindows()) return;
        var service = new CellBridgeDocumentService(provider);
        var bytes = MinimalDocx.Create();
        var original = File.GetUnixFileMode(directory.FullName);
        var transfer = Transfer(bytes) with
        {
            OpenRead = (offset, _) =>
            {
                if (!OperatingSystem.IsWindows())
                    File.SetUnixFileMode(directory.FullName, original | UnixFileMode.GroupRead);
                return Range(bytes, offset, bytes.Length);
            },
        };
        var head = await service.ImportResumableAsync("/committed.docx", transfer, Actor.Identity, Actor);
        Assert.NotNull(head);
        Assert.Equal(transfer.Sha256, head.Package.ContentSha256);
        Assert.Equal(2, directory.GetFiles().Length);
        File.SetUnixFileMode(directory.FullName, original);
        Assert.Null(await service.ImportResumableAsync("/committed.docx", transfer, Actor.Identity, Actor));
        Assert.Empty(directory.GetFiles());
    }

    [Fact]
    public async Task CleanupCannotDeleteFilesWhileTheSameTransferIsLeased()
    {
        var service = new CellBridgeDocumentService(provider);
        var bytes = MinimalDocx.Create();
        var transfer = Transfer(bytes);
        var interrupted = transfer with { OpenRead = (_, _) => Range(bytes, 0, 1) };
        await Assert.ThrowsAsync<EndOfStreamException>(() =>
            service.ImportResumableAsync("/leased.docx", interrupted, Actor.Identity, Actor).AsTask());
        Assert.NotNull(await service.ImportAsync("/leased.docx", bytes, Actor.Identity, Actor));
        var part = Assert.Single(directory.GetFiles("*.part"));
        var leasePath = Path.ChangeExtension(part.FullName, ".lock");
        using (ConfidentialFileSystem.CreateFile(leasePath))
        {
            Assert.Null(await service.ImportResumableAsync("/leased.docx", transfer, Actor.Identity, Actor));
            Assert.True(File.Exists(leasePath));
            Assert.True(File.Exists(part.FullName));
            Assert.Single(directory.GetFiles("*.blocks"));
        }
        Assert.Null(await service.ImportResumableAsync("/leased.docx", transfer, Actor.Identity, Actor));
        Assert.Empty(directory.GetFiles());
    }

    [Fact]
    public async Task ReplayReturnsTheReceiptWhileAnotherProcessHoldsTheCleanupLease()
    {
        var service = new CellBridgeDocumentService(provider);
        var head = (await service.CreateAsync("/leased.docx", MinimalDocx.Create(), Actor))!;
        var id = head.ResourceId;
        Assert.True((await new SharedDocumentLocks(service).ApplyAsync(id, HostLockOperation.Acquire, "lock", Actor)).Success);
        var bytes = Document(5);
        var transfer = Transfer(bytes);
        var interrupted = transfer with { OpenRead = (_, _) => Range(bytes, 0, Block) };
        await Assert.ThrowsAsync<EndOfStreamException>(() =>
            service.SaveResumableAsync(id, interrupted, "save", Actor, 1, 1, "lock").AsTask());
        using var upload = new MemoryStream(bytes);
        var saved = await service.SaveWholeFileIfCurrentAsync(id, upload, "save", Actor, 1, 1, "lock");
        var part = Assert.Single(directory.GetFiles("*.part"));
        var noRead = transfer with { OpenRead = (_, _) => throw new InvalidOperationException() };
        using (ConfidentialFileSystem.CreateFile(Path.ChangeExtension(part.FullName, ".lock")))
        {
            var replay = await service.SaveResumableAsync(id, noRead, "save", Actor, 1, 1, "lock");
            Assert.True(replay.IsReplay);
            Assert.Equal(saved.Revision, replay.Revision);
            Assert.Equal(Block, Assert.Single(directory.GetFiles("*.part")).Length);
            Assert.Equal(SHA256.HashSizeInBytes, Assert.Single(directory.GetFiles("*.blocks")).Length);
        }
        Assert.True((await service.SaveResumableAsync(id, noRead, "save", Actor, 1, 1, "lock")).IsReplay);
        Assert.Empty(directory.GetFiles());
    }

    [Fact]
    public async Task SaveReplayCleansOnlyItsOwnCheckpointAfterMatchingTheReceipt()
    {
        var service = new CellBridgeDocumentService(provider);
        var head = (await service.CreateAsync("/replay.docx", MinimalDocx.Create(), Actor))!;
        var id = head.ResourceId;
        Assert.True((await new SharedDocumentLocks(service).ApplyAsync(id, HostLockOperation.Acquire, "lock", Actor)).Success);
        var bytes = Document(5);
        var transfer = Transfer(bytes);
        var interrupted = transfer with { OpenRead = (_, _) => Range(bytes, 0, Block) };
        foreach (var key in new[] { "other", "save" })
            await Assert.ThrowsAsync<EndOfStreamException>(() =>
                service.SaveResumableAsync(id, interrupted, key, Actor, 1, 1, "lock").AsTask());

        // Publish through the ordinary upload path so the resumable files outlive the commit.
        using var upload = new MemoryStream(bytes);
        await service.SaveWholeFileIfCurrentAsync(id, upload, "save", Actor, 1, 1, "lock");
        var noRead = transfer with { OpenRead = (_, _) => throw new InvalidOperationException() };
        await Assert.ThrowsAsync<WholeFileSaveConflictException>(() =>
            service.SaveResumableAsync(id, noRead, "save", Actor, 1, 1, "wrong").AsTask());
        Assert.Equal(4, directory.GetFiles().Length);
        Assert.True((await service.SaveResumableAsync(id, noRead, "save", Actor, 1, 1, "lock")).IsReplay);
        Assert.Single(directory.GetFiles("*.part"));
        Assert.Single(directory.GetFiles("*.blocks"));
        Assert.True((await service.SaveResumableAsync(id, noRead, "save", Actor, 1, 1, "lock")).IsReplay);
        Assert.Equal(2, directory.GetFiles().Length);
    }

    [Fact]
    public async Task WholeFileSaveResumesUnderLockAndReplaysWithoutReadingTheSource()
    {
        var service = new CellBridgeDocumentService(provider);
        var bytes = Document();
        var head = await service.ImportStreamAsync("/book.docx", new MemoryStream(bytes), Actor.Identity, Actor);
        Assert.NotNull(head);
        var id = head.ResourceId;
        var before = head.Package.ContentSha256;
        bytes[^1] = (byte)'b'; // The last byte is a ZIP comment.
        var transfer = Transfer(bytes);
        var locks = new SharedDocumentLocks(service);
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Acquire, "lock", Actor)).Success);
        var interrupted = transfer with { OpenRead = (_, _) => Range(bytes, 0, Block + 13) };
        await Assert.ThrowsAsync<EndOfStreamException>(() =>
            service.SaveResumableAsync(id, interrupted, "save", Actor, 1, 1, "lock").AsTask());
        Assert.Equal(before, (await provider.Documents.FindAsync(new DocumentIdentity.Resource(id)))!.Package.ContentSha256);
        var noRead = transfer with { OpenRead = (_, _) => throw new InvalidOperationException() };
        await Assert.ThrowsAsync<DocumentOperationLockException>(() =>
            service.SaveResumableAsync(id, noRead, "save", Actor, 1, 1, "wrong").AsTask());
        var restarted = new CellBridgeDocumentService(provider);
        var retry = transfer with { OpenRead = (offset, _) =>
        {
            Assert.Equal(Block, offset);
            return Range(bytes, offset, bytes.Length);
        } };
        var saved = await restarted.SaveResumableAsync(id, retry, "save", Actor, 1, 1, "lock");
        Assert.Equal(2UL, saved.Revision.RevisionNumber);
        Assert.Equal(transfer.Sha256, saved.Revision.Package.ContentSha256);
        Assert.Equal(bytes, await TestStorage.ReadPackageAsync(provider, saved.Revision.Package));
        Assert.Equal(before, Convert.ToHexStringLower(SHA256.HashData(await TestStorage.ReadPackageAsync(provider, head.Package))));
        Assert.Empty(directory.GetFiles());
        Assert.True((await restarted.SaveResumableAsync(id, noRead, "save", Actor, 1, 1, "lock")).IsReplay);
        await Assert.ThrowsAsync<WholeFileSaveConflictException>(() =>
            restarted.SaveResumableAsync(id, noRead, "new-save", Actor, 1, 1, "lock").AsTask());
        await Assert.ThrowsAsync<WholeFileSaveConflictException>(() =>
            restarted.SaveResumableAsync(id, noRead with { Sha256 = before! }, "save", Actor, 1, 1, "lock").AsTask());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task ImportsAndSavesRespectOfficeCollaborationSettings(bool enabled)
    {
        var service = new CellBridgeDocumentService(provider)
        {
            OfficeCollaborationOptions = new() { EnableOfficeCollaboration = enabled },
        };
        var bytes = MinimalXlsx.Create();
        var head = (await service.ImportAsync("/bytes.xlsx", bytes, Actor.Identity, Actor))!;
        using var stream = new MemoryStream(bytes);
        var streamed = (await service.ImportStreamAsync("/stream.xlsx", stream, Actor.Identity, Actor))!;
        var resumed = (await service.ImportResumableAsync("/resume.xlsx", Transfer(bytes), Actor.Identity, Actor))!;
        await CheckIdsAsync(head.Package);
        await CheckIdsAsync(streamed.Package);
        await CheckIdsAsync(resumed.Package);

        var id = head.ResourceId;
        Assert.True((await new SharedDocumentLocks(service).ApplyAsync(id, HostLockOperation.Acquire, "lock", Actor)).Success);
        using var changed = new MemoryStream();
        changed.Write(bytes);
        using (var zip = new ZipArchive(changed, ZipArchiveMode.Update, leaveOpen: true))
        using (var media = zip.CreateEntry("xl/media/sample.bin", CompressionLevel.NoCompression).Open())
            media.Write(new byte[9 << 20]);
        changed.Position = 0;
        var saved = await service.SaveWholeFileIfCurrentAsync(id, changed, "stream", Actor, 1, 1, "lock");
        await CheckIdsAsync(saved.Revision.Package);
        var retry = await service.SaveResumableAsync(id, Transfer(bytes), "resume", Actor, 1, 2, "lock");
        await CheckIdsAsync(retry.Revision.Package);

        async Task CheckIdsAsync(DocumentPackage package)
        {
            Assert.Equal(enabled, package.ZipCollaborationIdsSha256 is not null);
            using var selected = Assert.IsType<ChunkMapStream>(await provider.Packages.OpenReadAsync(package));
            Assert.Equal(enabled, selected.ZipIndex!.HasVerifiedCollaborationIds(package));
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task UnchangedOrdinarySaveLeavesPendingEditsIntact(bool conditional)
    {
        var service = new CellBridgeDocumentService(provider);
        var bytes = MinimalDocx.Create();
        var head = (await service.CreateAsync("/unchanged.docx", bytes, Actor))!;
        var id = head.ResourceId;
        var rooms = Assert.IsAssignableFrom<ICollaborationRepository>(provider.Documents);
        var pending = new CollaborationState(new(Guid.NewGuid(), 1), head.LifecycleGeneration, head.ContentVersion, null);
        Assert.True(await rooms.TryApplyCollaborationAsync(id, head.StateVersion, new(null, pending, [], [])));
        Assert.True((await new SharedDocumentLocks(service).ApplyAsync(id, HostLockOperation.Acquire, "lock", Actor)).Success);
        using var upload = new MemoryStream(bytes);
        var saved = conditional
            ? await service.SaveWholeFileIfCurrentAsync(id, upload, "save", Actor, 1, 1, "lock")
            : await service.SaveWholeFileAsync(id, upload, "save", Actor, "lock");
        Assert.False(saved.IsReplay);
        Assert.Equal(head.LatestRevisionNumber, saved.Revision.RevisionNumber);
        Assert.Equal(head.Package, saved.Revision.Package);
        Assert.Equal(pending, (await rooms.ReadCollaborationAsync(id, null)).State);
    }

    [Fact]
    public async Task PendingRoomPreservesCheckpointAndRetryInvalidatesCleanRoom()
    {
        var service = new CellBridgeDocumentService(provider);
        var head = (await service.CreateAsync("/pending.docx", MinimalDocx.Create(), Actor))!;
        var id = head.ResourceId;
        var rooms = Assert.IsAssignableFrom<ICollaborationRepository>(provider.Documents);
        var pending = new CollaborationState(new(Guid.NewGuid(), 1), head.LifecycleGeneration, head.ContentVersion, null);
        var locks = new SharedDocumentLocks(service);
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Acquire, "lock", Actor)).Success);
        var locked = (await provider.Documents.FindAsync(new DocumentIdentity.Resource(id)))!;
        var bytes = Document(9);
        var transfer = Transfer(bytes) with
        {
            OpenRead = async (offset, _) =>
            {
                // The first preflight passed. A collaborator edits during transfer.
                Assert.True(await rooms.TryApplyCollaborationAsync(id, locked.StateVersion, new(null, pending, [], [])));
                return await Range(bytes, offset, bytes.Length);
            },
        };
        var conflict = await Assert.ThrowsAsync<WholeFileSaveConflictException>(() =>
            service.SaveResumableAsync(id, transfer, "save", Actor, 1, 1, "lock").AsTask());
        Assert.Equal("The document has pending collaboration edits.", conflict.Message);
        Assert.Equal(locked.Counters.StoredBytes,
            (await provider.Documents.FindAsync(new DocumentIdentity.Resource(id)))!.Counters.StoredBytes);
        var noRead = transfer with { OpenRead = (_, _) => throw new InvalidOperationException() };
        await Assert.ThrowsAsync<WholeFileSaveConflictException>(() =>
            service.SaveResumableAsync(id, noRead, "another", Actor, 1, 1, "lock").AsTask());
        var claimedCurrent = noRead with { Length = head.Package.Length, Sha256 = head.Package.ContentSha256! };
        await Assert.ThrowsAsync<WholeFileSaveConflictException>(() =>
            service.SaveResumableAsync(id, claimedCurrent, "unverified", Actor, 1, 1, "lock").AsTask());
        using var ordinary = new MemoryStream(bytes);
        await Assert.ThrowsAsync<WholeFileSaveConflictException>(() =>
            service.SaveWholeFileIfCurrentAsync(id, ordinary, "ordinary", Actor, 1, 1, "lock").AsTask());
        Assert.Equal(locked.Counters.StoredBytes,
            (await provider.Documents.FindAsync(new DocumentIdentity.Resource(id)))!.Counters.StoredBytes);
        Assert.Equal(transfer.Length, Assert.Single(directory.GetFiles("*.part")).Length);
        Assert.Equal(3 * SHA256.HashSizeInBytes, Assert.Single(directory.GetFiles("*.blocks")).Length);
        Assert.Equal(pending, (await rooms.ReadCollaborationAsync(id, null)).State);
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Release, "lock", Actor)).Success);

        var restarted = new CellBridgeDocumentService(provider);
        var abandoned = await restarted.GetPendingCollaborationAsync(id, Actor);
        Assert.NotNull(abandoned);
        Assert.True(await restarted.TryDiscardPendingCollaborationAsync(abandoned, Actor));
        var current = (await provider.Documents.FindAsync(new DocumentIdentity.Resource(id)))!;
        Assert.Equal(head.Package, current.Package);
        var clean = new CollaborationState(new(Guid.NewGuid(), 1), current.LifecycleGeneration, current.ContentVersion,
            DateTime.UtcNow.AddHours(1));
        Assert.True(await rooms.TryApplyCollaborationAsync(id, current.StateVersion, new(null, clean, [], [])));
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Acquire, "lock", Actor)).Success);
        Assert.Equal(clean, (await rooms.ReadCollaborationAsync(id, null)).State);
        var saved = await restarted.SaveResumableAsync(id, noRead, "save", Actor, 1, 1, "lock");
        Assert.False(saved.IsReplay);
        Assert.Equal(2UL, saved.Revision.RevisionNumber);
        Assert.Equal(transfer.Sha256, saved.Revision.Package.ContentSha256);
        Assert.Null((await rooms.ReadCollaborationAsync(id, null)).State);
        Assert.Empty(directory.GetFiles());
    }

    [Fact]
    public async Task CollaborationCheckpointCanPublishItsOwnPendingRoom()
    {
        var service = new CellBridgeDocumentService(provider);
        var head = (await service.CreateAsync("/checkpoint.docx", MinimalDocx.Create(), Actor))!;
        var id = head.ResourceId;
        var rooms = Assert.IsAssignableFrom<ICollaborationRepository>(provider.Documents);
        var pending = new CollaborationState(new(Guid.NewGuid(), 1), head.LifecycleGeneration, head.ContentVersion, null);
        Assert.True(await rooms.TryApplyCollaborationAsync(id, head.StateVersion, new(null, pending, [], [])));
        Assert.True((await new SharedDocumentLocks(service).ApplyAsync(id, HostLockOperation.Acquire, "lock", Actor)).Success);
        var writer = Actor with
        {
            CollaborationScope = new(id, head.LifecycleGeneration, head.ContentVersion, head.Security.AuthorizationPolicy,
                head.Path, DateTimeOffset.UtcNow.AddHours(1), new(pending.Cursor, null, [], []), _ => ValueTask.FromResult(true)),
        };
        var saved = await service.SaveResumableAsync(id, Transfer(Document()), "publish", writer, 1, 1, "lock");
        Assert.Equal(2UL, saved.Revision.RevisionNumber);
        Assert.Null((await rooms.ReadCollaborationAsync(id, null)).State);
        Assert.Empty(directory.GetFiles());
    }

    [Fact]
    public async Task HistoryQuotaRejectsLargeReplacementBeforeReservingAnyBytes()
    {
        var limited = TestStorage.Memory(new StorageLimits { MaxHistoryRevisions = 1 });
        var service = new CellBridgeDocumentService(limited);
        var head = (await service.CreateAsync("/book.docx", MinimalDocx.Create(), Actor))!;
        var id = head.ResourceId;
        Assert.True((await new SharedDocumentLocks(service).ApplyAsync(id, HostLockOperation.Acquire, "lock", Actor)).Success);
        var before = await limited.Documents.FindAsync(new DocumentIdentity.Resource(id));
        using var replacement = new MemoryStream(Document(), writable: false);
        var failure = await Assert.ThrowsAsync<StorageQuotaExceededException>(() =>
            service.SaveWholeFileIfCurrentAsync(id, replacement, "save", Actor, 1, 1, "lock").AsTask());
        Assert.Equal("history revisions", failure.Budget);
        Assert.Equal(before, await limited.Documents.FindAsync(new DocumentIdentity.Resource(id)));
    }

    [Fact]
    public async Task NewGroupsCanSpanMultipleBatchesAndRemainReadableAfterRestore()
    {
        var service = new CellBridgeDocumentService(provider);
        var head = (await service.CreateAsync("/book.docx", MinimalDocx.Create(), Actor))!;
        var id = head.ResourceId;
        var locks = new SharedDocumentLocks(service);
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Acquire, "lock", Actor)).Success);
        using var replacement = new MemoryStream(Document(18), writable: false);
        var result = await service.SaveWholeFileIfCurrentAsync(id, replacement, "save", Actor, 1, 1, "lock");
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Release, "lock", Actor)).Success);
        var restored = await service.RestoreRevisionAsync(id, 1, 2, "restore", Actor);
        Assert.Equal(head.Package.ContentSha256, restored.Revision.Package.ContentSha256);
        Assert.Equal(replacement.ToArray(), await TestStorage.ReadPackageAsync(provider, result.Revision.Package));
    }

    [Fact]
    public async Task RejectsMismatchesAndUntrustedCallersWithoutPublishing()
    {
        var service = new CellBridgeDocumentService(provider);
        var bytes = MinimalDocx.Create();
        var transfer = Transfer(bytes);
        var noRead = transfer with { OpenRead = (_, _) => throw new InvalidOperationException() };
        await Assert.ThrowsAsync<UnauthorizedAccessException>(() =>
            service.ImportResumableAsync("/a.docx", noRead, Actor.Identity, new(Actor.Identity)).AsTask());
        await Assert.ThrowsAsync<StorageQuotaExceededException>(() =>
            service.ImportResumableAsync("/a.docx", noRead with { Length = (10L << 30) + 1 }, Actor.Identity, Actor).AsTask());
        Assert.Empty(directory.GetFiles());
        await Assert.ThrowsAsync<InvalidDataException>(() => service.ImportResumableAsync("/a.docx",
            transfer with { Length = bytes.Length - 1 }, Actor.Identity, Actor).AsTask());
        await Assert.ThrowsAsync<InvalidDataException>(() => service.ImportResumableAsync("/a.docx",
            transfer with { Sha256 = new string('0', 64) }, Actor.Identity, Actor).AsTask());
        Assert.All(directory.GetFiles(), file => Assert.Equal(0, file.Length));
        Assert.Empty(await provider.Documents.ListAsync(0, 1));
    }

    [Fact]
    public async Task RestartAfterCancellationUsesTheLastCompleteBlock()
    {
        using var cancellation = new CancellationTokenSource();
        var service = new CellBridgeDocumentService(provider);
        var bytes = Document();
        var transfer = Transfer(bytes);
        var cancelled = transfer with { OpenRead = (_, _) =>
            ValueTask.FromResult<Stream>(new CancelAfterBlock(bytes, cancellation)) };
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            service.ImportResumableAsync("/book.docx", cancelled, Actor.Identity, Actor, cancellation.Token).AsTask());
        Assert.Empty(await provider.Documents.ListAsync(0, 1));
        long resumed = -1;
        var retry = transfer with { OpenRead = (offset, _) => Range(bytes, resumed = offset, bytes.Length) };
        Assert.NotNull(await service.ImportResumableAsync("/book.docx", retry, Actor.Identity, Actor));
        Assert.Equal(Block, resumed);
    }

    [Theory]
    [InlineData(".part")]
    [InlineData(".blocks")]
    [InlineData(".lock")]
    public async Task ResolvesParentAliasesButRefusesLinkedFilesOnReceiveAndCleanup(string extension)
    {
        if (OperatingSystem.IsWindows()) return;
        var parent = directory.CreateSubdirectory("private");
        var alias = Directory.CreateSymbolicLink(Path.Combine(directory.FullName, "alias"), parent.FullName);
        var root = Path.Combine(alias.FullName, "transfers");
        var service = new CellBridgeDocumentService(provider);
        var bytes = MinimalDocx.Create();
        var transfer = Transfer(bytes) with { Directory = root };
        var interrupted = transfer with { OpenRead = (_, _) => Range(bytes, 0, 1) };
        await Assert.ThrowsAsync<EndOfStreamException>(() =>
            service.ImportResumableAsync("/linked.docx", interrupted, Actor.Identity, Actor).AsTask());
        var actual = Path.Combine(parent.FullName, "transfers");
        var part = Assert.Single(Directory.GetFiles(actual, "*.part"));
        var link = Path.ChangeExtension(part, extension);
        var target = Path.Combine(parent.FullName, "other");
        await using (var file = ConfidentialFileSystem.CreateFile(target))
            file.WriteByte(42);
        File.Delete(link);
        File.CreateSymbolicLink(link, target);
        await Assert.ThrowsAsync<IOException>(() =>
            service.ImportResumableAsync("/linked.docx", transfer, Actor.Identity, Actor).AsTask());
        Assert.NotNull(await service.ImportAsync("/linked.docx", bytes, Actor.Identity, Actor));
        Assert.Null(await service.ImportResumableAsync("/linked.docx", transfer, Actor.Identity, Actor));
        Assert.True(File.Exists(part));
        Assert.True(File.Exists(Path.ChangeExtension(part, ".blocks")));
        Assert.NotNull(new FileInfo(link).LinkTarget);
        Assert.Equal(new byte[] { 42 }, await File.ReadAllBytesAsync(target));
    }

    [Fact]
    public async Task RefusesSharedDirectoriesAndLinkedCheckpoints()
    {
        if (OperatingSystem.IsWindows()) return;
        var service = new CellBridgeDocumentService(provider);
        var transfer = Transfer(MinimalDocx.Create());
        var shared = directory.CreateSubdirectory("shared");
        File.SetUnixFileMode(shared.FullName, File.GetUnixFileMode(shared.FullName) | UnixFileMode.OtherRead);
        await Assert.ThrowsAsync<UnauthorizedAccessException>(() => service.ImportResumableAsync("/a.docx",
            transfer with { Directory = shared.FullName }, Actor.Identity, Actor).AsTask());
        var link = Path.Combine(directory.FullName, "link");
        Directory.CreateSymbolicLink(link, shared.FullName);
        await Assert.ThrowsAsync<IOException>(() => service.ImportResumableAsync("/a.docx",
            transfer with { Directory = link }, Actor.Identity, Actor).AsTask());
        Assert.Empty(shared.GetFiles());
    }

    private ResumableFileTransfer Transfer(byte[] data) => new(directory.FullName, Guid.NewGuid(), data.Length,
        Convert.ToHexStringLower(SHA256.HashData(data)), (offset, _) => Range(data, offset, data.Length));

    private static ValueTask<Stream> Range(byte[] data, long start, int end) =>
        ValueTask.FromResult<Stream>(new MemoryStream(data, (int)start, end - (int)start, writable: false));

    private sealed class CancelAfterBlock(byte[] bytes, CancellationTokenSource source) : MemoryStream(bytes)
    {
        public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
        {
            if (Position >= Block) source.Cancel();
            return base.ReadAsync(buffer, cancellationToken);
        }
    }

    private static byte[] Document(int mebibytes = 9)
    {
        using var file = new MemoryStream();
        file.Write(MinimalDocx.Create());
        using (var zip = new ZipArchive(file, ZipArchiveMode.Update, leaveOpen: true))
        {
            zip.Comment = "a";
            using var data = zip.CreateEntry("word/media/sample.bin", CompressionLevel.NoCompression).Open();
            var buffer = new byte[1 << 20];
            for (int i = 0; i < mebibytes; i++)
            {
                buffer.AsSpan().Fill((byte)i);
                data.Write(buffer);
            }
        }
        return file.ToArray();
    }
}
