using System.IO.Compression;
using System.Security.Cryptography;
using CellBridge.Admin;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.FssHttp.Tests;

public sealed class StreamingImportTests
{
    private static readonly SubjectIdentity Owner = new("local:owner", "owner", "Owner");

    [Fact]
    public async Task ImportsNonSeekableOfficeStreamWithBoundedReadsAndStableRevision()
    {
        var provider = TestStorage.Memory();
        var service = new CellBridgeDocumentService(provider);
        var id = Guid.NewGuid();
        var bytes = MultiChunkDocument();
        await using var source = new SequentialStream(bytes);
        var head = await service.ImportStreamAsync(id, "/shared/stream.docx", source, Owner, TestActor.Value);

        Assert.NotNull(head);
        Assert.True(source.CanRead);
        Assert.InRange(source.LargestRequest, 1, 65536);
        Assert.Equal(id, head.ResourceId);
        Assert.Equal(Owner.Subject, head.Security.Owner);
        Assert.Equal(TestActor.Value.Identity.Subject, head.Security.CreatedBy!.Subject);
        Assert.NotNull(head.Package.ZipIndexSha256);
        Assert.Equal(Convert.ToHexStringLower(SHA256.HashData(bytes)), head.Package.ContentSha256);
        Assert.Equal(bytes, await TestStorage.ReadPackageAsync(provider, head.Package));
        await using var duplicate = new SequentialStream(bytes);
        Assert.Null(await service.ImportStreamAsync("/shared/stream.docx", duplicate, Owner, TestActor.Value));
        Assert.Equal(0, duplicate.LargestRequest);
    }

    [Fact]
    public async Task DirectoryImportPreservesMultiChunkOfficeBytes()
    {
        var directory = Directory.CreateTempSubdirectory();
        try
        {
            var bytes = MultiChunkDocument();
            await File.WriteAllBytesAsync(Path.Combine(directory.FullName, "large.docx"), bytes);
            var provider = TestStorage.Memory();
            var service = new CellBridgeDocumentService(provider);
            Assert.Equal((1, 0), await DocumentImports.ImportDirectoryAsync(service, directory.FullName, Owner));
            var head = await provider.Documents.FindAsync(new DocumentIdentity.Resource(
                Assert.Single(await provider.Documents.ListAsync(0, 10)).ResourceId));
            Assert.NotNull(head);
            Assert.Equal(bytes, await TestStorage.ReadPackageAsync(provider, head.Package));
        }
        finally { directory.Delete(recursive: true); }
    }

    [Fact]
    public async Task AdminResumesAnInterruptedTransferAndPreservesPublishedPaths()
    {
        var root = Directory.CreateTempSubdirectory();
        try
        {
            var source = root.CreateSubdirectory("source").FullName;
            var resume = Path.Combine(root.FullName, "transfers");
            var options = AdminArguments.Parse(["import-directory", "--directory", source, "--owner", Owner.Subject,
                "--resume-directory", resume]);
            var bytes = MultiChunkDocument();
            var path = Path.Combine(source, "large.docx");
            await File.WriteAllBytesAsync(path, bytes);
            var provider = TestStorage.Memory();
            var service = new CellBridgeDocumentService(provider);
            var importer = new CellBridgeActor(new("system:imports", "imports", "Document imports"), CanCreate: true);

            using (var handle = File.OpenHandle(path))
            {
                var transfer = await DocumentImports.PrepareTransferAsync(handle, resume, bytes.Length, default);
                Assert.Equal(Convert.ToHexStringLower(SHA256.HashData(bytes)), transfer.Sha256);
                var interrupted = transfer with
                {
                    OpenRead = (_, _) => ValueTask.FromResult<Stream>(
                        new MemoryStream(bytes, 0, ResumableFileTransfer.BlockSize, writable: false)),
                };
                await Assert.ThrowsAsync<EndOfStreamException>(() =>
                    service.ImportResumableAsync("/shared/large.docx", interrupted, Owner, importer).AsTask());
            }
            Assert.Empty(await provider.Documents.ListAsync(0, 10));
            Assert.NotEmpty(Directory.EnumerateFiles(resume));

            Assert.Equal((1, 0), await DocumentImports.ImportDirectoryAsync(service, options["directory"], Owner,
                resumeDirectory: options["resume-directory"]));
            Assert.Empty(Directory.EnumerateFiles(resume));
            var id = Assert.Single(await provider.Documents.ListAsync(0, 10)).ResourceId;
            var saved = await provider.Documents.FindAsync(new DocumentIdentity.Resource(id));
            Assert.NotNull(saved);
            Assert.Equal(bytes, await TestStorage.ReadPackageAsync(provider, saved.Package));
            // With no checkpoints the source need not be opened or hashed again.
            using var exclusive = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.None);
            Assert.Equal((0, 1), await DocumentImports.ImportDirectoryAsync(service, source, Owner, resumeDirectory: resume));
        }
        finally { root.Delete(recursive: true); }
    }

    [Fact]
    public async Task AdminCleansAnInterruptedImportOnlyWhenThePublishedContentMatches()
    {
        var root = Directory.CreateTempSubdirectory();
        try
        {
            var source = root.CreateSubdirectory("source").FullName;
            var resume = Path.Combine(root.FullName, "transfers");
            var bytes = MultiChunkDocument();
            var path = Path.Combine(source, "large.docx");
            await File.WriteAllBytesAsync(path, bytes);
            var service = new CellBridgeDocumentService(TestStorage.Memory());
            var importer = new CellBridgeActor(new("system:imports", "imports", "Document imports"), CanCreate: true);
            using (var handle = File.OpenHandle(path))
            {
                var transfer = await DocumentImports.PrepareTransferAsync(handle, resume, bytes.Length, default);
                var interrupted = transfer with
                {
                    OpenRead = (_, _) => ValueTask.FromResult<Stream>(new MemoryStream(bytes, 0, ResumableFileTransfer.BlockSize)),
                };
                await Assert.ThrowsAsync<EndOfStreamException>(() =>
                    service.ImportResumableAsync("/shared/large.docx", interrupted, Owner, importer).AsTask());
            }
            Assert.Equal((1, 0), await DocumentImports.ImportDirectoryAsync(service, source, Owner));
            Assert.Equal(2, Directory.GetFiles(resume).Length);
            Assert.Equal((0, 1), await DocumentImports.ImportDirectoryAsync(service, source, Owner, resumeDirectory: resume));
            Assert.Empty(Directory.GetFiles(resume));
        }
        finally { root.Delete(recursive: true); }
    }

    [Fact]
    public async Task AdminRejectsOverlappingDirectoriesAndOversizedTransfersBeforeStaging()
    {
        var root = Directory.CreateTempSubdirectory();
        try
        {
            var provider = TestStorage.Memory(new StorageLimits { MaxDocumentBytes = 2 });
            var service = new CellBridgeDocumentService(provider);
            var source = root.CreateSubdirectory("source").FullName;
            await File.WriteAllBytesAsync(Path.Combine(source, "large.xlsx"), [1, 2, 3]);
            await Assert.ThrowsAsync<UsageException>(() => DocumentImports.ImportDirectoryAsync(
                service, source, Owner, resumeDirectory: Path.Combine(source, ".")));
            if (!OperatingSystem.IsWindows())
            {
                var alias = Directory.CreateSymbolicLink(Path.Combine(root.FullName, "alias"), source);
                await Assert.ThrowsAsync<UsageException>(() => DocumentImports.ImportDirectoryAsync(
                    service, alias.FullName, Owner, resumeDirectory: source));
                var parentAlias = Directory.CreateSymbolicLink(Path.Combine(root.FullName, "parent-alias"), root.FullName);
                await Assert.ThrowsAsync<UsageException>(() => DocumentImports.ImportDirectoryAsync(
                    service, source, Owner, resumeDirectory: Path.Combine(parentAlias.FullName, "source")));
            }
            var resume = Path.Combine(root.FullName, "transfers");
            await Assert.ThrowsAsync<StorageQuotaExceededException>(() => DocumentImports.ImportDirectoryAsync(
                service, source, Owner, resumeDirectory: resume));
            Assert.False(Directory.Exists(resume));
            Assert.Empty(await provider.Documents.ListAsync(0, 10));
        }
        finally { root.Delete(recursive: true); }
    }

    [Fact]
    public async Task AdminReadsIndependentOffsetsAndDetectsLengthChanges()
    {
        var root = Directory.CreateTempSubdirectory();
        try
        {
            var file = Path.Combine(root.FullName, "test.docx");
            await File.WriteAllBytesAsync(file, [1, 2, 3, 4]);
            using var handle = File.OpenHandle(file, access: FileAccess.ReadWrite);
            var transfer = await DocumentImports.PrepareTransferAsync(handle, root.FullName, 4, default);
            await using var first = await transfer.OpenRead(0, default);
            await using var second = await transfer.OpenRead(2, default);
            Assert.Equal(3, second.ReadByte());
            Assert.Equal(1, first.ReadByte());
            Assert.Equal(4, second.ReadByte());
            Assert.Equal(-1, second.ReadByte());
            RandomAccess.SetLength(handle, 5);
            await Assert.ThrowsAsync<IOException>(() => first.CopyToAsync(Stream.Null));
        }
        finally { root.Delete(recursive: true); }
    }

    [Fact]
    public async Task RejectsOversizeOrChangingStreamsWithoutPublishing()
    {
        const long limit = 10L << 30;
        var provider = TestStorage.Memory(new StorageLimits { MaxDocumentBytes = limit });
        var service = new CellBridgeDocumentService(provider);
        using var oversized = new ReportedLengthStream(limit + 1);
        var error = await Assert.ThrowsAsync<StorageQuotaExceededException>(() =>
            service.ImportStreamAsync("/large.xlsx", oversized, Owner, TestActor.Value).AsTask());
        Assert.Equal(limit, error.Limit);
        Assert.Equal(0, oversized.Position);
        foreach (long length in new long[] { 2, 4 })
        {
            using var changed = new ReportedLengthStream(length);
            await Assert.ThrowsAsync<IOException>(() =>
                service.ImportStreamAsync("/changed.xlsx", changed, Owner, TestActor.Value).AsTask());
        }
        Assert.Empty(await provider.Documents.ListAsync(0, 10));
    }

    [Fact]
    public async Task NonOfficeImportsAndResumableSavesRejectLengthsAboveArrayLimitBeforeReading()
    {
        var provider = TestStorage.Memory(new StorageLimits { MaxDocumentBytes = 10L << 30 });
        var service = new CellBridgeDocumentService(provider);
        long length = (long)Array.MaxLength + 1;
        using var oversized = new ReportedLengthStream(length);
        var error = await Assert.ThrowsAsync<StorageQuotaExceededException>(() =>
            service.ImportStreamAsync("/large.txt", oversized, Owner, TestActor.Value).AsTask());
        Assert.Equal(Array.MaxLength, error.Limit);
        Assert.Equal(0, oversized.Position);
        var transfer = new ResumableFileTransfer(Path.GetTempPath(), Guid.NewGuid(), length, new string('a', 64),
            (_, _) => throw new InvalidOperationException());
        await Assert.ThrowsAsync<StorageQuotaExceededException>(() =>
            service.ImportResumableAsync("/large.txt", transfer, Owner, TestActor.Value).AsTask());
        var head = (await service.CreateAsync("/note.txt", "note"u8.ToArray(), TestActor.Value))!;
        await Assert.ThrowsAsync<StorageQuotaExceededException>(() =>
            service.SaveResumableAsync(head.ResourceId, transfer, "large", TestActor.Value, 1, 1).AsTask());
    }

    [Fact]
    public async Task NonSeekableStreamsStillEnforceAuthorizationAndSizeBeforePublication()
    {
        var provider = TestStorage.Memory(new StorageLimits { MaxDocumentBytes = 2 });
        var service = new CellBridgeDocumentService(provider);
        await using var source = new SequentialStream([1, 2, 3]);
        await Assert.ThrowsAsync<UnauthorizedAccessException>(() =>
            service.ImportStreamAsync("/large.xlsx", source, Owner, new(Owner)).AsTask());
        Assert.Equal(0, source.LargestRequest);
        await Assert.ThrowsAsync<StorageQuotaExceededException>(() =>
            service.ImportStreamAsync("/large.xlsx", source, Owner, TestActor.Value).AsTask());
        Assert.Empty(await provider.Documents.ListAsync(0, 10));
    }

    [Fact]
    public async Task ImportsOnlyRemainingBytesAndRejectsCorruptPackages()
    {
        var provider = TestStorage.Memory();
        var service = new CellBridgeDocumentService(provider);
        using var invalid = new MemoryStream("PK-invalid"u8.ToArray());
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            service.ImportStreamAsync("/doc.docx", invalid, Owner, TestActor.Value).AsTask());
        var bytes = MinimalDocx.Create();
        using var prefixed = new MemoryStream([1, 2, .. bytes]) { Position = 2 };
        var saved = await service.ImportStreamAsync("/doc.docx", prefixed, Owner, TestActor.Value);
        Assert.NotNull(saved);
        Assert.Equal(bytes, await TestStorage.ReadPackageAsync(provider, saved.Package));
    }

    private static byte[] MultiChunkDocument()
    {
        using var file = new MemoryStream();
        file.Write(MinimalDocx.Create());
        using (var package = new ZipArchive(file, ZipArchiveMode.Update, leaveOpen: true))
        {
            using var entry = package.CreateEntry("customXml/item1.xml", CompressionLevel.NoCompression).Open();
            entry.Write("<sample>"u8);
            var repeated = new byte[FsshttpdChunker.DefaultChunkSize];
            repeated.AsSpan().Fill((byte)'a');
            for (int i = 0; i < 4; i++) entry.Write(repeated);
            entry.Write("</sample>"u8);
        }
        return file.ToArray();
    }

    private sealed class ReportedLengthStream(long length) : MemoryStream([1, 2, 3])
    {
        public override long Length => length;
    }

    private sealed class SequentialStream(byte[] data) : MemoryStream(data, writable: false)
    {
        public int LargestRequest { get; private set; }
        public override bool CanSeek => false;
        public override long Length => throw new NotSupportedException();
        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }
        public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
        {
            LargestRequest = Math.Max(LargestRequest, buffer.Length);
            return base.ReadAsync(buffer[..Math.Min(buffer.Length, 17003)], cancellationToken);
        }
    }
}
