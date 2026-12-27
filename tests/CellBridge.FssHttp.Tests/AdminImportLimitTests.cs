using CellBridge.Admin;
using CellBridge.AspNetCore;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.FssHttp.Tests;

public sealed class AdminImportLimitTests
{
    [Fact]
    public async Task RejectsOversizeFileBeforeReadingOrCreatingDocument()
    {
        var directory = Directory.CreateTempSubdirectory();
        try
        {
            await File.WriteAllBytesAsync(Path.Combine(directory.FullName, "large.docx"), [1, 2, 3]);
            var provider = TestStorage.Memory(new StorageLimits { MaxDocumentBytes = 2 });
            var error = await Assert.ThrowsAsync<StorageQuotaExceededException>(() => DocumentImports.ImportDirectoryAsync(
                new CellBridgeDocumentService(provider), directory.FullName, new SubjectIdentity("local:id", "id", "Owner")));
            Assert.Equal(2, error.Limit);
            Assert.Empty(await provider.Documents.ListAsync(0, 10));
        }
        finally { directory.Delete(recursive: true); }
    }

    [Fact]
    public async Task ChecksLengthBeforeAllocatingAndDetectsGrowthAtLimit()
    {
        using var tooLarge = new SizedStream(long.MaxValue);
        await Assert.ThrowsAsync<StorageQuotaExceededException>(() => DocumentImports.ReadDocumentAsync(tooLarge, 2, default));
        Assert.Equal(0, tooLarge.Position);

        using var growing = new SizedStream(2);
        await Assert.ThrowsAsync<StorageQuotaExceededException>(() => DocumentImports.ReadDocumentAsync(growing, 2, default));
        Assert.Equal(3, growing.Position);

        using var exact = new SizedStream(4);
        Assert.Equal(new byte[] { 1, 2, 3, 4 }, await DocumentImports.ReadDocumentAsync(exact, 4, default));
    }

    private sealed class SizedStream(long length) : MemoryStream([1, 2, 3, 4])
    {
        public override long Length => length;
    }
}
