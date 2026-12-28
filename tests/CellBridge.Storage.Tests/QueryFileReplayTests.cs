using System.IO.Pipelines;
using CellBridge.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.FileSystem;
using CellBridge.Storage.PostgreSql;

namespace CellBridge.Storage.Tests;

[Collection("PostgreSQL")]
public sealed class QueryFileReplayTests
{
    [Fact]
    public async Task VerifiedFilesStayBoundToTheOriginalObjectsForCaptureAndReplay()
    {
        using var root = new PortabilityTests.TemporaryFiles();
        var path = root.Path("objects");
        await VerifyReplayAsync(new FileSystemContentStore(path), path, QueryResponseSpool.OpenFileLimit + 2);
    }

    [PostgreSqlFact]
    public Task ReservedFilesAlsoBypassScratchStorage() =>
        RepositoryTestDatabase.WithDatabase(new(), async database =>
        {
            using var root = new PortabilityTests.TemporaryFiles();
            var path = root.Path("objects");
            await VerifyReplayAsync(new PostgreSqlFileSystemContentStore(database, path), path, 3);
        });

    private static async Task VerifyReplayAsync(IContentStore store, string path, int count)
    {
        var random = new Random(87);
        var items = new List<(DataElement Element, ContentHandle Handle)>();
        var expected = new List<byte[]>();
        for (int i = 0; i < count; i++)
        {
            byte[] bytes = new byte[i == 0 || i == count - 1 ? QueryResponseSpool.MemoryBytes + 1 : 1024];
            random.NextBytes(bytes);
            expected.Add(bytes);
            items.Add((Element((uint)i), await store.WriteAsync(new MemoryStream(bytes))));
        }
        items.Add((Element((uint)count), items[0].Handle));
        expected.Add(expected[0]);
        items.Add((Element((uint)count + 1), await store.WriteAsync(new MemoryStream())));
        expected.Add([]);

        await using var spool = new QueryResponseSpool(openFile: () => throw new InvalidOperationException("unexpected spill"));
        var wrapper = await spool.ReadWrapperAsync(store, items[0].Element, items[0].Handle, int.MaxValue, default);
        wrapper.Data![0]++;
        await spool.StageAsync(store, items[1..], int.MaxValue, default);
        Assert.False(spool.IsOnDisk);
        Assert.All(items, item => Assert.Null(item.Element.Data));
        Assert.True(spool.PayloadEquals(items[0].Element, items[count].Element, default));
        Assert.False(spool.PayloadEquals(items[0].Element, wrapper, default));

        // Unix permits replacing an open file's name. Neither the live handles
        // nor the descriptor-limited views may follow that replacement.
        if (OperatingSystem.IsLinux())
        {
            foreach (var index in new[] { 0, count - 1 })
            {
                var name = Path.Combine(path, items[index].Handle.Key + ".blob");
                await File.WriteAllBytesAsync(name + ".replacement", new byte[expected[index].Length]);
                File.Move(name + ".replacement", name, overwrite: true);
                await using var next = new QueryResponseSpool();
                await Assert.ThrowsAsync<StorageCorruptionException>(() =>
                    next.StageAsync(store, [items[index]], int.MaxValue, default).AsTask());
            }
        }
        var response = new FsshttpbResponse { DataElementPackage = new() };
        response.DataElementPackage.DataElements.AddRange(items.Select(x => x.Element));
        var part = Assert.IsType<MtomResponseMessage.Part>(spool.PrepareAttachment(response, default));
        using var capture = new MemoryStream();
        await part.WriteToAsync(capture, default);
        using var http = new MemoryStream();
        var writer = PipeWriter.Create(http, new StreamPipeWriterOptions(leaveOpen: true));
        using var output = new MtomPipeStream(writer);
        await part.WriteToAsync(output, default);
        await output.FlushAsync();
        await writer.CompleteAsync();
        Assert.Equal(part.Length, capture.Length);
        Assert.True(capture.ToArray().AsSpan().SequenceEqual(http.ToArray()));
        for (int i = 0; i < items.Count; i++)
        {
            Assert.Equal(expected[i], spool.Materialize(items[i].Element).Data);
            items[i].Element.Data = expected[i];
        }
        Assert.True(response.ToByteArray(FsshttpbSerializationProfile.SharePoint13_11).AsSpan().SequenceEqual(http.ToArray()));
    }

    private static DataElement Element(uint id) =>
        new(DataElementType.ObjectDataBLOBDataElementData, new(id, Guid.NewGuid()), new(Guid.NewGuid(), 1));
}
