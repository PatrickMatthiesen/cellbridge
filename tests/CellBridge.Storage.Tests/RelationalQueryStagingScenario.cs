using System.IO.Pipelines;
using System.Security.Cryptography;
using CellBridge.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Tests;

internal static class RelationalQueryStagingScenario
{
    internal static async Task VerifyAsync(IContentStore writer, Dictionary<string, byte[]> expected,
        IReadOnlyList<ContentHandle> handles, params (IContentStore Store, List<string> Commands, int ExpectedCommands)[] readers)
    {
        // Mix empty, short and multi-chunk objects with two that would each
        // need a separate stream from a provider without ordered chunk reads.
        var all = handles.ToList();
        foreach (var size in new[] { QueryResponseSpool.BatchBytes + 1, QueryResponseSpool.BatchBytes + 17 })
        {
            byte[] payload = RandomNumberGenerator.GetBytes(size);
            var handle = await writer.WriteAsync(new MemoryStream(payload));
            expected.Add(handle.Key, payload);
            all.Add(handle);
        }
        foreach (var reader in readers)
        {
            await VerifyResponseAsync(reader.Store, expected, all, reader.Commands, reader.ExpectedCommands, writable: true);
            await VerifyResponseAsync(reader.Store, expected, all, reader.Commands, reader.ExpectedCommands, writable: false);
        }
    }

    private static async Task VerifyResponseAsync(IContentStore store, Dictionary<string, byte[]> expected,
        List<ContentHandle> all, List<string> commands, int expectedCommands, bool writable)
    {
        commands.Clear();
        var selected = all.OrderByDescending(handle => handle.Key, StringComparer.Ordinal).Append(all[^1])
            .Select((handle, i) => (Element: Element((uint)i), Handle: handle)).ToList();
        var response = new FsshttpbResponse { DataElementPackage = new() };
        response.DataElementPackage.DataElements.AddRange(selected.Select(entry => entry.Element));
        await using var spool = new QueryResponseSpool(openFile: writable ? null : () => throw new UnauthorizedAccessException());
        await spool.StageAsync(store, selected, int.MaxValue, default);
        await spool.FlushAsync(default);
        Assert.Equal(writable, spool.IsOnDisk);
        Assert.Equal(expectedCommands, commands.Count);
        Assert.All(commands, sql => Assert.StartsWith("SELECT", sql));
        Assert.All(selected, entry => Assert.Null(entry.Element.Data));
        var part = spool.PrepareAttachment(response, default);
        Assert.NotNull(part);
        using var wire = new MemoryStream();
        await part.WriteToAsync(wire, default);
        Assert.Equal(part.Length, wire.Length);
        using var http = new MemoryStream();
        var writer = PipeWriter.Create(http, new StreamPipeWriterOptions(leaveOpen: true));
        using var output = new MtomPipeStream(writer);
        await part.WriteToAsync(output, default);
        await output.FlushAsync();
        await writer.CompleteAsync();
        Assert.True(wire.GetBuffer().AsSpan(0, (int)wire.Length).SequenceEqual(http.ToArray()));
        foreach (var (element, handle) in selected) element.Data = expected[handle.Key];
        var reference = response.ToByteArray(FsshttpbSerializationProfile.SharePoint13_11);
        Assert.True(reference.AsSpan().SequenceEqual(wire.GetBuffer().AsSpan(0, (int)wire.Length)));
        Assert.Equal(expectedCommands, commands.Count);
        commands.Clear();
    }

    internal static async Task RejectCorruptionAsync(ContentHandle handle, params IContentStore[] stores)
    {
        foreach (var store in stores)
        {
            await using var spool = new QueryResponseSpool();
            var element = Element(1);
            await Assert.ThrowsAsync<StorageCorruptionException>(() =>
                spool.StageAsync(store, [(element, handle)], int.MaxValue, default).AsTask());
            Assert.Same(element, spool.Materialize(element));
        }
    }

    private static DataElement Element(uint id) =>
        new(DataElementType.ObjectDataBLOBDataElementData, new(id, Guid.NewGuid()), new(Guid.NewGuid(), 1));
}
