using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>One revision of an online notebook file. The storage envelope is private to
/// CellBridge. Never return it as a standalone OneNote file.</summary>
internal static class OneNoteOnlinePackage
{
    private static ReadOnlySpan<byte> Signature => "CellBridge\0ONESTORE\x01"u8;
    internal static bool Matches(ReadOnlySpan<byte> file) => file.StartsWith(Signature);

    internal static byte[] Encode(GenericPartitionGraphSnapshot graph)
    {
        var writer = new BinaryWriterEx();
        writer.WriteBytes(Signature);
        graph.StorageIndex.Serialize(writer);
        new DataElementPackage { DataElements = [.. graph.Elements] }.Serialize(writer);
        return writer.ToArray();
    }

    internal static async ValueTask<OneNoteOnlineStore> ReadAsync(Stream input, string extension, StorageLimits limits,
        CancellationToken ct)
    {
        StorageLimits.Check("online notebook bytes", input.Length, Math.Min(limits.MaxDocumentBytes, Array.MaxLength));
        if (input.Length <= Signature.Length || extension is not (".one" or ".onetoc2"))
            throw new InvalidDataException("Expected an online OneNote section or table of contents.");
        input.Position = 0;
        var bytes = GC.AllocateUninitializedArray<byte>((int)input.Length);
        await input.ReadExactlyAsync(bytes, ct);
        if (!Matches(bytes)) throw new InvalidDataException("Invalid OneNote online package.");
        try
        {
            var reader = new BinaryReaderEx(bytes.AsMemory(Signature.Length));
            var index = ExGuid.Deserialize(reader);
            var package = DataElementPackage.Deserialize(reader);
            if (reader.Remaining != 0) throw new InvalidDataException("Unexpected data following the OneNote package.");
            var graph = GenericPartitionGraphSnapshot.CreateOnline(package.DataElements, index, limits.GraphTraversalLimits());
            var result = OneNoteOnlineStore.Read(graph, OneNoteOnlineReadProfile.OneDrive);
            if ((extension == ".one") != (result.Kind == OneNoteOnlineKind.Section))
                throw new InvalidDataException("The graph schema does not match the OneNote file extension.");
            return result;
        }
        catch (EndOfStreamException e) { throw new InvalidDataException("Incomplete OneNote package.", e); }
    }
}
