namespace CellBridge.FssHttpB.OfficeCollaboration;

/// <summary>Encodes the file partition's advertised knowledge waterline as a Cobalt host version.</summary>
internal static class OcsHostVersion
{
    private static readonly Guid KnowledgeId = new("66e1092a-017b-4c37-bcaa-1df9e106e67a");

    internal static string Encode(ulong serial)
    {
        var writer = new BinaryWriterEx(34);
        writer.WriteGuid(KnowledgeId);
        writer.WriteUInt32(0x03002405);
        writer.WriteByte(0x05);
        writer.WriteUInt16((ushort)((Compact64bitInt.GetSerializedLength(serial) << 5) | 4));
        Compact64bitInt.Write(writer, serial);
        writer.WriteUInt16(0);
        return Convert.ToBase64String(writer.WrittenSpan);
    }
}
