using System.Buffers.Text;

namespace CellBridge.FssHttpB;

// Office protocol 14 extends QueryChanges with a collection of named content
// properties. A client moving back to the host asks about the same session twice.
internal static class OcsHostProperties
{
    private static readonly Guid PropertySet = new("51669e0e-e154-45e6-85c9-0432c2762295");
    private const byte NamedProperty = 0x10;
    private const int GuidTextSize = 36;
    private static ReadOnlySpan<byte> Waterline => "HostOcsWaterline_"u8;
    private static ReadOnlySpan<byte> Match => "OcsMatch_"u8;

    internal static Guid Read(ReadOnlyMemory<byte> extension)
    {
        var reader = new BinaryReaderEx(extension);
        // Native Word varies the byte before the property count.
        reader.Skip(1);
        if (Compact64bitInt.ReadValue(reader) != 2)
            throw new InvalidDataException("Invalid collaboration property count.");
        var first = ReadName(reader, Waterline);
        var second = ReadName(reader, Match);
        if (first != second || first == Guid.Empty || reader.Remaining != 0)
            throw new InvalidDataException("Invalid collaboration session properties.");
        return first;
    }

    private static Guid ReadName(BinaryReaderEx reader, ReadOnlySpan<byte> prefix)
    {
        if (reader.ReadByte() != NamedProperty ||
            Compact64bitInt.ReadValue(reader) != (ulong)(16 + prefix.Length + GuidTextSize) ||
            ExGuid.ReadGuid(reader) != PropertySet || !reader.ReadMemory(prefix.Length).Span.SequenceEqual(prefix) ||
            !Utf8Parser.TryParse(reader.ReadMemory(GuidTextSize).Span, out Guid id, out int used, 'D') ||
            used != GuidTextSize)
            throw new InvalidDataException("Invalid collaboration content property.");
        return id;
    }

    internal static void WriteQuery(BinaryWriterEx writer, byte flags, Guid id)
    {
        if (id == Guid.Empty) throw new InvalidDataException("Missing collaboration session ID.");
        var body = new BinaryWriterEx(160);
        body.WriteByte(flags);
        body.WriteByte(0);
        Compact64bitInt.Write(body, 2);
        WriteName(body, Waterline, id);
        WriteName(body, Match, id);
        StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.QueryChangesRequest, body.Length);
        writer.WriteBytes(body.WrittenSpan);
    }

    private static void WriteName(BinaryWriterEx writer, ReadOnlySpan<byte> prefix, Guid id)
    {
        writer.WriteByte(NamedProperty);
        Compact64bitInt.Write(writer, (ulong)(16 + prefix.Length + GuidTextSize));
        writer.WriteGuid(PropertySet);
        writer.WriteBytes(prefix);
        if (!Utf8Formatter.TryFormat(id, writer.GetSpan(GuidTextSize), out int written, 'D'))
            throw new InvalidDataException("Cannot serialize collaboration session ID.");
        writer.Advance(written);
    }
}

internal sealed class GetCollabVectorClockRequestData : ISubRequestData
{
    public void Serialize(BinaryWriterEx writer) =>
        StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.GetCollabVectorClockRequest, 0);

    internal static GetCollabVectorClockRequestData Deserialize(BinaryReaderEx reader)
    {
        var header = StreamObjectHeaderStart.Parse(reader);
        if (header.Type != StreamObjectTypeHeaderStart.GetCollabVectorClockRequest ||
            header.HeaderType != StreamObjectHeaderStart.HeaderType32Bit || header.Compound != 0 || header.Length != 0)
            throw new InvalidDataException("Invalid host vector clock request.");
        return new();
    }
}

// CellBridge stores no collaboration clock on the host. Office distinguishes
// a successful empty Binary Item from an absent or failed subresponse.
internal sealed class GetCollabVectorClockResponseData : ISubResponseData
{
    public void Serialize(BinaryWriterEx writer)
    {
        StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.GetCollabVectorClockResponse, 1);
        Compact64bitInt.Write(writer, 0);
    }

    internal static GetCollabVectorClockResponseData Deserialize(BinaryReaderEx reader)
    {
        var header = StreamObjectHeaderStart.Parse(reader);
        if (header.Type != StreamObjectTypeHeaderStart.GetCollabVectorClockResponse ||
            header.HeaderType != StreamObjectHeaderStart.HeaderType32Bit || header.Compound != 0 ||
            header.Length != 1 || reader.ReadByte() != 0)
            throw new InvalidDataException("Expected an empty host vector clock.");
        return new();
    }
}
