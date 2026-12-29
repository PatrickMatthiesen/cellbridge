namespace CellBridge.FssHttpB.OfficeCollaboration;

internal static partial class OcsWordBinaryReader
{
    // When WPM cannot represent a feature such as page orientation, Word sends
    // reason strings alongside the OCSB2 content. Only accept length-delimited
    // field 1. The actual feature must still pass the binary document parser.
    internal static void ValidateFallout(Stream input)
    {
        if (input.Length is < 3 or > 4096) throw Invalid("invalid WPM metadata length");
        Span<byte> bytes = stackalloc byte[(int)input.Length];
        input.ReadExactly(bytes);
        while (!bytes.IsEmpty)
        {
            if (bytes.Length < 3 || bytes[0] != 0x0A) throw Invalid("unexpected WPM metadata field");
            int length = bytes[1];
            bytes = bytes[2..];
            if (length >= 128)
            {
                if (bytes[0] is 0 or >= 128) throw Invalid("invalid WPM metadata length");
                length = (length & 127) | bytes[0] << 7;
                bytes = bytes[1..];
            }
            if (length < 1 || length > bytes.Length || bytes[..length].ContainsAnyExceptInRange((byte)32, (byte)126))
                throw Invalid("invalid WPM metadata reason");
            bytes = bytes[length..];
        }
    }
}
