using static System.Buffers.Binary.BinaryPrimitives;

namespace CellBridge.TestFixtures;

public static class OneNoteFixture
{
    // Synthetic headers exercise file-kind and bounds validation. The body is opaque.
    public static byte[] Create(string extension, byte marker = 0)
    {
        var bytes = new byte[3072];
        bool section = extension == ".one";
        new Guid(section ? "7B5C52E4-D88C-4DA7-AEB1-5378D02996D3" : "43FF2FA1-EFD9-4C76-9EE2-10EA5722765F")
            .TryWriteBytes(bytes);
        new Guid("109ADD3F-911B-49F5-A5D0-1791EDC8AED8").TryWriteBytes(bytes.AsSpan(0x30));
        for (int field = 0x40; field <= 0x4c; field += 4)
            WriteUInt32LittleEndian(bytes.AsSpan(field), section ? 0x2aU : 0x1bU);
        WriteUInt32LittleEndian(bytes.AsSpan(0x58), uint.MaxValue);
        WriteUInt32LittleEndian(bytes.AsSpan(0x60), 1);
        WriteUInt32LittleEndian(bytes.AsSpan(0x70), uint.MaxValue);
        WriteUInt64LittleEndian(bytes.AsSpan(0xa0), 1024);
        WriteUInt32LittleEndian(bytes.AsSpan(0xa8), 1024);
        WriteUInt64LittleEndian(bytes.AsSpan(0xac), 2048);
        WriteUInt32LittleEndian(bytes.AsSpan(0xb4), 1024);
        WriteUInt64LittleEndian(bytes.AsSpan(0xc4), (ulong)bytes.Length);
        bytes[^1] = marker;
        return bytes;
    }
}
