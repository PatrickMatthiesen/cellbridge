using System.Buffers;
using System.Text;
using CellBridge.Storage.Abstractions;
using static System.Buffers.Binary.BinaryPrimitives;

namespace CellBridge.AspNetCore;

internal static class HostFileValidation
{
    private const int OneNoteHeaderSize = 1024;
    private static readonly Guid OneNoteSection = new("7B5C52E4-D88C-4DA7-AEB1-5378D02996D3");
    private static readonly Guid OneNoteToc = new("43FF2FA1-EFD9-4C76-9EE2-10EA5722765F");
    private static readonly Guid OneNoteRevisionStore = new("109ADD3F-911B-49F5-A5D0-1791EDC8AED8");
    private static readonly UTF8Encoding StrictUtf8 = new(false, true);

    internal static string? ExtensionForPath(string path)
    {
        var extension = Path.GetExtension(path).ToLowerInvariant();
        return IsSupported(extension) ? extension : null;
    }

    internal static bool IsSupported(string? extension) => extension is ".md" or ".txt" or ".one" or ".onetoc2";

    internal static bool HasOneNoteSignature(ReadOnlySpan<byte> bytes)
    {
        if (bytes.Length < 16) return false;
        var kind = new Guid(bytes[..16]);
        return kind == OneNoteSection || kind == OneNoteToc ||
            bytes.Length >= 64 && new Guid(bytes.Slice(48, 16)) == OneNoteRevisionStore;
    }

    internal static async ValueTask ValidateAsync(Stream content, string extension, long maxBytes, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        StorageLimits.Check("document bytes", content.Length, maxBytes);
        content.Position = 0;
        if (extension is ".md" or ".txt")
        {
            await ValidateTextAsync(content, ct);
            return;
        }

        if (extension is not (".one" or ".onetoc2") || content.Length < OneNoteHeaderSize)
            throw new InvalidDataException("A standalone OneNote revision store requires a complete header.");
        var header = new byte[OneNoteHeaderSize];
        await content.ReadExactlyAsync(header, ct);
        ValidateOneNoteHeader(header, (ulong)content.Length, extension == ".one");

        // A ZIP can use an arbitrary prefix. Keep a ZIP with a OneNote prefix
        // from being admitted through the non-Office validation path.
        var tail = new byte[(int)Math.Min(content.Length, 22 + ushort.MaxValue)];
        content.Position = content.Length - tail.Length;
        await content.ReadExactlyAsync(tail, ct);
        if (OfficePackageValidation.FindEnd(tail) >= 0)
            throw new InvalidDataException("A standalone OneNote revision store cannot also be a ZIP package.");
    }

    private static async ValueTask ValidateTextAsync(Stream content, CancellationToken ct)
    {
        var decoder = StrictUtf8.GetDecoder();
        var bytes = ArrayPool<byte>.Shared.Rent(16 * 1024);
        var chars = ArrayPool<char>.Shared.Rent(StrictUtf8.GetMaxCharCount(bytes.Length));
        try
        {
            int count;
            while ((count = await content.ReadAsync(bytes.AsMemory(), ct)) != 0)
            {
                if (bytes.AsSpan(0, count).Contains((byte)0))
                    throw new InvalidDataException("A text note cannot contain NUL bytes.");
                _ = decoder.GetChars(bytes.AsSpan(0, count), chars, flush: false);
            }
            _ = decoder.GetChars([], chars, flush: true);
        }
        catch (DecoderFallbackException error)
        {
            throw new InvalidDataException("A text note must contain valid UTF-8.", error);
        }
        finally
        {
            ArrayPool<char>.Shared.Return(chars, clearArray: true);
            ArrayPool<byte>.Shared.Return(bytes, clearArray: true);
        }
    }

    // MS-ONESTORE 2.3.1. Check the header and its direct references only.
    private static void ValidateOneNoteHeader(ReadOnlySpan<byte> header, ulong length, bool section)
    {
        var kind = section ? OneNoteSection : OneNoteToc;
        uint version = section ? 0x2aU : 0x1bU;
        if (new Guid(header[..16]) != kind || new Guid(header.Slice(48, 16)) != OneNoteRevisionStore ||
            ReadUInt32LittleEndian(header[0x40..]) != version || ReadUInt32LittleEndian(header[0x44..]) != version ||
            ReadUInt32LittleEndian(header[0x48..]) != version || ReadUInt32LittleEndian(header[0x4c..]) != version ||
            ReadUInt64LittleEndian(header[0x50..]) != 0 || ReadUInt64LittleEndian(header[0x58..]) != uint.MaxValue ||
            ReadUInt32LittleEndian(header[0x60..]) == 0 || ReadUInt64LittleEndian(header[0x70..]) != uint.MaxValue)
            throw new InvalidDataException("The standalone OneNote header does not match the specified file type.");
        if (ReadUInt64LittleEndian(header[0xc4..]) != length ||
            !ValidChunk(header[0x94..], length, required: false) ||
            !ValidChunk(header[0xa0..], length, required: true) ||
            !ValidChunk(header[0xac..], length, required: true) ||
            !ValidChunk(header[0xb8..], length, required: false))
            throw new InvalidDataException("The standalone OneNote header contains an invalid file length or chunk reference.");
    }

    private static bool ValidChunk(ReadOnlySpan<byte> reference, ulong length, bool required)
    {
        ulong offset = ReadUInt64LittleEndian(reference);
        uint size = ReadUInt32LittleEndian(reference[8..]);
        if (offset is 0 or ulong.MaxValue && size == 0) return !required;
        return offset >= OneNoteHeaderSize && offset < length && size > 0 && size <= length - offset;
    }
}
