using System.IO.Compression;
using System.IO.Hashing;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

// Generated parts go directly into bounded pooled pages. The caller chooses
// between an uncompressed ZIP member and a raw collaboration stream.
internal sealed class OcsPartBuffer(OcsBlobBudget budget) : Stream
{
    internal const int Limit = 1024 * 1024;
    private readonly OcsBlob output = new("", Limit, budget, pageBytes: 1024);
    private bool transferred;

    internal static async ValueTask<OcsBlob> ReadAsync(ChunkMapStream package, ValidatedZipEntry entry,
        OcsBlobBudget budget, CancellationToken ct)
    {
        if (entry.CompressedSize > OcsBlobBudget.MaxRoomBytes) throw new OcsCapacityException();
        var result = new OcsBlob("", (int)entry.CompressedSize, budget);
        try
        {
            using var source = OcsPackage.OpenPart(package, entry);
            await result.ReadFromAsync(source, ct);
            return result;
        }
        catch
        {
            result.Dispose();
            throw;
        }
    }

    internal static Stream Open(OcsBlob blob, ValidatedZipEntry entry) =>
        Expand(blob.OpenRead(), entry.CompressionMethod);

    internal static Stream Open(OcsStoredPart part, CancellationToken ct)
    {
        if (part.ExpandedBytes > Limit) throw new OcsCapacityException();
        var attributes = OcsZipAttributes.Decode(part.Value.Attributes, allowMergeHash: true);
        // A rewritten member no longer has the original CRC at publication time.
        OcsRevisionMetadata.ValidateMember(attributes, part.Blob, ct);
        return Expand(part.Blob.OpenRead(), attributes.Method);
    }

    private static Stream Expand(Stream source, ushort method) =>
        method == 0 ? source : new DeflateStream(source, CompressionMode.Decompress);

    internal OcsStoredPart Finish(bool raw = false)
    {
        var hash = new OcsBlobHash();
        var crc = new Crc32();
        int remaining = checked((int)Position);
        foreach (var block in output.Blocks)
        {
            var bytes = block.Span[..Math.Min(block.Length, remaining)];
            hash.Append(bytes);
            if (!raw) crc.Append(bytes);
            remaining -= bytes.Length;
        }
        output.CompleteGenerated(hash.Finish());
        uint length = (uint)output.Length;
        var attributes = new OcsZipAttributes(0, crc.GetCurrentHashAsUInt32(), length, length);
        transferred = true;
        return new(new(output.Id, length, raw ? null : attributes.Encode()), output, length);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing && !transferred) output.Dispose();
        transferred = true;
        base.Dispose(disposing);
    }

    public override void Write(ReadOnlySpan<byte> buffer)
    {
        if (buffer.Length > Limit - Position) throw new OcsCapacityException();
        output.Append(buffer);
        Position += buffer.Length;
    }

    public override void Write(byte[] buffer, int offset, int count) => Write(buffer.AsSpan(offset, count));
    public override bool CanRead => false;
    public override bool CanSeek => false;
    public override bool CanWrite => true;
    public override long Length => Position;
    public override long Position { get; set; }
    public override void Flush() { }
    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
}
