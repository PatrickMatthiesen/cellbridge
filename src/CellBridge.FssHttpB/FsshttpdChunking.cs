using System.Security.Cryptography;

namespace CellBridge.FssHttpB;

/// <summary>A contiguous file chunk and its FSSHTTPD leaf identity.</summary>
public sealed record FsshttpdChunk(
    ulong Offset,
    byte[] Content,
    ExGuid ExtendedGuid,
    byte[] Signature)
{
    /// <summary>Number of file bytes represented by this chunk.</summary>
    public ulong Length => (ulong)Content.Length;
}

/// <summary>
/// The deterministic simple FSSHTTPD chunker.  The editors-table stream is
/// not a ZIP document, so the ZIP-aware chunker used for document content
/// cannot be used for it.  MS-FSSHTTPD permits chunks up to 1 MiB; using that
/// limit also matches the simple chunking behavior in the Microsoft test
/// suite and keeps node sizes bounded.
/// </summary>
public static class FsshttpdChunker
{
    public const int DefaultChunkSize = 1024 * 1024;

    /// <summary>Splits a file into contiguous, SHA-1 signed leaf chunks.</summary>
    public static IReadOnlyList<FsshttpdChunk> Chunk(
        ReadOnlySpan<byte> content,
        Func<int, ExGuid>? guidFactory = null,
        int maxChunkSize = DefaultChunkSize)
    {
        if (maxChunkSize <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(maxChunkSize));
        }

        var chunks = new List<FsshttpdChunk>();
        if (content.Length == 0)
        {
            chunks.Add(CreateChunk(0, ReadOnlySpan<byte>.Empty, guidFactory));
            return chunks;
        }

        for (int offset = 0; offset < content.Length; offset += maxChunkSize)
        {
            int length = Math.Min(maxChunkSize, content.Length - offset);
            chunks.Add(CreateChunk((ulong)offset, content.Slice(offset, length), guidFactory));
        }

        return chunks;
    }

    private static FsshttpdChunk CreateChunk(ulong offset, ReadOnlySpan<byte> content, Func<int, ExGuid>? guidFactory)
    {
        byte[] bytes = content.ToArray();
        byte[] signature = SHA1.HashData(bytes);
        ExGuid guid = guidFactory?.Invoke(checked((int)offset)) ?? new ExGuid(
            checked((uint)offset), Guid.NewGuid());
        return new FsshttpdChunk(offset, bytes, guid, signature);
    }
}

/// <summary>Serializes the MS-FSSHTTPD node stream carried by object data.</summary>
public static class FsshttpdNodeSerializer
{
    /// <summary>
    /// Serializes the compact node form emitted by SharePoint's 13/11
    /// implementation.  This form uses 16-bit child headers, a 12-byte
    /// signature BinaryItem, and an eight-byte represented-size value.
    /// </summary>
    public static byte[] SerializeLegacyLeaf(FsshttpdChunk chunk) =>
        SerializeLegacyNode(StreamObjectTypeHeaderStart.LeafNodeObject,
            StreamObjectTypeHeaderEnd.IntermediateNodeEnd,
            LegacySignature(chunk.Content), chunk.Length);

    /// <summary>Serializes a legacy root/intermediate node.</summary>
    public static byte[] SerializeLegacyIntermediate(
        ulong representedSize,
        ReadOnlySpan<byte> content) =>
        SerializeLegacyNode(StreamObjectTypeHeaderStart.IntermediateNodeObject,
            StreamObjectTypeHeaderEnd.RootNodeEnd,
            LegacySignature(content), representedSize);

    // Both nodes represent the complete file, so compute the content signature once.
    internal static (byte[] Root, byte[] Leaf) SerializeLegacyFile(ReadOnlySpan<byte> content)
    {
        var signature = LegacySignature(content);
        return (SerializeLegacyNode(StreamObjectTypeHeaderStart.IntermediateNodeObject,
                    StreamObjectTypeHeaderEnd.RootNodeEnd, signature, (ulong)content.Length),
                SerializeLegacyNode(StreamObjectTypeHeaderStart.LeafNodeObject,
                    StreamObjectTypeHeaderEnd.IntermediateNodeEnd, signature, (ulong)content.Length));
    }

    /// <summary>Serializes a root for the simple chunking profile.</summary>
    public static byte[] SerializeSimpleRoot(ulong representedSize) =>
        SerializeLegacyNode(StreamObjectTypeHeaderStart.IntermediateNodeObject,
            StreamObjectTypeHeaderEnd.RootNodeEnd,
            [], representedSize);

    /// <summary>Serializes a leaf with the full SHA-1 signature from simple chunking.</summary>
    public static byte[] SerializeSimpleLeaf(FsshttpdChunk chunk)
    {
        ArgumentNullException.ThrowIfNull(chunk);
        return SerializeSimpleLeaf(chunk.Length, chunk.Signature);
    }

    internal static byte[] SerializeSimpleLeaf(ulong length, byte[] signature) =>
        SerializeLegacyNode(StreamObjectTypeHeaderStart.LeafNodeObject,
            StreamObjectTypeHeaderEnd.IntermediateNodeEnd,
            signature, length);

    /// <summary>Creates a leaf node with SHA-1 signature and represented size.</summary>
    public static byte[] SerializeLeaf(FsshttpdChunk chunk) =>
        SerializeNode(StreamObjectTypeHeaderStart.LeafNodeObject,
            StreamObjectTypeHeaderEnd.IntermediateNodeEnd,
            chunk.Signature, chunk.Length);

    /// <summary>Creates a leaf node from explicit content and signature.</summary>
    public static byte[] SerializeLeaf(ReadOnlySpan<byte> content, ReadOnlySpan<byte> signature) =>
        SerializeNode(StreamObjectTypeHeaderStart.LeafNodeObject,
            StreamObjectTypeHeaderEnd.IntermediateNodeEnd,
            signature, (ulong)content.Length);

    /// <summary>Creates an intermediate/root node for the represented stream.</summary>
    public static byte[] SerializeIntermediate(ulong representedSize, ReadOnlySpan<byte> signature) =>
        SerializeNode(StreamObjectTypeHeaderStart.IntermediateNodeObject,
            StreamObjectTypeHeaderEnd.RootNodeEnd,
            signature, representedSize);

    private static byte[] SerializeNode(
        StreamObjectTypeHeaderStart startType,
        StreamObjectTypeHeaderEnd endType,
        ReadOnlySpan<byte> signature,
        ulong representedSize)
    {
        int signatureLength = checked(Compact64bitInt.GetSerializedLength((ulong)signature.Length) + signature.Length);
        int bodyLength = checked(StreamObjectHeaderStart.Get32BitHeaderSize(signatureLength) + signatureLength
            + StreamObjectHeaderStart.Get32BitHeaderSize(sizeof(ulong)) + sizeof(ulong));
        var output = new BinaryWriterEx(checked(StreamObjectHeaderStart.Get32BitHeaderSize(bodyLength)
            + bodyLength + sizeof(ushort)));

        StreamObjectHeaderStart.WriteStart32Bit(output, startType, bodyLength);
        StreamObjectHeaderStart.WriteStart32Bit(output, StreamObjectTypeHeaderStart.SignatureObject, signatureLength);
        Compact64bitInt.Write(output, (ulong)signature.Length);
        output.WriteBytes(signature);
        StreamObjectHeaderStart.WriteStart32Bit(output, StreamObjectTypeHeaderStart.DataSizeObject, sizeof(ulong));
        output.WriteUInt64(representedSize);
        StreamObjectHeaderEnd.WriteEnd16Bit(output, endType);
        return output.MoveToArray();
    }

    private static byte[] SerializeLegacyNode(
        StreamObjectTypeHeaderStart startType,
        StreamObjectTypeHeaderEnd endType,
        ReadOnlySpan<byte> signature,
        ulong representedSize)
    {
        int signatureLength = checked(Compact64bitInt.GetSerializedLength((ulong)signature.Length) + signature.Length);
        // Validate the short signature header before allocating the output.
        var signatureHeader = new StreamObjectHeaderStart16Bit(StreamObjectTypeHeaderStart.SignatureObject, signatureLength);
        var output = new BinaryWriterEx(3 * sizeof(ushort) + signatureLength + sizeof(ulong) + sizeof(byte));
        StreamObjectHeaderStart.WriteStart16Bit(output, startType, 0);

        signatureHeader.Serialize(output);
        Compact64bitInt.Write(output, (ulong)signature.Length);
        output.WriteBytes(signature);
        StreamObjectHeaderStart.WriteStart16Bit(output, StreamObjectTypeHeaderStart.DataSizeObject, sizeof(ulong));
        output.WriteUInt64(representedSize);
        StreamObjectHeaderEnd.WriteEnd8Bit(output, endType);
        return output.MoveToArray();
    }

    private static byte[] LegacySignature(ReadOnlySpan<byte> content)
    {
        // SharePoint's legacy node uses a 12-byte opaque signature.  SHA-1
        // truncated to the wire width provides deterministic identities for
        // generated content while preserving the exact node shape.
        return SHA1.HashData(content)[..12];
    }
}
