using System.Buffers.Binary;
using System.Security.Cryptography;

namespace CellBridge.FssHttpB;

/// <summary>
/// Deterministic domain-separated Merkle digest over the ordered non-empty
/// FSSHTTPD leaf chunks (Length, DataSha256) of a file package.
/// </summary>
public static class ChunkTreeDigest
{
    private static ReadOnlySpan<byte> EmptyDomain => "CellBridge.ChunkTree.v1:empty"u8;
    private static ReadOnlySpan<byte> LeafDomain => "CellBridge.ChunkTree.v1:leaf\0"u8;
    private static ReadOnlySpan<byte> NodeDomain => "CellBridge.ChunkTree.v1:node\0"u8;
    private static ReadOnlySpan<byte> RootDomain => "CellBridge.ChunkTree.v1:root\0"u8;

    public static string Compute(IEnumerable<(int Length, string DataSha256)> leaves)
    {
        ArgumentNullException.ThrowIfNull(leaves);
        // A set bit in the leaf count represents one complete subtree at that
        // height. Keep only its root. The total byte length bounds the count.
        const int size = SHA256.HashSizeInBytes;
        Span<byte> levels = stackalloc byte[63 * size];
        Span<byte> digest = stackalloc byte[size];
        Span<byte> leafInput = stackalloc byte[LeafDomain.Length + sizeof(long) + size];
        LeafDomain.CopyTo(leafInput);
        long totalLength = 0, count = 0;
        foreach (var (length, sha256) in leaves)
        {
            if (length < 0)
                throw new ArgumentOutOfRangeException(nameof(leaves), "Chunk length cannot be negative.");
            if (length == 0) continue;
            totalLength = checked(totalLength + length);
            BinaryPrimitives.WriteInt64LittleEndian(leafInput[LeafDomain.Length..], length);
            DecodeSha256(sha256, leafInput[^size..]);
            SHA256.HashData(leafInput, digest);

            int level = 0;
            for (long previous = count; (previous & 1) != 0; previous >>= 1, level++)
                Combine(levels.Slice(level * size, size), digest);
            digest.CopyTo(levels[(level * size)..]);
            count++;
        }

        if (count == 0) return Convert.ToHexStringLower(SHA256.HashData(EmptyDomain));

        // An odd last node is promoted unchanged. Fold the remaining complete
        // subtrees from right to left to preserve that order for every width.
        int lowest = System.Numerics.BitOperations.TrailingZeroCount(count);
        levels.Slice(lowest * size, size).CopyTo(digest);
        for (int level = lowest + 1; (count >> level) != 0; level++)
            if (((count >> level) & 1) != 0)
                Combine(levels.Slice(level * size, size), digest);

        Span<byte> rootInput = stackalloc byte[RootDomain.Length + sizeof(long) * 2 + size];
        RootDomain.CopyTo(rootInput);
        BinaryPrimitives.WriteInt64LittleEndian(rootInput[RootDomain.Length..], totalLength);
        BinaryPrimitives.WriteInt64LittleEndian(rootInput[(RootDomain.Length + sizeof(long))..], count);
        digest.CopyTo(rootInput[^size..]);
        return Convert.ToHexStringLower(SHA256.HashData(rootInput));
    }

    private static void Combine(ReadOnlySpan<byte> left, Span<byte> right)
    {
        Span<byte> node = stackalloc byte[NodeDomain.Length + 2 * SHA256.HashSizeInBytes];
        NodeDomain.CopyTo(node);
        left.CopyTo(node[NodeDomain.Length..]);
        right.CopyTo(node[^SHA256.HashSizeInBytes..]);
        SHA256.HashData(node, right);
    }

    public static string ComputeSingleChunk(ReadOnlySpan<byte> bytes)
    {
        if (bytes.IsEmpty)
            return Convert.ToHexStringLower(SHA256.HashData(EmptyDomain));
        var sha = Convert.ToHexStringLower(SHA256.HashData(bytes));
        return Compute([(bytes.Length, sha)]);
    }

    private static void DecodeSha256(string hex, Span<byte> destination)
    {
        if (hex is null || hex.Length != 64 || Convert.FromHexString(hex, destination, out _, out int written) != System.Buffers.OperationStatus.Done || written != 32)
            throw new ArgumentException("Chunk SHA-256 must be a 64-character hex string.", nameof(hex));
    }
}
