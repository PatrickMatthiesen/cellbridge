using System.Buffers.Binary;

namespace CellBridge.FssHttpB.OfficeCollaboration;

internal enum OcsFrameType : uint
{
    Terminator = 1,
    Blob = 2,
    Json = 3,
}

internal readonly record struct OcsFrameHeader(OcsFrameType Type, uint NameLength, ulong PayloadLength)
{
    public const int Length = 16;

    public static OcsFrameHeader Read(ReadOnlySpan<byte> bytes) => new(
        (OcsFrameType)BinaryPrimitives.ReadUInt32BigEndian(bytes),
        BinaryPrimitives.ReadUInt32BigEndian(bytes[4..]),
        BinaryPrimitives.ReadUInt64BigEndian(bytes[8..]));

    public void Write(Span<byte> bytes)
    {
        BinaryPrimitives.WriteUInt32BigEndian(bytes, (uint)Type);
        BinaryPrimitives.WriteUInt32BigEndian(bytes[4..], NameLength);
        BinaryPrimitives.WriteUInt64BigEndian(bytes[8..], PayloadLength);
    }
}

internal sealed record OcsFrameLimits
{
    public static OcsFrameLimits Default { get; } = new(
        maxMessageBytes: 128 * 1024 * 1024,
        maxFrameCount: 4096,
        maxNameBytes: 256,
        maxPayloadBytes: 128 * 1024 * 1024);

    public OcsFrameLimits(
        int maxMessageBytes,
        int maxFrameCount,
        int maxNameBytes,
        int maxPayloadBytes)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxMessageBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxFrameCount);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxNameBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxPayloadBytes);

        MaxMessageBytes = maxMessageBytes;
        MaxFrameCount = maxFrameCount;
        MaxNameBytes = maxNameBytes;
        MaxPayloadBytes = maxPayloadBytes;
    }

    public int MaxMessageBytes { get; }
    public int MaxFrameCount { get; }
    public int MaxNameBytes { get; }
    public int MaxPayloadBytes { get; }
}

/// <summary>Converts between OCS blob references and their frame names.</summary>
internal static class OcsFrameCodec
{
    // Type-2 metadata wraps a padded standard Base64 blob ID.
    private const string BlobNamePrefix = "{\"BlobId\":\"";
    private const string BlobNameSuffix = "\"}";
    private const int BlobIdByteLength = 16;
    private const int BlobIdBase64Length = 24;

    /// <summary>Builds the observed type-2 name for one 16-byte blob ID.</summary>
    public static string BlobReferenceToFrameName(string blobReference)
    {
        ArgumentNullException.ThrowIfNull(blobReference);
        ValidateBlobReference(blobReference);
        return string.Concat(BlobNamePrefix, blobReference, BlobNameSuffix);
    }

    /// <summary>Returns the standard Base64 blob reference from an observed type-2 name.</summary>
    public static string FrameNameToBlobReference(string frameName)
    {
        ArgumentNullException.ThrowIfNull(frameName);
        if (frameName.Length != BlobNamePrefix.Length + BlobIdBase64Length + BlobNameSuffix.Length ||
            !frameName.StartsWith(BlobNamePrefix, StringComparison.Ordinal) ||
            !frameName.EndsWith(BlobNameSuffix, StringComparison.Ordinal))
            throw new FormatException("Blob frame name does not match the observed BlobId wrapper.");

        var id = frameName.AsSpan(BlobNamePrefix.Length, BlobIdBase64Length);
        ValidateBlobReference(id);
        return id.ToString();
    }

    internal static void ValidateBlobReference(ReadOnlySpan<char> reference)
    {
        // Check padding bits as well as length and alphabet. Validation of the
        // known-blob list should not allocate another string per entry.
        Span<byte> id = stackalloc byte[BlobIdByteLength];
        Span<char> canonical = stackalloc char[BlobIdBase64Length];
        if (reference.Length != canonical.Length ||
            !Convert.TryFromBase64Chars(reference, id, out var length) || length != id.Length ||
            !Convert.TryToBase64Chars(id, canonical, out _) || !reference.SequenceEqual(canonical))
            throw new FormatException("Blob reference must be canonical Base64 for a 16-byte ID.");
    }
}
