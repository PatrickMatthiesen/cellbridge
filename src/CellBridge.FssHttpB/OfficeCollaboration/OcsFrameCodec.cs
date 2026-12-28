using System.Buffers.Binary;
using System.Text;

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

/// <summary>A borrowed payload view from one decoded OCS message.</summary>
/// <remarks>
/// The payload references the input buffer passed to <see cref="OcsFrameCodec.Read"/>.
/// Keep that buffer alive and unchanged for as long as this frame is used.
/// </remarks>
internal readonly record struct OcsFrame(
    OcsFrameType Type,
    string Name,
    ReadOnlyMemory<byte> Payload);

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

/// <summary>Reads and writes the observed 16-byte OCS frame envelope.</summary>
/// <remarks>
/// JSON and blob payloads remain opaque. This codec does not implement WPM
/// revisions, OCS merging, or publication to a document host.
/// </remarks>
internal static class OcsFrameCodec
{
    private const int HeaderLength = OcsFrameHeader.Length;

    // Type-2 metadata wraps a padded standard Base64 blob ID.
    private const string BlobNamePrefix = "{\"BlobId\":\"";
    private const string BlobNameSuffix = "\"}";
    private const int BlobIdByteLength = 16;
    private const int BlobIdBase64Length = 24;

    private static readonly UTF8Encoding StrictUtf8 = new(encoderShouldEmitUTF8Identifier: false,
        throwOnInvalidBytes: true);

    public static IReadOnlyList<OcsFrame> Read(
        ReadOnlyMemory<byte> message,
        OcsFrameLimits? limits = null)
    {
        limits ??= OcsFrameLimits.Default;
        if (message.Length > limits.MaxMessageBytes)
        {
            throw new InvalidDataException("OCS message exceeds the configured byte limit.");
        }

        var frames = new List<OcsFrame>();
        ReadOnlySpan<byte> bytes = message.Span;
        int offset = 0;
        int wireFrameCount = 0;
        long totalBytes = 0;
        bool terminated = false;

        while (offset < bytes.Length)
        {
            if (++wireFrameCount > limits.MaxFrameCount)
            {
                throw new InvalidDataException("OCS message exceeds the configured frame limit.");
            }

            if (bytes.Length - offset < HeaderLength)
            {
                throw new InvalidDataException("OCS message contains a truncated frame header.");
            }

            var (type, nameLength, payloadLength) = OcsFrameHeader.Read(bytes[offset..]);
            offset += HeaderLength;

            if (type == OcsFrameType.Terminator)
            {
                if (nameLength != 0 || payloadLength != 0)
                {
                    throw new InvalidDataException("OCS terminator must not contain a name or payload.");
                }

                if (offset != bytes.Length)
                {
                    throw new InvalidDataException("OCS message contains bytes after its terminator.");
                }

                terminated = true;
                break;
            }

            if (type is not (OcsFrameType.Blob or OcsFrameType.Json))
            {
                throw new InvalidDataException($"OCS frame has unsupported type {(uint)type}.");
            }

            if (nameLength > limits.MaxNameBytes)
            {
                throw new InvalidDataException("OCS frame name exceeds the configured byte limit.");
            }

            if (payloadLength > (ulong)limits.MaxPayloadBytes)
            {
                throw new InvalidDataException("OCS frame payload exceeds the configured byte limit.");
            }

            long frameEnd = (long)offset + nameLength + (long)payloadLength;
            if (frameEnd > bytes.Length)
            {
                throw new InvalidDataException("OCS message contains a truncated frame body.");
            }

            string name;
            try
            {
                name = StrictUtf8.GetString(bytes.Slice(offset, (int)nameLength));
            }
            catch (DecoderFallbackException error)
            {
                throw new InvalidDataException("OCS frame name is not valid UTF-8.", error);
            }

            offset += (int)nameLength;
            int payloadOffset = offset;
            offset += (int)payloadLength;
            totalBytes += HeaderLength + nameLength + (long)payloadLength;
            if (totalBytes > limits.MaxMessageBytes)
            {
                throw new InvalidDataException("OCS message exceeds the configured byte limit.");
            }

            frames.Add(new OcsFrame(type, name,
                message.Slice(payloadOffset, (int)payloadLength)));
        }

        if (!terminated)
        {
            throw new InvalidDataException("OCS message is missing its terminator.");
        }

        return frames;
    }

    /// <summary>Writes frames and appends the required type-1 terminator.</summary>
    /// <remarks>
    /// Frames are validated as they are written. A later invalid frame or stream
    /// failure can leave earlier frames in the destination.
    /// </remarks>
    public static void Write(
        Stream destination,
        IEnumerable<OcsFrame> frames,
        OcsFrameLimits? limits = null)
    {
        ArgumentNullException.ThrowIfNull(destination);
        ArgumentNullException.ThrowIfNull(frames);
        if (!destination.CanWrite)
        {
            throw new ArgumentException("Destination stream must be writable.", nameof(destination));
        }

        limits ??= OcsFrameLimits.Default;
        long totalBytes = 0;
        int wireFrameCount = 0;
        Span<byte> header = stackalloc byte[HeaderLength];

        foreach (OcsFrame frame in frames)
        {
            if (++wireFrameCount >= limits.MaxFrameCount)
            {
                throw new InvalidDataException("OCS message exceeds the configured frame limit.");
            }

            if (frame.Type is not (OcsFrameType.Blob or OcsFrameType.Json))
            {
                throw new InvalidDataException("Only blob and JSON frames can be written as message content.");
            }

            if (frame.Name is null)
            {
                throw new InvalidDataException("OCS frame name cannot be null.");
            }

            int nameByteCount;
            try
            {
                nameByteCount = StrictUtf8.GetByteCount(frame.Name);
            }
            catch (EncoderFallbackException error)
            {
                throw new InvalidDataException("OCS frame name is not valid UTF-8.", error);
            }

            if (nameByteCount > limits.MaxNameBytes)
            {
                throw new InvalidDataException("OCS frame name exceeds the configured byte limit.");
            }

            if (frame.Payload.Length > limits.MaxPayloadBytes)
            {
                throw new InvalidDataException("OCS frame payload exceeds the configured byte limit.");
            }

            long nextTotalBytes = totalBytes + HeaderLength + (long)nameByteCount + frame.Payload.Length;
            if (nextTotalBytes + HeaderLength > limits.MaxMessageBytes)
            {
                throw new InvalidDataException("OCS message exceeds the configured byte limit.");
            }

            byte[] nameBytes = StrictUtf8.GetBytes(frame.Name);
            totalBytes = nextTotalBytes;

            new OcsFrameHeader(frame.Type, (uint)nameBytes.Length, (ulong)frame.Payload.Length).Write(header);
            destination.Write(header);
            destination.Write(nameBytes);
            destination.Write(frame.Payload.Span);
        }

        if (++wireFrameCount > limits.MaxFrameCount)
        {
            throw new InvalidDataException("OCS message exceeds the configured frame limit.");
        }

        totalBytes += HeaderLength;
        if (totalBytes > limits.MaxMessageBytes)
        {
            throw new InvalidDataException("OCS message exceeds the configured byte limit.");
        }

        new OcsFrameHeader(OcsFrameType.Terminator, 0, 0).Write(header);
        destination.Write(header);
    }

    public static byte[] Write(IEnumerable<OcsFrame> frames, OcsFrameLimits? limits = null)
    {
        using var destination = new MemoryStream();
        Write(destination, frames, limits);
        return destination.ToArray();
    }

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
