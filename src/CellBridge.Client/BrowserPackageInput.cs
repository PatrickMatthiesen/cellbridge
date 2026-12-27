namespace CellBridge.Client;

internal static class BrowserPackageInput
{
    // The editor transfers its exact package array and must no longer write to it.
    internal static MemoryStream CreateOwnedStream(byte[] bytes) => RawOfficeZip.CreateEditorCandidate(bytes);

    // Only for the editor's private authoring stream. Transfer ownership of the
    // logical contents and close the writer before returning the read-only view.
    internal static MemoryStream TakeAuthoringStream(MemoryStream source)
    {
        using (source)
        {
            return source.TryGetBuffer(out var buffer) && buffer.Offset == 0
                ? RawOfficeZip.CreateEditorCandidate(buffer.Array!, buffer.Count)
                : CreateOwnedStream(source.ToArray());
        }
    }

    // Like MemoryStream.ToArray, this returns the entire logical stream regardless of position.
    internal static ReadOnlyMemory<byte> GetCommitBytes(MemoryStream package) =>
        RawOfficeZip.GetEditorCommitBytes(package) ?? package.ToArray();

    internal static (byte[] Bytes, int BufferCapacity) Read(Stream input, long maxBytes, string sizeError,
        CancellationToken cancellationToken = default) =>
        TryRead(input, maxBytes, cancellationToken) ?? throw new InvalidDataException(sizeError);

    // A null result means the package exceeded the size limit. Stream failures propagate.
    internal static (byte[] Bytes, int BufferCapacity)? TryRead(Stream input, long maxBytes,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        maxBytes = Math.Min(maxBytes, Array.MaxLength);
        if (!input.CanSeek)
            return ReadBounded(input, maxBytes, cancellationToken);

        var length = Math.Max(0, input.Length - input.Position);
        cancellationToken.ThrowIfCancellationRequested();
        if (length > maxBytes)
            return null;

        var bytes = new byte[(int)length];
        const string lengthError = "The package stream does not match its reported length.";
        var offset = 0;
        while (offset < bytes.Length)
        {
            // A custom Stream.Read(byte[], ...) can keep the array it is given.
            var read = input.Read(bytes.AsSpan(offset, Math.Min(65_536, bytes.Length - offset)));
            cancellationToken.ThrowIfCancellationRequested();
            if (read == 0)
                throw new InvalidDataException(lengthError);
            offset += read;
        }

        Span<byte> extra = stackalloc byte[1];
        var extraRead = input.Read(extra);
        cancellationToken.ThrowIfCancellationRequested();
        if (extraRead != 0)
        {
            if (length == maxBytes)
                return null;
            throw new InvalidDataException(lengthError);
        }

        return (bytes, 0);
    }

    private static (byte[] Bytes, int BufferCapacity)? ReadBounded(Stream input, long maxBytes,
        CancellationToken cancellationToken)
    {
        using var buffer = new MemoryStream();
        Span<byte> chunk = stackalloc byte[8192];
        while (true)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var read = input.Read(chunk);
            cancellationToken.ThrowIfCancellationRequested();
            if (read == 0)
                return (buffer.ToArray(), buffer.Capacity);
            if (buffer.Length + read > maxBytes)
                return null;
            buffer.Write(chunk[..read]);
        }
    }
}
