using System.Buffers;
using System.IO.Pipelines;
using System.Text;
using System.Text.Json;
using System.Text.Unicode;

namespace CellBridge.FssHttpB.OfficeCollaboration;

internal sealed record OcsBlobSource(
    string Name,
    long Length,
    Func<CancellationToken, ValueTask<Stream>> OpenReadAsync);

internal static class OcsPipeCodec
{
    private const int ChunkBytes = 16 * 1024;
    private static readonly UTF8Encoding StrictUtf8 = new(false, true);

    /// <summary>Reads one complete message. The caller owns the pipe and must dispose the returned control.</summary>
    /// <remarks>Each blob chunk is borrowed until its callback completes. A later error can invalidate the message.</remarks>
    public static async ValueTask<ControlDocument> ReadAsync(
        PipeReader reader,
        Func<string, int, ReadOnlyMemory<byte>, CancellationToken, ValueTask> onBlobChunk,
        OcsFrameLimits limits,
        int maxJsonBytes,
        CancellationToken cancellationToken)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(maxJsonBytes);
        byte[] header = ArrayPool<byte>.Shared.Rent(OcsFrameHeader.Length);
        long totalBytes = 0;
        int frameCount = 0;
        ControlDocument? json = null;

        try
        {
            while (true)
            {
                await ReadExactlyAsync(reader, header.AsMemory(0, OcsFrameHeader.Length), cancellationToken);
                OcsFrameHeader frame = OcsFrameHeader.Read(header);
                int remainingFrames = frame.Type == OcsFrameType.Terminator ? 0 : 1;
                if (++frameCount + remainingFrames > limits.MaxFrameCount)
                    throw new InvalidDataException("OCS message exceeds the configured frame limit.");

                totalBytes = AccountFrame(totalBytes, frame, limits);
                if (json is null)
                {
                    if (frame.Type != OcsFrameType.Json || frame.NameLength != 0)
                        throw new InvalidDataException("OCS message must begin with a JSON frame without a name.");
                    if (frame.PayloadLength > (ulong)maxJsonBytes)
                        throw new InvalidDataException("OCS control JSON exceeds the configured byte limit.");

                    json = await ReadControlAsync(reader, (int)frame.PayloadLength, cancellationToken);
                    continue;
                }

                if (frame.Type == OcsFrameType.Terminator)
                {
                    if (frame.NameLength != 0 || frame.PayloadLength != 0)
                        throw new InvalidDataException("OCS terminator must not contain a name or payload.");
                    await RequireEndAsync(reader, cancellationToken);
                    return json;
                }

                if (frame.Type != OcsFrameType.Blob || frame.NameLength == 0)
                    throw new InvalidDataException("OCS message must contain only named blobs after its JSON frame.");

                string name = await ReadNameAsync(reader, (int)frame.NameLength, cancellationToken);
                await ReadBlobAsync(reader, name, (int)frame.PayloadLength, onBlobChunk, cancellationToken);
            }
        }
        catch
        {
            json?.Dispose();
            throw;
        }
        finally
        {
            ClearAndReturn(header);
        }
    }

    /// <summary>Writes one message and disposes each opened blob stream. The caller owns the pipe.</summary>
    public static ValueTask WriteAsync(
        PipeWriter writer,
        ReadOnlyMemory<byte> json,
        IReadOnlyList<OcsBlobSource> blobs,
        OcsFrameLimits limits,
        CancellationToken cancellationToken) =>
        WriteAsync(writer, new ReadOnlySequence<byte>(json), validateControl: true, blobs, limits, cancellationToken);

    /// <summary>Writes one message. The caller owns the pipe and the serialized control.</summary>
    public static ValueTask WriteAsync(
        PipeWriter writer,
        OcsResponseControl json,
        IReadOnlyList<OcsBlobSource> blobs,
        OcsFrameLimits limits,
        CancellationToken cancellationToken) =>
        WriteAsync(writer, json.Bytes, validateControl: false, blobs, limits, cancellationToken);

    /// <summary>Validates response framing and returns its wire size without opening blob streams.</summary>
    internal static long MeasureResponse(
        long controlLength,
        IReadOnlyList<OcsBlobSource> blobs,
        OcsFrameLimits limits)
    {
        if ((long)blobs.Count + 2 > limits.MaxFrameCount)
            throw new InvalidDataException("OCS message exceeds the configured frame limit.");
        if (controlLength < 0)
            throw new InvalidDataException("OCS control length cannot be negative.");

        long totalBytes = AccountFrame(0, new OcsFrameHeader(OcsFrameType.Json, 0, (ulong)controlLength), limits);
        for (int i = 0; i < blobs.Count; i++)
        {
            OcsBlobSource blob = blobs[i];
            if (string.IsNullOrEmpty(blob.Name))
                throw new InvalidDataException("OCS blob frame must have a name.");
            // Valid UTF-8 needs at least one byte per UTF-16 code unit.
            if (blob.Name.Length > limits.MaxNameBytes)
                throw new InvalidDataException("OCS frame name exceeds the configured byte limit.");
            if (blob.Length < 0)
                throw new InvalidDataException("OCS blob length cannot be negative.");

            int nameLength;
            try
            {
                nameLength = StrictUtf8.GetByteCount(blob.Name);
            }
            catch (EncoderFallbackException error)
            {
                throw new InvalidDataException("OCS frame name is not valid UTF-8.", error);
            }

            totalBytes = AccountFrame(totalBytes,
                new OcsFrameHeader(OcsFrameType.Blob, (uint)nameLength, (ulong)blob.Length), limits);
        }

        // AccountFrame reserves space for the terminator after every non-terminator frame.
        return totalBytes + OcsFrameHeader.Length;
    }

    private static async ValueTask WriteAsync(
        PipeWriter writer,
        ReadOnlySequence<byte> json,
        bool validateControl,
        IReadOnlyList<OcsBlobSource> blobs,
        OcsFrameLimits limits,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        _ = MeasureResponse(json.Length, blobs, limits);
        if (validateControl)
            ParseControl(json.First).Dispose();
        cancellationToken.ThrowIfCancellationRequested();
        WriteHeader(writer, new OcsFrameHeader(OcsFrameType.Json, 0, (ulong)json.Length));
        if (blobs.Count == 0 && json.Length <= ChunkBytes)
        {
            // Idle polls and acknowledgements fit in one flush with the terminator.
            foreach (var segment in json) writer.Write(segment.Span);
        }
        else
        {
            foreach (var segment in json)
                await WriteControlAsync(writer, segment, cancellationToken);
        }

        for (int i = 0; i < blobs.Count; i++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            OcsBlobSource blob = blobs[i];
            await using Stream source = await blob.OpenReadAsync(cancellationToken);
            int nameLength = StrictUtf8.GetByteCount(blob.Name);
            WriteHeader(writer, new OcsFrameHeader(OcsFrameType.Blob, (uint)nameLength, (ulong)blob.Length));
            writer.Advance(StrictUtf8.GetBytes(blob.Name, writer.GetSpan(nameLength)));
            await WriteBlobAsync(writer, source, (int)blob.Length, cancellationToken);
        }

        WriteHeader(writer, new OcsFrameHeader(OcsFrameType.Terminator, 0, 0));
        await FlushAsync(writer, cancellationToken);
    }

    private static long AccountFrame(long totalBytes, OcsFrameHeader frame, OcsFrameLimits limits)
    {
        if (frame.NameLength > limits.MaxNameBytes)
            throw new InvalidDataException("OCS frame name exceeds the configured byte limit.");
        if (frame.PayloadLength > (ulong)limits.MaxPayloadBytes)
            throw new InvalidDataException("OCS frame payload exceeds the configured byte limit.");

        totalBytes += OcsFrameHeader.Length + (long)frame.NameLength + (long)frame.PayloadLength;
        int remainingBytes = frame.Type == OcsFrameType.Terminator ? 0 : OcsFrameHeader.Length;
        if (totalBytes + remainingBytes > limits.MaxMessageBytes)
            throw new InvalidDataException("OCS message exceeds the configured byte limit.");
        return totalBytes;
    }

    private static async ValueTask<ControlDocument> ReadControlAsync(
        PipeReader reader, int length, CancellationToken cancellationToken)
    {
        byte[] rented = ArrayPool<byte>.Shared.Rent(length);
        JsonDocument? document = null;
        try
        {
            Memory<byte> json = rented.AsMemory(0, length);
            await ReadExactlyAsync(reader, json, cancellationToken);
            document = ParseControl(json);
            return new ControlDocument(document, rented, length);
        }
        catch
        {
            document?.Dispose();
            ClearAndReturn(rented);
            throw;
        }
    }

    private static JsonDocument ParseControl(ReadOnlyMemory<byte> json)
    {
        if (!Utf8.IsValid(json.Span))
            throw new InvalidDataException("OCS control JSON is not valid UTF-8.");

        JsonDocument document;
        try
        {
            // JsonDocument defers decoding string values. Check Unicode escapes before returning it.
            if (json.Span.IndexOf("\\u"u8) >= 0)
            {
                var reader = new Utf8JsonReader(json.Span);
                while (reader.Read())
                {
                    if (reader.ValueIsEscaped && reader.TokenType is JsonTokenType.String or JsonTokenType.PropertyName)
                        _ = reader.GetString();
                }
            }
            document = JsonDocument.Parse(json, new JsonDocumentOptions { AllowDuplicateProperties = false });
        }
        catch (Exception error) when (error is JsonException or InvalidOperationException)
        {
            throw new InvalidDataException("OCS control contains invalid JSON.", error);
        }

        if (document.RootElement.ValueKind == JsonValueKind.Object)
            return document;

        document.Dispose();
        throw new InvalidDataException("OCS control JSON must be an object.");
    }

    private static async ValueTask ReadExactlyAsync(
        PipeReader reader, Memory<byte> destination, CancellationToken cancellationToken)
    {
        while (!destination.IsEmpty)
        {
            ReadResult result = await reader.ReadAsync(cancellationToken);
            ReadOnlySequence<byte> buffer = result.Buffer;
            SequencePosition consumed = buffer.Start;
            try
            {
                CheckReadCancellation(result, cancellationToken);
                int count = (int)Math.Min(buffer.Length, destination.Length);
                if (count < destination.Length && result.IsCompleted)
                    throw new InvalidDataException("OCS message ended before the current frame was complete.");

                var part = buffer.Slice(0, count);
                part.CopyTo(destination.Span);
                consumed = part.End;
                destination = destination[count..];
            }
            finally
            {
                reader.AdvanceTo(consumed);
            }
        }
    }

    private static async ValueTask<string> ReadNameAsync(
        PipeReader reader, int length, CancellationToken cancellationToken)
    {
        try
        {
            ReadResult result = await reader.ReadAsync(cancellationToken);
            var buffer = result.Buffer;
            SequencePosition consumed = buffer.Start;
            try
            {
                CheckReadCancellation(result, cancellationToken);
                if (buffer.First.Length >= length)
                {
                    consumed = buffer.GetPosition(length);
                    return StrictUtf8.GetString(buffer.FirstSpan[..length]);
                }
            }
            finally
            {
                reader.AdvanceTo(consumed);
            }

            byte[] rented = ArrayPool<byte>.Shared.Rent(length);
            try
            {
                Memory<byte> name = rented.AsMemory(0, length);
                await ReadExactlyAsync(reader, name, cancellationToken);
                return StrictUtf8.GetString(name.Span);
            }
            finally
            {
                ClearAndReturn(rented);
            }
        }
        catch (DecoderFallbackException error)
        {
            throw new InvalidDataException("OCS frame name is not valid UTF-8.", error);
        }
    }

    private static async ValueTask ReadBlobAsync(
        PipeReader reader,
        string name,
        int length,
        Func<string, int, ReadOnlyMemory<byte>, CancellationToken, ValueTask> onBlobChunk,
        CancellationToken cancellationToken)
    {
        if (length == 0)
        {
            cancellationToken.ThrowIfCancellationRequested();
            await onBlobChunk(name, length, ReadOnlyMemory<byte>.Empty, cancellationToken);
            return;
        }

        int remaining = length;
        while (remaining > 0)
        {
            ReadResult result = await reader.ReadAsync(cancellationToken);
            var buffer = result.Buffer;
            SequencePosition consumed = buffer.Start;
            try
            {
                CheckReadCancellation(result, cancellationToken);
                if (buffer.Length < remaining && result.IsCompleted)
                    throw new InvalidDataException("OCS message ended before the blob payload was complete.");

                var payload = buffer.Slice(0, Math.Min(buffer.Length, remaining));
                foreach (ReadOnlyMemory<byte> chunk in payload)
                {
                    if (chunk.IsEmpty)
                        continue;
                    cancellationToken.ThrowIfCancellationRequested();
                    await onBlobChunk(name, length, chunk, cancellationToken);
                }

                consumed = payload.End;
                remaining -= (int)payload.Length;
            }
            finally
            {
                reader.AdvanceTo(consumed);
            }
        }
    }

    private static async ValueTask RequireEndAsync(PipeReader reader, CancellationToken cancellationToken)
    {
        ReadResult result;
        do
        {
            result = await reader.ReadAsync(cancellationToken);
            try
            {
                CheckReadCancellation(result, cancellationToken);
                if (!result.Buffer.IsEmpty)
                    throw new InvalidDataException("OCS message contains bytes after its terminator.");
            }
            finally
            {
                reader.AdvanceTo(result.Buffer.Start);
            }
        }
        while (!result.IsCompleted);
    }

    private static void CheckReadCancellation(ReadResult result, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (result.IsCanceled)
            throw new OperationCanceledException(cancellationToken);
    }

    private static void WriteHeader(PipeWriter writer, OcsFrameHeader frame)
    {
        frame.Write(writer.GetSpan(OcsFrameHeader.Length));
        writer.Advance(OcsFrameHeader.Length);
    }

    private static async ValueTask WriteControlAsync(
        PipeWriter writer, ReadOnlyMemory<byte> json, CancellationToken cancellationToken)
    {
        while (!json.IsEmpty)
        {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(ChunkBytes, json.Length);
            json.Span[..count].CopyTo(writer.GetSpan(count));
            writer.Advance(count);
            await FlushAsync(writer, cancellationToken);
            json = json[count..];
        }
    }

    private static async ValueTask WriteBlobAsync(
        PipeWriter writer, Stream source, int length, CancellationToken cancellationToken)
    {
        int remaining = length;
        while (remaining > 0)
        {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(ChunkBytes, remaining);
            try
            {
                await source.ReadExactlyAsync(writer.GetMemory(count)[..count], cancellationToken);
            }
            catch (EndOfStreamException error)
            {
                throw new InvalidDataException("OCS blob stream ended before its declared length.", error);
            }

            writer.Advance(count);
            if (!writer.CanGetUnflushedBytes || writer.UnflushedBytes >= ChunkBytes)
                await FlushAsync(writer, cancellationToken);
            remaining -= count;
        }

        cancellationToken.ThrowIfCancellationRequested();
        if (await source.ReadAsync(writer.GetMemory(1)[..1], cancellationToken) != 0)
            throw new InvalidDataException("OCS blob stream exceeds its declared length.");
        if (length == 0 && (!writer.CanGetUnflushedBytes || writer.UnflushedBytes >= ChunkBytes))
            await FlushAsync(writer, cancellationToken);
    }

    private static async ValueTask FlushAsync(PipeWriter writer, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        FlushResult flush = await writer.FlushAsync(cancellationToken);
        if (flush.IsCanceled)
            throw new OperationCanceledException(cancellationToken);
        if (flush.IsCompleted)
            throw new IOException("The reader stopped before the OCS message was written.");
    }

    private static void ClearAndReturn(byte[] buffer)
    {
        buffer.AsSpan().Clear();
        ArrayPool<byte>.Shared.Return(buffer);
    }

    internal sealed class ControlDocument(JsonDocument document, byte[] buffer, int length) : IDisposable
    {
        // JsonDocument references the pooled bytes until disposal.
        private byte[]? _buffer = buffer;
        internal ReadOnlySpan<byte> Utf8Bytes => (_buffer ?? throw new ObjectDisposedException(nameof(ControlDocument))).AsSpan(0, length);

        public JsonElement RootElement
        {
            get
            {
                ObjectDisposedException.ThrowIf(_buffer is null, this);
                return document.RootElement;
            }
        }

        public void Dispose()
        {
            byte[]? rented = Interlocked.Exchange(ref _buffer, null);
            if (rented is null)
                return;

            try
            {
                document.Dispose();
            }
            finally
            {
                ClearAndReturn(rented);
            }
        }
    }
}
