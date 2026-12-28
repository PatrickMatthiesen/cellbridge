using System.IO.Pipelines;

namespace CellBridge.FssHttp;

// Keep small MTOM headers and FSSHTTPB framing in the HTTP response pipe
// until a block is ready. The host owns the pipe and completes the response.
internal sealed class MtomPipeStream(PipeWriter writer) : Stream
{
    internal const int FlushBytes = 256 * 1024;
    private int _pending;

    public override async ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default)
    {
        while (!buffer.IsEmpty)
        {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(FlushBytes - _pending, buffer.Length);
            // Reserve the entire range so the pipe doesn't split a large payload into small segments.
            buffer.Span[..count].CopyTo(writer.GetSpan(count));
            writer.Advance(count);
            buffer = buffer[count..];
            _pending += count;
            if (_pending == FlushBytes) await FlushAsync(cancellationToken);
        }
    }

    // The spool is flushed before authorization is rechecked. Read exactly
    // this range into the pipe without a second copy or file read-ahead.
    internal async ValueTask WriteFileRangeAsync(FileStream file, long offset, int length, CancellationToken token)
    {
        var handle = file.SafeFileHandle;
        while (length > 0)
        {
            token.ThrowIfCancellationRequested();
            int count = Math.Min(FlushBytes - _pending, length);
            int read = await RandomAccess.ReadAsync(handle, writer.GetMemory(count)[..count], offset, token);
            if (read == 0) throw new EndOfStreamException("The staged query payload ended before its declared length.");
            writer.Advance(read);
            offset += read;
            length -= read;
            _pending += read;
            if (_pending == FlushBytes) await FlushAsync(token);
        }
    }

    public override async Task FlushAsync(CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (_pending == 0) return;
        var result = await writer.FlushAsync(cancellationToken);
        if (result.IsCanceled) throw new OperationCanceledException(cancellationToken);
        if (result.IsCompleted) throw new IOException("The client stopped reading the MTOM response.");
        _pending = 0;
    }

    public override bool CanRead => false;
    public override bool CanSeek => false;
    public override bool CanWrite => true;
    public override long Length => throw new NotSupportedException();
    public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
    public override void Flush() => throw new NotSupportedException();
    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
}
