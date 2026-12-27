using System.Buffers;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

// Append only. Assembly can read back any verified range without moving the
// write cursor. A file error keeps the committed prefix intact and redirects
// the failed write and all subsequent bytes to cleared, bounded memory pages.
internal sealed class QueryPayloadBuffer(long maximumMemoryBytes, Func<FileStream>? openFile = null) : Stream
{
    // A page holds a full in-memory batch. Renting one array per 64 KiB
    // database chunk quickly exhausts the shared pool on small hosts.
    private const int PageSize = QueryResponseSpool.BatchBytes;
    private readonly MemoryStream _prefix = new();
    private FileStream? _file;
    private long _fileLength;
    private List<byte[]>? _pages;
    private long _pageBytes;

    internal bool IsOnDisk => _file is not null;
    public override long Length => _prefix.Length + _fileLength + _pageBytes;
    public override long Position { get => Length; set => throw new NotSupportedException(); }

    internal long PrepareAppend(long bytes)
    {
        long offset = Length;
        if (_file is null && _pages is null && bytes > Math.Min(maximumMemoryBytes, QueryResponseSpool.MemoryBytes) - offset)
        {
            try
            {
                // Unbuffered writes make an out-of-space error observable while
                // the caller still owns the bytes needed for the retry.
                _file = openFile is not null ? openFile() : ConfidentialFileSystem.CreateFile(
                    Path.Combine(Path.GetTempPath(), "cellbridge-query-" + Guid.NewGuid().ToString("N") + ".tmp"),
                    options: FileOptions.Asynchronous | FileOptions.DeleteOnClose, bufferSize: 1);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or NotSupportedException)
            {
                _pages = [];
            }
        }
        return offset;
    }

    public override async ValueTask WriteAsync(ReadOnlyMemory<byte> bytes, CancellationToken ct = default)
    {
        ct.ThrowIfCancellationRequested();
        if (_pages is not null || _file is null)
        {
            AppendMemory(bytes.Span);
            return;
        }
        try
        {
            if (_file.Position != _fileLength) _file.Position = _fileLength;
            await _file.WriteAsync(bytes, ct).ConfigureAwait(false);
            _fileLength += bytes.Length;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            ct.ThrowIfCancellationRequested();
            _pages = [];
            AppendMemory(bytes.Span);
        }
    }

    public override void Write(ReadOnlySpan<byte> bytes)
    {
        if (_pages is null && _file is not null)
        {
            try
            {
                if (_file.Position != _fileLength) _file.Position = _fileLength;
                _file.Write(bytes);
                _fileLength += bytes.Length;
                return;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                _pages = [];
            }
        }
        AppendMemory(bytes);
    }

    private void AppendMemory(ReadOnlySpan<byte> bytes)
    {
        StorageLimits.Check("query memory bytes", checked(_prefix.Length + _pageBytes + bytes.Length), maximumMemoryBytes);
        if (_pages is null)
        {
            _prefix.Write(bytes);
            return;
        }
        while (!bytes.IsEmpty)
        {
            int position = (int)(_pageBytes % PageSize);
            if (position == 0)
            {
                long remaining = maximumMemoryBytes - _prefix.Length - _pageBytes;
                _pages.Add(ArrayPool<byte>.Shared.Rent((int)Math.Min(remaining, PageSize)));
            }
            int count = Math.Min(bytes.Length, PageSize - position);
            bytes[..count].CopyTo(_pages[^1].AsSpan(position));
            _pageBytes += count;
            bytes = bytes[count..];
        }
    }

    // A range can cross the file/memory boundary if a write ran out of space.
    internal readonly record struct Block(Stream? Source, long Offset, int Length, ReadOnlyMemory<byte> Memory = default)
    {
        internal Block(ReadOnlyMemory<byte> memory) : this(null, 0, memory.Length, memory) { }
    }

    internal Block NextBlock(long offset, int remaining)
    {
        if (offset < 0 || remaining > Length - offset)
            throw new EndOfStreamException("The staged query payload ended before its declared length.");
        if (offset < _prefix.Length)
        {
            int count = (int)Math.Min(remaining, _prefix.Length - offset);
            return new(_prefix.GetBuffer().AsMemory((int)offset, count));
        }
        offset -= _prefix.Length;
        if (offset < _fileLength)
            return new(_file!, offset, (int)Math.Min(remaining, _fileLength - offset));
        offset -= _fileLength;
        int position = (int)(offset % PageSize);
        return new(_pages![checked((int)(offset / PageSize))].AsMemory(position, Math.Min(remaining, PageSize - position)));
    }

    public override Task FlushAsync(CancellationToken ct) => _file?.FlushAsync(ct) ?? Task.CompletedTask;
    public override void Flush() => _file?.Flush();
    public override bool CanRead => false;
    public override bool CanSeek => false;
    public override bool CanWrite => true;
    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => Write(buffer.AsSpan(offset, count));

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            if (_pages is not null)
            {
                foreach (var page in _pages) ArrayPool<byte>.Shared.Return(page, clearArray: true);
                _pages.Clear();
            }
            _prefix.Dispose();
            _file?.Dispose();
        }
        base.Dispose(disposing);
    }
}
