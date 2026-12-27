using System.Buffers;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

// Assembly can replay any retained range independently of the write cursor.
// A file error keeps the verified prefix and redirects writes to pooled pages.
internal sealed class QueryPayloadBuffer(long maximumBytes, Func<FileStream>? openFile = null) : Stream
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

    internal void CheckAppend(long bytes) =>
        StorageLimits.Check("query scratch bytes", checked(Length + bytes), maximumBytes);

    internal long PrepareAppend(long bytes)
    {
        CheckAppend(bytes);
        long offset = Length;
        if (_file is null && _pages is null && bytes > Math.Min(maximumBytes, QueryResponseSpool.MemoryBytes) - offset)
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

    internal void Rewind(long length)
    {
        long prefixLength = Math.Min(length, _prefix.Length);
        long fileLength = Math.Min(length - prefixLength, _fileLength);
        long pageBytes = length - prefixLength - fileLength;
        if (_file is not null)
        {
            if (fileLength == 0)
            {
                _file.Dispose();
                _file = null;
            }
            else if (_file.Length != fileLength)
                _file.SetLength(fileLength);
        }
        _fileLength = fileLength;
        if (prefixLength < _prefix.Length) _prefix.SetLength(prefixLength);
        if (_pages is not null)
        {
            int keep = pageBytes == 0 ? 0 : checked((int)((pageBytes - 1) / PageSize + 1));
            for (int i = _pages.Count - 1; i >= keep; i--)
            {
                ArrayPool<byte>.Shared.Return(_pages[i], clearArray: true);
                _pages.RemoveAt(i);
            }
        }
        _pageBytes = pageBytes;
    }

    public override async ValueTask WriteAsync(ReadOnlyMemory<byte> bytes, CancellationToken ct = default)
    {
        ct.ThrowIfCancellationRequested();
        CheckAppend(bytes.Length);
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
            FallBackToMemory();
            AppendMemory(bytes.Span);
        }
    }

    private void FallBackToMemory()
    {
        // A failed write can leave a partial block on disk.
        if (_file!.Length != _fileLength) _file.SetLength(_fileLength);
        _pages = [];
    }

    private void AppendMemory(ReadOnlySpan<byte> bytes)
    {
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
                long remaining = maximumBytes - Length;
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
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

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
