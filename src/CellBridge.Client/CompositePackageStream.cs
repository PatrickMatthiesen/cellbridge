using System.Buffers;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Client;

internal readonly record struct ZipSegment(bool IsSource, long SourceOffset, int Length, ReadOnlyMemory<byte> Literal)
{
    internal static ZipSegment FromParent(long offset, int length) => new(true, offset, length, default);
    internal static ZipSegment FromBytes(ReadOnlyMemory<byte> bytes) => new(false, 0, bytes.Length, bytes);
}

/// <summary>
/// A read-only editor result. Local records reference the immutable parent or
/// the replacement ZIP. The base buffer is empty, private and non-writable.
/// Only an explicit ToArray request materializes a contiguous package.
/// </summary>
internal sealed class CompositePackageStream : MemoryStream
{
    private readonly ChunkMapStream _parentView;
    private readonly ZipSegment[] _segments;
    private readonly long[] _starts;
    private readonly int _length;
    private long _position;

    internal CompositePackageStream(ChunkMapStream parent, ZipSegment[] segments, int length,
        IReadOnlyDictionary<string, ValidatedZipEntry>? projectedEntries)
        : base([], writable: false)
    {
        _starts = new long[segments.Length];
        long position = 0;
        for (int i = 0; i < segments.Length; i++)
        {
            var segment = segments[i];
            if (segment.Length <= 0 || (segment.IsSource
                ? segment.SourceOffset < 0 || segment.SourceOffset > parent.Length - segment.Length
                : segment.Length != segment.Literal.Length))
                throw new InvalidDataException("Invalid edited ZIP record range.");
            _starts[i] = position;
            position += segment.Length;
        }
        if (position != length)
            throw new InvalidDataException("Edited package length disagrees with its ZIP records.");
        _parentView = parent.CreateIndependentView();
        _segments = segments;
        _length = length;
        ProjectedEntries = projectedEntries;
    }

    private CompositePackageStream(CompositePackageStream source) : base([], writable: false)
    {
        _parentView = source._parentView.CreateIndependentView();
        _segments = source._segments;
        _starts = source._starts;
        _length = source._length;
        ProjectedEntries = source.ProjectedEntries;
    }

    internal ChunkMapStream ParentStream => _parentView;
    internal FileChunkMap ParentChunkMap => _parentView.ChunkMap;
    internal DocumentPackage? ParentPackage => _parentView.Package;
    internal IReadOnlyList<ZipSegment> Segments => _segments;
    internal IReadOnlyDictionary<string, ValidatedZipEntry>? ProjectedEntries { get; }
    internal CompositePackageStream CreateIndependentView() => new(this);

    public override long Length
    {
        get { ObjectDisposedException.ThrowIf(!CanRead, this); return _length; }
    }

    public override int Capacity
    {
        get => (int)Length;
        set => throw new NotSupportedException();
    }

    public override long Position
    {
        get { ObjectDisposedException.ThrowIf(!CanRead, this); return _position; }
        set
        {
            ObjectDisposedException.ThrowIf(!CanRead, this);
            ArgumentOutOfRangeException.ThrowIfNegative(value);
            _position = value;
        }
    }

    public override long Seek(long offset, SeekOrigin loc)
    {
        long target = loc switch
        {
            SeekOrigin.Begin => offset,
            SeekOrigin.Current => checked(Position + offset),
            SeekOrigin.End => checked(Length + offset),
            _ => throw new ArgumentOutOfRangeException(nameof(loc)),
        };
        if (target < 0) throw new IOException("Cannot seek before the start of the package.");
        return Position = target;
    }

    // Position the independent parent cursor or return a slice of a literal.
    private (int Count, ReadOnlyMemory<byte> Literal) Next(int requested)
    {
        int index = Array.BinarySearch(_starts, _position);
        if (index < 0) index = ~index - 1;
        var segment = _segments[index];
        int offset = (int)(_position - _starts[index]);
        int count = Math.Min(requested, segment.Length - offset);
        if (!segment.IsSource) return (count, segment.Literal.Slice(offset, count));
        _parentView.Position = segment.SourceOffset + offset;
        return (count, default);
    }

    public override int Read(byte[] buffer, int offset, int count)
    {
        ValidateBufferArguments(buffer, offset, count);
        return Read(buffer.AsSpan(offset, count));
    }

    public override int ReadByte()
    {
        Span<byte> value = stackalloc byte[1];
        return Read(value) == 1 ? value[0] : -1;
    }

    public override int Read(Span<byte> buffer)
    {
        ObjectDisposedException.ThrowIf(!CanRead, this);
        int read = 0;
        while (read < buffer.Length && _position < _length)
        {
            var (count, literal) = Next(buffer.Length - read);
            if (literal.IsEmpty) _parentView.ReadExactly(buffer.Slice(read, count));
            else literal.Span.CopyTo(buffer[read..]);
            read += count;
            _position += count;
        }
        return read;
    }

    public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken)
    {
        ValidateBufferArguments(buffer, offset, count);
        return ReadAsync(buffer.AsMemory(offset, count), cancellationToken).AsTask();
    }

    public override async ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(!CanRead, this);
        cancellationToken.ThrowIfCancellationRequested();
        int read = 0;
        while (read < buffer.Length && _position < _length)
        {
            var (count, literal) = Next(buffer.Length - read);
            if (literal.IsEmpty)
                await _parentView.ReadExactlyAsync(buffer.Slice(read, count), cancellationToken).ConfigureAwait(false);
            else literal.CopyTo(buffer[read..]);
            read += count;
            _position += count;
        }
        return read;
    }

    public override byte[] ToArray()
    {
        using var view = CreateIndependentView();
        var result = new byte[_length];
        view.ReadExactly(result);
        return result;
    }

    public override void WriteTo(Stream stream)
    {
        using var view = CreateIndependentView();
        view.CopyTo(stream);
    }

    public override void CopyTo(Stream destination, int bufferSize)
    {
        ValidateCopyToArguments(destination, bufferSize);
        var buffer = ArrayPool<byte>.Shared.Rent(Math.Min(bufferSize, 64 * 1024));
        try
        {
            int read;
            while ((read = Read(buffer.AsSpan())) > 0) destination.Write(buffer, 0, read);
        }
        finally { ArrayPool<byte>.Shared.Return(buffer, clearArray: true); }
    }

    public override async Task CopyToAsync(Stream destination, int bufferSize, CancellationToken cancellationToken)
    {
        ValidateCopyToArguments(destination, bufferSize);
        var buffer = ArrayPool<byte>.Shared.Rent(Math.Min(bufferSize, 64 * 1024));
        try
        {
            int read;
            while ((read = await ReadAsync(buffer.AsMemory(), cancellationToken).ConfigureAwait(false)) > 0)
                await destination.WriteAsync(buffer.AsMemory(0, read), cancellationToken).ConfigureAwait(false);
        }
        finally { ArrayPool<byte>.Shared.Return(buffer, clearArray: true); }
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing) _parentView.Dispose();
        base.Dispose(disposing);
    }
}
