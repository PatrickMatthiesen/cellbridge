using System.Runtime.InteropServices;
using CellBridge.Client.Excel;
using CellBridge.Client.PowerPoint;
using Xunit.Abstractions;

namespace CellBridge.Client.Tests;

public sealed class BrowserPackageInputTests(ITestOutputHelper output)
{
    private const string SizeError = "Package exceeds the test limit.";

    [Fact]
    public void SeekableReadUsesTheRemainingLengthAndHandlesShortReads()
    {
        using var input = new ShortReadStream([0, 1, 2, 3], canSeek: true) { Position = 1 };

        var (bytes, bufferCapacity) = BrowserPackageInput.Read(input, 3, SizeError);

        Assert.Equal<byte>([1, 2, 3], bytes);
        Assert.Equal(0, bufferCapacity);
        Assert.Equal(4, input.Position);
    }

    [Fact]
    public void SeekableReadOwnsItsWritableBytes()
    {
        byte[] source = [1, 2, 3];
        using var input = new MemoryStream(source);

        var (bytes, _) = BrowserPackageInput.Read(input, 3, SizeError);

        bytes[0] = 4;
        source[1] = 5;
        Assert.Equal<byte>([1, 5, 3], source);
        Assert.Equal<byte>([4, 2, 3], bytes);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void CallerOwnedSliceIsCopiedForReadingAndCommit(bool publiclyVisible)
    {
        byte[] source = [0, 1, 2, 3, 4];
        using var input = new MemoryStream(source, 1, 3, writable: true, publiclyVisible) { Position = 1 };

        var (read, capacity) = BrowserPackageInput.Read(input, 2, SizeError);
        Assert.Equal(0, capacity);
        Assert.Equal(3, input.Position);
        var commit = BrowserPackageInput.GetCommitBytes(input);
        Assert.Equal(3, input.Position);

        source[2] = 9;
        Assert.Equal<byte>([2, 3], read);
        Assert.Equal<byte>([1, 2, 3], commit.ToArray());
    }

    [Fact]
    public void OwnedStreamCopiesOnlyTheRemainingBytesWhenReadFromAnOffset()
    {
        byte[] source = [1, 2, 3];
        using var input = BrowserPackageInput.CreateOwnedStream(source);
        input.Position = 1;

        var (read, capacity) = BrowserPackageInput.Read(input, 2, SizeError);

        Assert.Equal(0, capacity);
        Assert.Equal<byte>([2, 3], read);
        Assert.Equal(3, input.Position);
        read[0] = 9;
        Assert.Equal<byte>([1, 2, 3], BrowserPackageInput.GetCommitBytes(input).ToArray());
    }

    [Fact]
    public void OwnedStreamEnforcesLengthLimitBeforeGrantingAccessToBytes()
    {
        using var input = BrowserPackageInput.CreateOwnedStream([1, 2, 3]);

        var error = Assert.Throws<InvalidDataException>(() => BrowserPackageInput.Read(input, 2, SizeError));

        Assert.Equal(SizeError, error.Message);
        Assert.Equal(0, input.Position);
        Assert.Equal(3, input.Length);
        Assert.False(input.CanWrite);
        Assert.False(input.TryGetBuffer(out _));
        Assert.Throws<NotSupportedException>(() => input.SetLength(2));
    }

    [Fact]
    public void OwnedCommandCommitAvoidsPackageSizedAllocation()
    {
        var source = new byte[8 * 1024 * 1024];
        using var owned = BrowserPackageInput.CreateOwnedStream(source);
        using var callerOwned = new MemoryStream(source, writable: false);
        BrowserPackageInput.GetCommitBytes(owned);
        owned.Position = 1;

        var before = GC.GetAllocatedBytesForCurrentThread();
        var commit = BrowserPackageInput.GetCommitBytes(owned);
        var ownedAllocations = GC.GetAllocatedBytesForCurrentThread() - before;

        before = GC.GetAllocatedBytesForCurrentThread();
        var callerCommit = BrowserPackageInput.GetCommitBytes(callerOwned);
        var callerAllocations = GC.GetAllocatedBytesForCurrentThread() - before;

        output.WriteLine($"Commit handoff: {ownedAllocations:N0} bytes for the owned stream, " +
            $"{callerAllocations:N0} bytes for the caller-owned stream.");
        Assert.InRange(ownedAllocations, 0, 1024);
        Assert.True(callerAllocations >= source.Length);
        Assert.True(MemoryMarshal.TryGetArray(commit, out var segment));
        Assert.Same(source, segment.Array);
        Assert.Equal(0, segment.Offset);
        Assert.Equal(source.Length, segment.Count);
        Assert.Equal(1, owned.Position);
        Assert.True(MemoryMarshal.TryGetArray(callerCommit, out var callerSegment));
        Assert.NotSame(source, callerSegment.Array);
    }

    [Fact]
    public void SeekableReadPastEndReturnsEmptyAndPreservesPosition()
    {
        using var input = new MemoryStream([1]) { Position = 2 };

        var (bytes, bufferCapacity) = BrowserPackageInput.Read(input, 1, SizeError);

        Assert.Empty(bytes);
        Assert.Equal(0, bufferCapacity);
        Assert.Equal(2, input.Position);
    }

    [Fact]
    public void NonSeekableReadHandlesShortReadsAndReportsTheCopyBuffer()
    {
        using var input = new ShortReadStream([1, 2, 3], canSeek: false);

        var (bytes, bufferCapacity) = BrowserPackageInput.Read(input, 3, SizeError);

        Assert.Equal<byte>([1, 2, 3], bytes);
        Assert.True(bufferCapacity >= bytes.Length);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void RejectsPackagesOverTheLimit(bool canSeek)
    {
        using var input = new ShortReadStream([1, 2, 3], canSeek);

        var error = Assert.Throws<InvalidDataException>(() => BrowserPackageInput.Read(input, 2, SizeError));

        Assert.Equal(SizeError, error.Message);
        if (canSeek)
            Assert.Equal(0, input.Position);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(2)]
    [InlineData(4)]
    public void RejectsSeekableStreamsWithIncorrectLengths(int reportedLength)
    {
        using var input = new ShortReadStream([1, 2, 3], canSeek: true, reportedLength);

        Assert.Throws<InvalidDataException>(() => BrowserPackageInput.Read(input, 4, SizeError));
    }

    [Fact]
    public void RejectsExtraBytesBeyondTheReportedLengthAtTheLimit()
    {
        using var input = new ShortReadStream([1, 2, 3], canSeek: true, reportedLength: 2);

        var error = Assert.Throws<InvalidDataException>(() => BrowserPackageInput.Read(input, 2, SizeError));

        Assert.Equal(SizeError, error.Message);
    }

    [Theory]
    [InlineData(true, 1)]
    [InlineData(false, 1)]
    [InlineData(true, 4)]
    [InlineData(false, 4)]
    public void ReadObservesCancellationDuringDataAndEndOfStreamReads(bool canSeek, int cancelOnRead)
    {
        using var cancellation = new CancellationTokenSource();
        var reads = 0;
        using var input = new ShortReadStream([1, 2, 3], canSeek, onRead: () =>
        {
            if (++reads == cancelOnRead)
                cancellation.Cancel();
        });

        var error = Assert.Throws<OperationCanceledException>(() =>
            BrowserPackageInput.Read(input, 3, SizeError, cancellation.Token));

        Assert.Equal(cancellation.Token, error.CancellationToken);
        Assert.Equal(cancelOnRead, reads);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ExcelOperationReportsPackageSizeLimit(bool canSeek)
    {
        using var input = new ShortReadStream([1, 2, 3], canSeek);
        var (result, updated) = ExcelDocumentPackage.Execute(input, new(ExcelDocumentOperation.ListSheets), "v1",
            canEdit: true, new() { MaxPackageBytes = 3, MaxSessionBytes = 4 });

        Assert.Equal(ExcelDocumentStatus.Unsupported, result.Status);
        Assert.Equal("The workbook exceeds the Excel package size limit.", result.Message);
        Assert.Null(updated);
    }

    [Fact]
    public void PowerPointOperationReportsPackageSizeLimitBeforeReading()
    {
        var reads = 0;
        using var input = new ShortReadStream([], canSeek: true,
            reportedLength: OfficePackageLimits.DefaultPackageBytes + 1, onRead: () => reads++);
        var (result, updated) = PowerPointDocumentPackage.Execute(input, new(PowerPointDocumentOperation.ListSlides),
            "v1", canEdit: true);

        Assert.Equal(PowerPointDocumentStatus.Unsupported, result.Status);
        Assert.Equal("The command cannot process this PowerPoint presentation.", result.Message);
        Assert.Null(updated);
        Assert.Equal(0, reads);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void NativeOperationsPreserveStreamReadFailureBehavior(bool canSeek)
    {
        var failure = new IOException("Package read failed.");
        using var input = new ShortReadStream([1], canSeek, onRead: () => throw failure);

        var error = Assert.Throws<IOException>(() => ExcelDocumentPackage.Execute(input,
            new(ExcelDocumentOperation.ListSheets), "v1", canEdit: true));
        Assert.Same(failure, error);

        var (result, updated) = PowerPointDocumentPackage.Execute(input, new(PowerPointDocumentOperation.ListSlides),
            "v1", canEdit: true);
        Assert.Equal(PowerPointDocumentStatus.RequestFailed, result.Status);
        Assert.Equal("The PowerPoint presentation could not be read.", result.Message);
        Assert.Null(updated);
    }

    private sealed class ShortReadStream(byte[] bytes, bool canSeek, long? reportedLength = null, Action? onRead = null) : Stream
    {
        private readonly MemoryStream _input = new(bytes);

        public override bool CanRead => true;
        public override bool CanSeek => canSeek;
        public override bool CanWrite => false;
        public override long Length => canSeek ? reportedLength ?? _input.Length : throw new NotSupportedException();
        public override long Position
        {
            get => canSeek ? _input.Position : throw new NotSupportedException();
            set
            {
                if (!canSeek)
                    throw new NotSupportedException();
                _input.Position = value;
            }
        }

        public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));
        public override int Read(Span<byte> buffer)
        {
            onRead?.Invoke();
            return _input.Read(buffer[..Math.Min(buffer.Length, 1)]);
        }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void Flush() => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        protected override void Dispose(bool disposing)
        {
            if (disposing)
                _input.Dispose();
            base.Dispose(disposing);
        }
    }
}
