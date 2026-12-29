using System.Buffers;
using System.Buffers.Binary;
using System.IO.Pipelines;
using System.Text;
using System.Text.Json;
using CellBridge.FssHttpB.OfficeCollaboration;
using Xunit.Abstractions;
using ControlDocument = CellBridge.FssHttpB.OfficeCollaboration.OcsPipeCodec.ControlDocument;

namespace CellBridge.FssHttpB.Tests;

[CollectionDefinition("OCS codec allocations", DisableParallelization = true)]
public sealed class OcsCodecAllocationCollection;

[Collection("OCS codec allocations")]
public sealed class OcsPipeCodecTests(ITestOutputHelper output)
{
    private static readonly byte[] EmptyControl = "{}"u8.ToArray();
    private static readonly byte[] ControlFrame = [.. Header(3, 0, 2), .. EmptyControl];
    private static readonly byte[] Terminator = Header(1, 0, 0);

    [Fact]
    public async Task ReadsSingleByteFragmentsThroughBackpressure()
    {
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        var pipe = new Pipe(new PipeOptions(pauseWriterThreshold: 1, resumeWriterThreshold: 1));
        byte[] json = "{\"format\":\"révision \\ud83d\\ude80\"}"u8.ToArray();
        byte[] payload = [0x00, 0xff, 0x80];
        byte[] wire =
        [
            .. Header(3, 0, (ulong)json.Length), .. json,
            .. Header(2, 4, 3), .. "🚀"u8, .. payload,
            .. Header(2, 5, 0), .. "empty"u8,
            .. Terminator,
        ];
        var byteValues = new List<byte>();
        int emptyCallbacks = 0;
        Task<ControlDocument> read = ReadAndCompleteAsync(pipe.Reader, async (name, length, chunk, token) =>
        {
            Assert.Equal(timeout.Token, token);
            await Task.Yield();
            if (name == "empty")
            {
                Assert.Equal(0, length);
                Assert.True(chunk.IsEmpty);
                emptyCallbacks++;
                return;
            }

            Assert.Equal("🚀", name);
            Assert.Equal(payload.Length, length);
            Assert.Equal(1, chunk.Length);
            byteValues.Add(chunk.Span[0]);
        }, timeout.Token);

        try
        {
            for (int i = 0; i < wire.Length; i++)
                await pipe.Writer.WriteAsync(wire.AsMemory(i, 1), timeout.Token);
        }
        finally
        {
            await pipe.Writer.CompleteAsync();
        }

        using ControlDocument document = await read;
        Assert.Equal("révision 🚀", document.RootElement.GetProperty("format").GetString());
        Assert.Equal(payload, byteValues);
        Assert.Equal(1, emptyCallbacks);
    }

    [Fact]
    public async Task WritesExpectedFrameBytesAtExactLimits()
    {
        const string name = "é";
        var source = new GeneratedBlobStream(3, maximumRead: 1);
        var empty = new GeneratedBlobStream(0);
        var blobs = new OcsBlobSource[]
        {
            new(name, 3, _ => ValueTask.FromResult<Stream>(source)),
            new(name, 0, _ => ValueTask.FromResult<Stream>(empty)),
        };
        const byte value = GeneratedBlobStream.Value;
        byte[] expected =
        [
            .. ControlFrame,
            .. Header(2, 2, 3), .. "é"u8, value, value, value,
            .. Header(2, 2, 0), .. "é"u8,
            .. Terminator,
        ];
        var limits = new OcsFrameLimits(expected.Length, 4, 2, 3);
        Assert.Equal(expected.LongLength, OcsPipeCodec.MeasureResponse(EmptyControl.Length, blobs, limits));

        using var stream = new MemoryStream();
        PipeWriter writer = PipeWriter.Create(stream, new StreamPipeWriterOptions(leaveOpen: true));
        await OcsPipeCodec.WriteAsync(writer, EmptyControl, blobs, limits, CancellationToken.None);
        await writer.CompleteAsync();

        Assert.True(source.Disposed);
        Assert.True(empty.Disposed);
        Assert.Equal(expected, stream.ToArray());
        using ControlDocument document = await ReadBytesAsync(expected, limits, maxJsonBytes: 2);
        Assert.Equal(JsonValueKind.Object, document.RootElement.ValueKind);
    }

    [Fact]
    public async Task WritesSegmentedResponseControlAtExactLimits()
    {
        var value = new { Values = Enumerable.Repeat(new string('x', 700) + " révision 🚀", 128).ToArray() };
        byte[] expectedJson = JsonSerializer.SerializeToUtf8Bytes(value);
        using var control = OcsResponseControl.Serialize(value, expectedJson.Length);
        Assert.Equal(expectedJson.Length, control.Length);
        Assert.False(control.Bytes.IsSingleSegment);
        foreach (ReadOnlyMemory<byte> page in control.Bytes)
            Assert.InRange(page.Length, 1, 16 * 1024);

        byte[] payload = [0x00, 0xff, 0x80];
        const string name = "é";
        byte[] expected =
        [
            .. Header(3, 0, (ulong)expectedJson.Length), .. expectedJson,
            .. Header(2, 2, 3), .. "é"u8, .. payload,
            .. Terminator,
        ];
        var limits = new OcsFrameLimits(expected.Length, 3, 2, expectedJson.Length);
        OcsBlobSource[] blobs = [new(name, payload.Length, _ => ValueTask.FromResult<Stream>(new MemoryStream(payload)))];
        Assert.Equal(expected.LongLength, OcsPipeCodec.MeasureResponse(control.Length, blobs, limits));
        using var destination = new MemoryStream();
        PipeWriter writer = PipeWriter.Create(destination, new StreamPipeWriterOptions(leaveOpen: true));

        await OcsPipeCodec.WriteAsync(writer, control, blobs, limits, CancellationToken.None);
        await writer.CompleteAsync();

        Assert.Equal(expected, destination.ToArray());
        control.Dispose();
        Assert.Throws<ObjectDisposedException>(() => control.Bytes);
    }

    [Fact]
    public void MeasuresControlAndTerminatorAtExactLimits()
    {
        int wireLength = ControlFrame.Length + Terminator.Length;
        var limits = new OcsFrameLimits(wireLength, 2, 1, EmptyControl.Length);

        Assert.Equal(wireLength, OcsPipeCodec.MeasureResponse(EmptyControl.Length, [], limits));
        Assert.Throws<InvalidDataException>(() => OcsPipeCodec.MeasureResponse(-1, [], limits));
        Assert.Throws<InvalidDataException>(() => OcsPipeCodec.MeasureResponse((long)int.MaxValue + 1, [], limits));
        Assert.Throws<InvalidDataException>(() => OcsPipeCodec.MeasureResponse(EmptyControl.Length, [],
            new OcsFrameLimits(wireLength - 1, 2, 1, EmptyControl.Length)));
    }

    [Fact]
    public void BoundsSerializedResponseControlAndRequiresAnObject()
    {
        using var smallest = OcsResponseControl.Serialize(new { }, 2);
        Assert.Equal(2, smallest.Length);
        Assert.Throws<InvalidDataException>(() => OcsResponseControl.Serialize(new { }, 1));
        Assert.Throws<InvalidDataException>(() => OcsResponseControl.Serialize(new { }, 0));
        Assert.Throws<InvalidDataException>(() => OcsResponseControl.Serialize(new[] { 1 }, 256));
        var error = Assert.Throws<InvalidDataException>(() => OcsResponseControl.Serialize(
            new { Value = new string('x', 64 * 1024) }, 128 * 1024));
        Assert.Contains("token", error.Message);
    }

    [Fact]
    public void ReusesResponsePagesAfterSuccessAndSizeFailure()
    {
        var value = new { Values = Enumerable.Repeat(new string('x', 1000), 192).ToArray() };
        int length = JsonSerializer.SerializeToUtf8Bytes(value).Length;
        using (OcsResponseControl.Serialize(value, length)) { }
        Assert.Throws<InvalidDataException>(() => OcsResponseControl.Serialize(value, length - 1));

        const int repeats = 8;
        long start = GC.GetAllocatedBytesForCurrentThread();
        for (int i = 0; i < repeats; i++)
        {
            using (OcsResponseControl.Serialize(value, length)) { }
            Assert.Throws<InvalidDataException>(() => OcsResponseControl.Serialize(value, length - 1));
        }
        long pooledBytes = GC.GetAllocatedBytesForCurrentThread() - start;

        start = GC.GetAllocatedBytesForCurrentThread();
        for (int i = 0; i < repeats; i++)
            _ = JsonSerializer.SerializeToUtf8Bytes(value);
        long contiguousBytes = GC.GetAllocatedBytesForCurrentThread() - start;

        output.WriteLine($"Serialized a {length:N0}-byte object {repeats} times. Managed allocations were {pooledBytes:N0} bytes with pooled pages (including {repeats} size failures) and {contiguousBytes:N0} bytes with SerializeToUtf8Bytes.");
        Assert.True(pooledBytes < contiguousBytes / 2, $"Allocated {pooledBytes:N0} bytes while reusing pooled response pages.");
    }

    [Fact]
    public async Task Idle_response_flushes_once_and_small_blobs_share_a_flush()
    {
        using var output = new CountingStream();
        var writer = PipeWriter.Create(output, new StreamPipeWriterOptions(leaveOpen: true));
        try
        {
            await OcsPipeCodec.WriteAsync(writer, EmptyControl, [], OcsFrameLimits.Default, default);
            Assert.Equal(1, output.Flushes);
            var blobs = Enumerable.Range(0, 40).Select(i => new OcsBlobSource($"part-{i}", i,
                _ => ValueTask.FromResult<Stream>(new GeneratedBlobStream(i)))).ToArray();
            await OcsPipeCodec.WriteAsync(writer, EmptyControl, blobs, OcsFrameLimits.Default, default);
            Assert.Equal(3, output.Flushes);
        }
        finally { await writer.CompleteAsync(); }
    }

    private sealed class CountingStream : MemoryStream
    {
        internal int Flushes { get; private set; }
        public override Task FlushAsync(CancellationToken cancellationToken)
        {
            Flushes++;
            return base.FlushAsync(cancellationToken);
        }
    }

    [Fact]
    public async Task CancelsABackpressuredResponseControlBeforeOpeningBlobs()
    {
        using var cancellation = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        var pipe = new Pipe(new PipeOptions(pauseWriterThreshold: 1, resumeWriterThreshold: 1));
        var value = new { Values = Enumerable.Repeat(new string('x', 1000), 64).ToArray() };
        using var control = OcsResponseControl.Serialize(value, 128 * 1024);
        Task write = OcsPipeCodec.WriteAsync(pipe.Writer, control,
            [new("blob", 0, _ => throw new InvalidOperationException("Opened a source before the control was written."))],
            OcsFrameLimits.Default, cancellation.Token).AsTask();

        try
        {
            ReadResult result = await pipe.Reader.ReadAsync(cancellation.Token);
            try
            {
                Assert.InRange(result.Buffer.Length, OcsFrameHeader.Length + 1, OcsFrameHeader.Length + 16 * 1024);
                Assert.True(result.Buffer.Length < OcsFrameHeader.Length + control.Length);
                Assert.False(write.IsCompleted);
                cancellation.Cancel();
                await Assert.ThrowsAnyAsync<OperationCanceledException>(() => write);
            }
            finally
            {
                pipe.Reader.AdvanceTo(result.Buffer.End);
            }
        }
        finally
        {
            await pipe.Writer.CompleteAsync();
            await pipe.Reader.CompleteAsync();
        }
    }

    [Theory]
    [InlineData(0, 1)]
    [InlineData(1, 0)]
    [InlineData(2, 3)]
    [InlineData(3, 2)]
    public async Task RejectsLengthMismatchesAndDisposesTheStream(int actual, int declared)
    {
        var source = new GeneratedBlobStream(actual);
        var pipe = new Pipe();
        try
        {
            var error = await Assert.ThrowsAsync<InvalidDataException>(() => OcsPipeCodec.WriteAsync(
                pipe.Writer, EmptyControl, [new("blob", declared, _ => ValueTask.FromResult<Stream>(source))],
                OcsFrameLimits.Default, CancellationToken.None).AsTask());

            Assert.Contains(actual < declared ? "before its declared length" : "exceeds its declared length", error.Message);
            Assert.True(source.Disposed);
        }
        finally
        {
            await pipe.Writer.CompleteAsync();
            await pipe.Reader.CompleteAsync();
        }
    }

    [Theory]
    [InlineData("", 0, 128, 3, 4, 8)]
    [InlineData("blob", -1, 128, 3, 4, 8)]
    [InlineData("blob", 4294967296L, 128, 3, 4, 8)]
    [InlineData("blob", 0, 128, 2, 4, 8)]
    [InlineData("é", 0, 128, 3, 1, 8)]
    [InlineData("🚀", 0, 128, 3, 3, 8)]
    [InlineData("blob", 9, 128, 3, 4, 8)]
    [InlineData("blob", 8, 61, 3, 4, 8)]
    public async Task RejectsOutOfBoundsSourcesBeforeOpeningThem(
        string name, long length, int messageLimit, int frameLimit, int nameLimit, int payloadLimit)
    {
        var limits = new OcsFrameLimits(messageLimit, frameLimit, nameLimit, payloadLimit);
        using var outputStream = new MemoryStream();
        PipeWriter writer = PipeWriter.Create(outputStream, new StreamPipeWriterOptions(leaveOpen: true));
        OcsBlobSource[] blobs = [new(name, length, _ => throw new InvalidOperationException("Opened an invalid source."))];
        using var control = OcsResponseControl.Serialize(new { }, 2);
        Assert.Throws<InvalidDataException>(() => OcsPipeCodec.MeasureResponse(control.Length, blobs, limits));
        await Assert.ThrowsAsync<InvalidDataException>(() => OcsPipeCodec.WriteAsync(
            writer, EmptyControl, blobs, limits, CancellationToken.None).AsTask());
        await Assert.ThrowsAsync<InvalidDataException>(() => OcsPipeCodec.WriteAsync(
            writer, control, blobs, limits, CancellationToken.None).AsTask());
        Assert.Equal(0, writer.UnflushedBytes);
        await writer.CompleteAsync();
        Assert.Equal(0, outputStream.Length);
    }

    [Theory]
    [InlineData(3U, 0U, 9UL, 128, 3, 4, 8, 8, "frame payload")]
    [InlineData(3U, 0U, 1UL << 32, 128, 3, 4, 8, 8, "frame payload")]
    [InlineData(3U, 0U, 9UL, 128, 3, 4, 16, 8, "control JSON")]
    [InlineData(2U, 5U, 0UL, 128, 3, 4, 8, 8, "frame name")]
    [InlineData(2U, 1U, 0UL, 128, 2, 4, 8, 8, "frame limit")]
    [InlineData(2U, 4U, 8UL, 61, 3, 4, 8, 8, "message exceeds")]
    [InlineData(2U, 1U, ulong.MaxValue, 128, 3, 4, 8, 8, "frame payload")]
    public async Task RejectsFrameLimitsAsSoonAsTheHeaderArrives(uint kind, uint nameLength, ulong length,
        int messageLimit, int frameLimit, int nameLimit, int payloadLimit, int jsonLimit, string reason)
    {
        var limits = new OcsFrameLimits(messageLimit, frameLimit, nameLimit, payloadLimit);
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        var pipe = new Pipe();
        byte[] wire = kind == 3 ? Header(kind, nameLength, length) : [.. ControlFrame, .. Header(kind, nameLength, length)];
        await pipe.Writer.WriteAsync(wire, timeout.Token);
        try
        {
            var error = await Assert.ThrowsAsync<InvalidDataException>(() => OcsPipeCodec.ReadAsync(
                pipe.Reader, IgnoreBlob, limits, jsonLimit, timeout.Token).AsTask());
            Assert.Contains(reason, error.Message, StringComparison.OrdinalIgnoreCase);
        }
        finally
        {
            await pipe.Writer.CompleteAsync();
            await pipe.Reader.CompleteAsync();
        }
    }

    [Fact]
    public async Task RejectsTruncatedAndMisorderedFrames()
    {
        byte[][] malformed =
        [
            [],
            Header(3, 0, 2)[..15],
            [.. Header(3, 0, 2), (byte)'{'],
            Terminator,
            [.. Header(2, 1, 0), (byte)'b', .. ControlFrame, .. Terminator],
            [.. Header(3, 1, 2), (byte)'b', .. EmptyControl, .. Terminator],
            ControlFrame,
            [.. ControlFrame, .. ControlFrame, .. Terminator],
            [.. ControlFrame, .. Header(4, 0, 0), .. Terminator],
            [.. ControlFrame, .. Header(2, 0, 0), .. Terminator],
            [.. ControlFrame, .. Header(2, 1, 0), (byte)0xff, .. Terminator],
            [.. ControlFrame, .. Header(2, 2, 0), (byte)'b'],
            [.. ControlFrame, .. Header(2, 1, 2), (byte)'b', (byte)1],
            [.. ControlFrame, .. Header(1, 1, 0), (byte)'b'],
            [.. ControlFrame, .. Header(1, 0, 1), (byte)1],
            [.. ControlFrame, .. Terminator, 0],
            [.. ControlFrame, .. Terminator, .. Terminator],
        ];

        foreach (byte[] wire in malformed)
            await Assert.ThrowsAsync<InvalidDataException>(() => ReadBytesAsync(wire));
    }

    [Theory]
    [InlineData("")]
    [InlineData("null")]
    [InlineData("[]")]
    [InlineData("{broken}")]
    [InlineData("{} {}")]
    [InlineData("{\"x\":1,\"x\":2}")]
    [InlineData("{\"nested\":[{\"x\":1,\"\\u0078\":2}]}")]
    [InlineData("{\"\\ud800\":1,\"x\":2}")]
    [InlineData("{\"x\":\"\\ud800\"}")]
    public async Task RejectsInvalidControlJsonOnReadAndWrite(string value)
    {
        await AssertRejectsControlAsync(Encoding.UTF8.GetBytes(value));
    }

    [Fact]
    public async Task RejectsInvalidUtf8InControlStringValues()
    {
        await AssertRejectsControlAsync([.. "{\"value\":\""u8, 0xc0, 0xaf, .. "\"}"u8]);
    }

    [Fact]
    public async Task RejectsAnInvalidUnicodeBlobNameBeforeOpeningTheSource()
    {
        var pipe = new Pipe();
        OcsBlobSource[] blobs = [new("\ud800", 0, _ => throw new InvalidOperationException("Opened an invalid source."))];
        var measurementError = Assert.Throws<InvalidDataException>(() =>
            OcsPipeCodec.MeasureResponse(EmptyControl.Length, blobs, OcsFrameLimits.Default));
        Assert.Contains("name is not valid UTF-8", measurementError.Message);
        var error = await Assert.ThrowsAsync<InvalidDataException>(() => OcsPipeCodec.WriteAsync(
            pipe.Writer, EmptyControl, blobs, OcsFrameLimits.Default, CancellationToken.None).AsTask());
        Assert.Contains("name is not valid UTF-8", error.Message);
        Assert.Equal(0, pipe.Writer.UnflushedBytes);
        await pipe.Writer.CompleteAsync();
        await pipe.Reader.CompleteAsync();
    }

    [Fact]
    public async Task RejectsBytesThatArriveAfterTheTerminatorInAnotherFlush()
    {
        var pipe = new Pipe();
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        byte[] wire = [.. ControlFrame, .. Terminator];
        await pipe.Writer.WriteAsync(wire, timeout.Token);
        Task<ControlDocument> read = ReadAndCompleteAsync(pipe.Reader, IgnoreBlob, timeout.Token);
        try
        {
            Assert.False(read.IsCompleted);
            await pipe.Writer.WriteAsync(new byte[] { 0 }, timeout.Token);
            var error = await Assert.ThrowsAsync<InvalidDataException>(() => read);
            Assert.Contains("bytes after its terminator", error.Message);
        }
        finally
        {
            await pipe.Writer.CompleteAsync();
        }
    }

    [Fact]
    public async Task CancelsAPendingRead()
    {
        var pipe = new Pipe();
        using var cancellation = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        Task<ControlDocument> read = ReadAndCompleteAsync(pipe.Reader, IgnoreBlob, cancellation.Token);
        cancellation.Cancel();
        var error = await Assert.ThrowsAnyAsync<OperationCanceledException>(() => read);
        Assert.Equal(cancellation.Token, error.CancellationToken);
        await pipe.Writer.CompleteAsync();
    }

    [Fact]
    public async Task CancelsABackpressuredWriteAndDisposesItsSource()
    {
        using var cancellation = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        var pipe = new Pipe(new PipeOptions(pauseWriterThreshold: 1, resumeWriterThreshold: 1));
        var source = new GeneratedBlobStream(32 * 1024);
        Task write = WriteAndCompleteAsync(pipe.Writer, source, source.Remaining, cancellation.Token);
        try
        {
            ReadResult control = await pipe.Reader.ReadAsync(cancellation.Token);
            pipe.Reader.AdvanceTo(control.Buffer.End);
            ReadResult blob = await pipe.Reader.ReadAsync(cancellation.Token);
            try
            {
                Assert.False(write.IsCompleted);
                cancellation.Cancel();
                await Assert.ThrowsAnyAsync<OperationCanceledException>(() => write);
                Assert.True(source.Disposed);
            }
            finally
            {
                pipe.Reader.AdvanceTo(blob.Buffer.End);
            }
        }
        finally
        {
            await pipe.Reader.CompleteAsync();
        }
    }

    [Fact]
    public async Task ControlRemainsReadableUntilDisposed()
    {
        byte[] wire = [.. ControlFrame, .. Terminator];
        using ControlDocument control = await ReadBytesAsync(wire);
        JsonElement element = control.RootElement;
        wire.AsSpan().Clear();
        using ControlDocument other = await ReadBytesAsync([.. ControlFrame, .. Terminator]);
        Assert.Equal("{}", element.GetRawText());

        control.Dispose();
        control.Dispose();

        Assert.Throws<ObjectDisposedException>(() => control.RootElement);
        Assert.Throws<ObjectDisposedException>(() => element.GetRawText());
        Assert.Equal("{}", other.RootElement.GetRawText());
    }

    [Fact]
    public async Task ReusesLargeControlBuffersAfterSuccessAndFailure()
    {
        const int length = 1024 * 1024;
        byte[] wire = new byte[16 + length + 16 + 1];
        Header(3, 0, length).CopyTo(wire, 0);
        wire.AsSpan(16, length).Fill((byte)' ');
        EmptyControl.CopyTo(wire, 16);
        Terminator.CopyTo(wire, 16 + length);

        // Warm the same byte and JSON metadata pool buckets before measuring.
        using (await ReadControlAsync(wire.Length - 1)) { }

        long start = GC.GetTotalAllocatedBytes(precise: true);
        for (int i = 0; i < 3; i++)
        {
            // The trailing byte fails after parsing. The malformed object fails during parsing.
            await Assert.ThrowsAsync<InvalidDataException>(() => ReadControlAsync(wire.Length));
            wire[16] = (byte)'[';
            await Assert.ThrowsAsync<InvalidDataException>(() => ReadControlAsync(wire.Length - 1));
            wire[16] = (byte)'{';
            using ControlDocument control = await ReadControlAsync(wire.Length - 1);
            Assert.Equal(JsonValueKind.Object, control.RootElement.ValueKind);
        }

        long allocatedBytes = GC.GetTotalAllocatedBytes(precise: true) - start;
        output.WriteLine($"Read nine {length:N0}-byte control frames on success and failure paths. Managed allocations {allocatedBytes:N0} bytes.");
        Assert.True(allocatedBytes < length / 4, $"Allocated {allocatedBytes:N0} bytes while reusing pooled control buffers.");

        async Task<ControlDocument> ReadControlAsync(int wireLength)
        {
            PipeReader reader = PipeReader.Create(new ReadOnlySequence<byte>(wire.AsMemory(0, wireLength)));
            try
            {
                return await OcsPipeCodec.ReadAsync(reader, IgnoreBlob, OcsFrameLimits.Default, length, CancellationToken.None);
            }
            finally
            {
                await reader.CompleteAsync();
            }
        }
    }

    [Fact]
    public async Task StreamsLargeGeneratedBlobInBoundedBorrowedChunks()
    {
        const int length = 32 * 1024 * 1024;
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(20));
        var pipe = new Pipe(new PipeOptions(pauseWriterThreshold: 1024, resumeWriterThreshold: 512));
        var source = new GeneratedBlobStream(length);
        int received = 0;
        int callbacks = 0;
        int largestChunk = 0;

        long start = GC.GetTotalAllocatedBytes(precise: true);
        Task<ControlDocument> read = ReadAndCompleteAsync(pipe.Reader, (name, declared, chunk, _) =>
        {
            Assert.Equal("blob", name);
            Assert.Equal(length, declared);
            Assert.True(chunk.Equals((ReadOnlyMemory<byte>)source.LastDestination));
            Assert.Equal(-1, chunk.Span.IndexOfAnyExcept(GeneratedBlobStream.Value));
            largestChunk = Math.Max(largestChunk, chunk.Length);
            received += chunk.Length;
            callbacks++;
            return ValueTask.CompletedTask;
        }, timeout.Token);
        Task write = WriteAndCompleteAsync(pipe.Writer, source, length, timeout.Token);
        await Task.WhenAll(read, write);
        using ControlDocument document = await read;
        long allocatedBytes = GC.GetTotalAllocatedBytes(precise: true) - start;

        output.WriteLine($"Streamed {length:N0} bytes in {callbacks:N0} callbacks. Largest chunk {largestChunk:N0} bytes. Managed allocations {allocatedBytes:N0} bytes.");
        Assert.Equal(length, received);
        Assert.Equal(0, source.Remaining);
        Assert.True(source.Disposed);
        Assert.InRange(largestChunk, 1, 16 * 1024);
        Assert.True(allocatedBytes < length / 4, $"Allocated {allocatedBytes:N0} bytes to stream {length:N0} bytes.");
    }

    private static async Task AssertRejectsControlAsync(byte[] json)
    {
        byte[] wire = [.. Header(3, 0, (ulong)json.Length), .. json, .. Terminator];
        await Assert.ThrowsAsync<InvalidDataException>(() => ReadBytesAsync(wire));

        var pipe = new Pipe();
        await Assert.ThrowsAsync<InvalidDataException>(() => OcsPipeCodec.WriteAsync(
            pipe.Writer, json, [], OcsFrameLimits.Default, CancellationToken.None).AsTask());
        await pipe.Writer.CompleteAsync();
        await pipe.Reader.CompleteAsync();
    }

    private static ValueTask IgnoreBlob(string name, int length, ReadOnlyMemory<byte> chunk, CancellationToken token) =>
        ValueTask.CompletedTask;

    private static async Task<ControlDocument> ReadBytesAsync(byte[] wire, OcsFrameLimits? limits = null, int maxJsonBytes = 256)
    {
        using var wireStream = new MemoryStream(wire);
        PipeReader reader = PipeReader.Create(wireStream);
        try
        {
            return await OcsPipeCodec.ReadAsync(reader, IgnoreBlob, limits ?? OcsFrameLimits.Default, maxJsonBytes, CancellationToken.None);
        }
        finally
        {
            await reader.CompleteAsync();
        }
    }

    private static async Task<ControlDocument> ReadAndCompleteAsync(PipeReader reader,
        Func<string, int, ReadOnlyMemory<byte>, CancellationToken, ValueTask> onChunk, CancellationToken token)
    {
        try
        {
            return await OcsPipeCodec.ReadAsync(reader, onChunk, OcsFrameLimits.Default, 256, token);
        }
        finally
        {
            await reader.CompleteAsync();
        }
    }

    private static async Task WriteAndCompleteAsync(PipeWriter writer, Stream source, int length, CancellationToken token)
    {
        try
        {
            await OcsPipeCodec.WriteAsync(writer, EmptyControl,
                [new OcsBlobSource("blob", length, _ => ValueTask.FromResult(source))], OcsFrameLimits.Default, token);
        }
        finally
        {
            await writer.CompleteAsync();
        }
    }

    private static byte[] Header(uint kind, uint nameLength, ulong payloadLength)
    {
        byte[] header = new byte[16];
        BinaryPrimitives.WriteUInt32BigEndian(header, kind);
        BinaryPrimitives.WriteUInt32BigEndian(header.AsSpan(4), nameLength);
        BinaryPrimitives.WriteUInt64BigEndian(header.AsSpan(8), payloadLength);
        return header;
    }

    private sealed class GeneratedBlobStream(int length, int maximumRead = int.MaxValue) : Stream
    {
        public const byte Value = 0xa7;
        public int Remaining { get; private set; } = length;
        public Memory<byte> LastDestination { get; private set; }
        public bool Disposed { get; private set; }
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(Math.Min(Remaining, maximumRead), buffer.Length);
            if (count > 0)
            {
                LastDestination = buffer[..count];
                LastDestination.Span.Fill(Value);
                Remaining -= count;
            }
            return ValueTask.FromResult(count);
        }

        protected override void Dispose(bool disposing)
        {
            Disposed = true;
            base.Dispose(disposing);
        }

        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override void Flush() => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
