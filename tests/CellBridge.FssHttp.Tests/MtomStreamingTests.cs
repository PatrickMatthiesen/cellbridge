using System.Buffers;
using System.IO.Pipelines;
using System.Text;
using System.Xml.Linq;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;

namespace CellBridge.FssHttp.Tests;

public sealed class MtomStreamingTests
{
    [Theory]
    [InlineData(CellStorageRequest.Soap11Namespace, "a<&>\"'b")]
    [InlineData(CellStorageRequest.Soap12Namespace, "plain ASCII")]
    [InlineData(CellStorageRequest.Soap12Namespace, "a\r\nb\tc")]
    [InlineData(CellStorageRequest.Soap11Namespace, "ü😀")]
    public void GeneratedEnvelopesMatchNormalizedWireBytes(string soapNamespace, string value)
    {
        var response = new CellStorageResponse
        {
            SoapNamespace = soapNamespace, WebUrl = value, VersionErrorMessage = value,
            Responses = { new() { ErrorCode = "Failure", ErrorMessage = value, SubResponses =
            {
                new() { SubResponseDataAttributes = { ["Lock_Type-1"] = value }, SubResponseDataBase64 = [1] },
                new() { SubResponseDataBase64 = [] },
                new() { EmitEmptySubResponseData = true },
            } } },
        };
        var message = response.PrepareMtomMessage();
        var parts = MtomMessageParser.ParseViews(message.ToArray(), message.ContentType);
        var xml = Encoding.UTF8.GetString(parts[0].ContentMemory.Span);
        Assert.Equal(MtomEnvelopeXml.Normalize(xml), xml);
        Assert.Equal(value.Replace("\r\n", " ").Replace('\t', ' '),
            (string?)XDocument.Parse(xml).Descendants().Attributes("Lock_Type-1").Single());
    }

    [Theory]
    [InlineData("bad name", "ok")]
    [InlineData("missing:prefix", "ok")]
    [InlineData("Name", "bad\u0001value")]
    [InlineData("xmlns", "http://www.w3.org/2000/xmlns/")]
    public void InvalidAttributesStillFailBeforeWriting(string name, string value)
    {
        var response = new CellStorageResponse { Responses = { new() { SubResponses =
            { new() { SubResponseDataAttributes = { [name] = value } } } } } };
        Assert.Throws<System.Xml.XmlException>(() => response.PrepareMtomMessage());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MalformedRawXmlFailsDuringPreparation(bool nestedResponse)
    {
        var sub = nestedResponse ? new FssHttpSubResponse { SubResponseXml = "<broken>" }
            : new FssHttpSubResponse { SubResponseDataXml = "<broken>" };
        var response = new CellStorageResponse { Responses = { new() { SubResponses = { sub } } } };
        Assert.Throws<System.Xml.XmlException>(() => response.PrepareMtomMessage());
    }

    [Fact]
    public void XmlNormalizationPreservesExplicitFragmentNamespacesAndContent()
    {
        var response = new CellStorageResponse { Responses = { new() { SubResponses =
        {
            new() { SubResponseDataXml = "<m:value xmlns:m='urn:metadata'>a &amp; b</m:value>" },
            new() { SubResponseXml = "<r:Results xmlns:r='urn:results'><r:Result>value</r:Result></r:Results>" },
        } } } };
        var message = response.PrepareMtomMessage();
        var part = Assert.Single(MtomMessageParser.Parse(message.ToArray(), message.ContentType));
        var xml = XDocument.Parse(Encoding.UTF8.GetString(part.Content));
        Assert.Equal("a & b", Assert.Single(xml.Descendants(XName.Get("value", "urn:metadata"))).Value);
        Assert.Equal("value", Assert.Single(xml.Descendants(XName.Get("Result", "urn:results"))).Value);
    }

    [Theory]
    [InlineData("<a:x xmlns:a='u' xmlns:b='u' a:attr='&quot;&#9;&#10;&#13;'/>")]
    [InlineData("<a:x xmlns:a='u' xmlns='u'><a:y xmlns:a='other'/><a:y a:attr='1'/></a:x>")]
    [InlineData("<a:x xmlns:a='u'><a:y xmlns='u' xmlns:b='u'><x xmlns=''/></a:y><a:y></a:y></a:x>")]
    [InlineData("<x xml:space='preserve'> &#13;&#10; &#xD;<!--c--><![CDATA[<x>]]><?p value?>&lt;&amp;&gt;</x>")]
    [InlineData("<x xmlns:xml='http://www.w3.org/XML/1998/namespace' xml:lang='en' />")]
    public void XmlNormalizationMatchesLegacyWireFormat(string fragment)
    {
        var envelope = "<root xmlns='outer'>" + fragment + "</root>";
        var expected = XDocument.Parse(envelope, LoadOptions.PreserveWhitespace).ToString(SaveOptions.DisableFormatting);

        Assert.Equal(expected, MtomEnvelopeXml.Normalize(envelope));
    }

    [Theory]
    [InlineData(CellStorageRequest.Soap11Namespace, "text/xml")]
    [InlineData(CellStorageRequest.Soap12Namespace, "application/soap+xml")]
    public async Task PreparedMessagePreservesXmlPrecedenceAttributesAndMultipleAttachments(
        string soapNamespace, string soapMediaType)
    {
        var response = new CellStorageResponse
        {
            SoapNamespace = soapNamespace, WebUrl = "https://example.test/a?b=1&c=2",
            Responses = { new() { Url = "https://example.test/a%20b.docx", SubResponses =
            {
                new() { SubResponseDataBase64 = [0, 1, 255], SubResponseDataAttributes = { ["Test"] = "<&\"" } },
                new() { SubResponseDataBase64 = [42] },
                new() { SubResponseDataBase64 = [] },
                new() { SubResponseDataXml = "AQID", SubResponseDataBase64 = [99] },
                new() { SubResponseXml = "<Results><Result>value</Result></Results>", SubResponseDataBase64 = [99] },
            } } },
        };
        var message = response.PrepareMtomMessage();
        Assert.Contains($"start-info=\"{soapMediaType}\"", message.ContentType);
        var expected = message.ToArray();
        response.Responses.Clear();
        using var stream = new NonSeekableDestination();
        await message.WriteToAsync(stream);
        Assert.Equal(expected, stream.Bytes);
        Assert.Equal(expected.LongLength, message.ContentLength);
        Assert.True(stream.CanWrite);
        var parts = MtomMessageParser.Parse(expected, message.ContentType);
        Assert.Equal(3, parts.Count);
        Assert.Contains($"type=\"{soapMediaType}\"", parts[0].ContentType);
        Assert.Equal(new byte[] { 0, 1, 255 }, parts[1].Content);
        Assert.Equal(new byte[] { 42 }, parts[2].Content);
        var xml = XDocument.Parse(Encoding.UTF8.GetString(parts[0].Content));
        XNamespace protocol = CellStorageRequest.Namespace;
        XNamespace soap = soapNamespace;
        XNamespace xop = "http://www.w3.org/2004/08/xop/include";
        var bodyElements = xml.Root!.Element(soap + "Body")!.Elements().ToArray();
        Assert.Equal(new[] { protocol + "ResponseVersion", protocol + "ResponseCollection" },
            bodyElements.Select(element => element.Name));
        Assert.DoesNotContain(xml.Descendants(), element => element.Name.LocalName == "ExecuteCellStorageResponse");
        var data = xml.Descendants(protocol + "SubResponseData").ToArray();
        Assert.Equal("<&\"", (string?)data[0].Attribute("Test"));
        Assert.Equal("cid:" + parts[1].ContentId!.Trim('<', '>'), (string?)data[0].Element(xop + "Include")!.Attribute("href"));
        Assert.Equal("cid:" + parts[2].ContentId!.Trim('<', '>'), (string?)data[1].Element(xop + "Include")!.Attribute("href"));
        Assert.Equal(2, xml.Descendants(xop + "Include").Count());
        Assert.Empty(data[2].Elements());
        Assert.Equal("", data[2].Value);
        Assert.Equal("AQID", data[3].Value);
        Assert.Single(xml.Descendants(), e => e.Name.LocalName == "Results");
    }

    [Fact]
    public async Task HttpWritesCoalesceFramingAndObserveBackpressureAtTheBlockLimit()
    {
        var pipe = new Pipe(new PipeOptions(pauseWriterThreshold: 1, resumeWriterThreshold: 1));
        using var output = new MtomPipeStream(pipe.Writer);
        using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        var payload = new byte[MtomPipeStream.FlushBytes + 29];
        new Random(7).NextBytes(payload);
        for (int i = 0; i < 30; i++) await output.WriteAsync(payload.AsMemory(i, 1), deadline.Token);
        Assert.False(pipe.Reader.TryRead(out _));

        var write = output.WriteAsync(payload.AsMemory(30), deadline.Token).AsTask();
        var block = await pipe.Reader.ReadAsync(deadline.Token);
        Assert.False(write.IsCompleted);
        Assert.True(payload.AsSpan(0, MtomPipeStream.FlushBytes).SequenceEqual(block.Buffer.ToArray()));
        // The small framing writes can share one segment. The payload should
        // fit in at most one more, even when the first segment is nearly full.
        int segments = 0;
        foreach (var segment in block.Buffer)
            if (!segment.IsEmpty) segments++;
        Assert.InRange(segments, 1, 2);
        pipe.Reader.AdvanceTo(block.Buffer.End);
        await write;

        var flush = output.FlushAsync(deadline.Token);
        var tail = await pipe.Reader.ReadAsync(deadline.Token);
        Assert.True(payload.AsSpan(MtomPipeStream.FlushBytes).SequenceEqual(tail.Buffer.ToArray()));
        pipe.Reader.AdvanceTo(tail.Buffer.End);
        await flush;
        await pipe.Writer.CompleteAsync();
        await pipe.Reader.CompleteAsync();
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task HttpWritesStopOnCancellationOrReaderCompletion(bool cancel)
    {
        var pipe = new Pipe(new PipeOptions(pauseWriterThreshold: 1, resumeWriterThreshold: 1));
        using var output = new MtomPipeStream(pipe.Writer);
        using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        var write = output.WriteAsync(new byte[MtomPipeStream.FlushBytes + 1], deadline.Token).AsTask();
        Assert.False(write.IsCompleted);
        if (cancel)
        {
            pipe.Writer.CancelPendingFlush();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => write);
            await pipe.Reader.CompleteAsync();
        }
        else
        {
            await pipe.Reader.CompleteAsync();
            await Assert.ThrowsAsync<IOException>(() => write);
        }
        await pipe.Writer.CompleteAsync();
    }

    [Fact]
    public async Task CancellationBeforeWritingLeavesDestinationUntouched()
    {
        var message = new CellStorageResponse().PrepareMtomMessage();
        using var destination = new MemoryStream();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            message.WriteToAsync(destination, new CancellationToken(true)).AsTask());
        Assert.Equal(0, destination.Length);
    }

    [Fact]
    public void PreparingLargeAttachmentDoesNotAllocateAnotherPayloadOrBase64Representation()
    {
        var response = new CellStorageResponse { Responses = { new() { SubResponses =
            { new() { SubResponseDataBase64 = new byte[4 * 1024 * 1024] } } } } };
        response.PrepareMtomMessage();
        long before = GC.GetAllocatedBytesForCurrentThread();
        var message = response.PrepareMtomMessage();
        Assert.InRange(GC.GetAllocatedBytesForCurrentThread() - before, 0, 65536);
        Assert.True(message.ContentLength > 4 * 1024 * 1024);
    }

    [Fact]
    public async Task TypedResponseWritesBorrowedElementBuffersAsOneAttachment()
    {
        var first = StorageManifestBuilder.BuildObjectDataBlobDataElement(new(1, Guid.NewGuid()), SerialNumber.Null,
            new byte[4 * 1024 * 1024]);
        var second = StorageManifestBuilder.BuildObjectDataBlobDataElement(new(2, Guid.NewGuid()), SerialNumber.Null,
            new byte[256 * 1024]);
        var binary = new FsshttpbResponse { DataElementPackage = new() { DataElements = { first, second } } };
        var cell = new FssHttpSubResponse();
        var response = new CellStorageResponse { Responses = { new() { SubResponses = { cell } } } };
        cell.SetBinaryResponse(binary);
        response.PrepareMtomMessage();
        long before = GC.GetAllocatedBytesForCurrentThread();
        cell.SetBinaryResponse(binary);
        var message = response.PrepareMtomMessage();
        Assert.InRange(GC.GetAllocatedBytesForCurrentThread() - before, 0, 65536);
        Assert.Equal(2, message.PartCount);
        var wire = binary.ToByteArray(FsshttpbSerializationProfile.SharePoint13_11);
        cell.SubResponseDataBase64 = [123];
        Assert.Null(cell.BinaryResponse);
        binary.DataElementPackage.DataElements.Clear();

        using var destination = new NonSeekableDestination();
        await message.WriteToAsync(destination);
        Assert.Contains((ReadOnlyMemory<byte>)first.Data!, destination.Writes);
        Assert.Contains((ReadOnlyMemory<byte>)second.Data!, destination.Writes);
        var parts = MtomMessageParser.ParseViews(destination.Bytes, message.ContentType);
        Assert.Equal(2, parts.Count);
        Assert.True(parts[1].ContentMemory.Span.SequenceEqual(wire));
        Assert.Equal(message.ContentLength, destination.Writes.Sum(b => (long)b.Length));
    }

    private sealed class NonSeekableDestination : Stream
    {
        private readonly MemoryStream _inner = new();
        public List<ReadOnlyMemory<byte>> Writes { get; } = [];
        public byte[] Bytes => _inner.ToArray();
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Write(byte[] buffer, int offset, int count) => _inner.Write(buffer, offset, count);
        public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default)
        {
            Writes.Add(buffer);
            return _inner.WriteAsync(buffer, cancellationToken);
        }
        public override void Flush() => _inner.Flush();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) { if (disposing) _inner.Dispose(); base.Dispose(disposing); }
    }
}
