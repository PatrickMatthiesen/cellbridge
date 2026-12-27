using System.Text;

namespace CellBridge.FssHttp;

/// <summary>A prepared MTOM message. Referenced binary buffers must remain unchanged during use.</summary>
public sealed class MtomResponseMessage
{
    private readonly Part[] _parts;
    public string ContentType { get; }
    public long ContentLength { get; }
    /// <summary>The root part and all binary attachments.</summary>
    public int PartCount { get; }
    /// <summary>The largest part header, excluding the blank line before its body.</summary>
    public int MaxPartHeaderBytes { get; }

    private MtomResponseMessage(string contentType, List<Part> parts,
        int partCount, int maxPartHeaderBytes)
    {
        ContentType = contentType;
        PartCount = partCount;
        MaxPartHeaderBytes = maxPartHeaderBytes;
        _parts = parts.ToArray();
        foreach (var part in _parts)
            ContentLength = checked(ContentLength + part.Length);
    }

    internal sealed class Part
    {
        internal IReadOnlyList<ReadOnlyMemory<byte>>? Segments { get; }
        internal long Length { get; }
        private readonly Func<Stream, CancellationToken, ValueTask>? _write;

        internal Part(IReadOnlyList<ReadOnlyMemory<byte>> segments)
        {
            Segments = segments;
            Length = segments.Sum(segment => (long)segment.Length);
        }

        internal Part(long length, Func<Stream, CancellationToken, ValueTask> write)
        {
            Length = length;
            _write = write;
        }

        internal async ValueTask WriteToAsync(Stream destination, CancellationToken cancellationToken)
        {
            if (_write is not null)
                await _write(destination, cancellationToken);
            else
                foreach (var segment in Segments!)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    await destination.WriteAsync(segment, cancellationToken);
                }
        }
    }

    internal static string ContentId(int index) => $"http://tempuri.org/{index}";

    internal static MtomResponseMessage Create(string soapXml, string soapNamespace,
        IReadOnlyList<ReadOnlyMemory<byte>> binaryParts) =>
        Create(soapXml, soapNamespace, binaryParts.Select(static part => new Part([part])).ToArray());

    internal static MtomResponseMessage Create(string soapXml, string soapNamespace, IReadOnlyList<Part> binaryParts)
    {
        var boundary = "urn:uuid:" + Guid.NewGuid().ToString().ToUpperInvariant();
        var rootContentId = ContentId(0);
        var soapMediaType = soapNamespace == CellStorageRequest.Soap12Namespace ? "application/soap+xml" : "text/xml";
        var parts = new List<Part>();
        int maxPartHeaderBytes = 0;

        // Keep the WCF/SharePoint preamble and root headers accepted by Word.
        AddHeader($"\r\n--{boundary}\r\n",
            $"Content-ID: <{rootContentId}>\r\nContent-Transfer-Encoding: 8bit\r\nContent-Type: application/xop+xml;charset=utf-8;type=\"{soapMediaType}\"");
        parts.Add(new([Encoding.UTF8.GetBytes(soapXml)]));
        AddAscii("\r\n");

        for (int i = 0; i < binaryParts.Count; i++)
        {
            AddHeader($"--{boundary}\r\n",
                $"Content-ID: <{ContentId(i + 1)}>\r\nContent-Transfer-Encoding: binary\r\nContent-Type: application/octet-stream");
            parts.Add(binaryParts[i]);
            AddAscii("\r\n");
        }

        AddAscii($"--{boundary}--\r\n");
        return new MtomResponseMessage(
            $"multipart/related; type=\"application/xop+xml\"; boundary=\"{boundary}\"; start=\"<{rootContentId}>\"; start-info=\"{soapMediaType}\"",
            parts, binaryParts.Count + 1, maxPartHeaderBytes);

        void AddAscii(string value) => parts.Add(new([Encoding.ASCII.GetBytes(value)]));
        void AddHeader(string prefix, string value)
        {
            maxPartHeaderBytes = Math.Max(maxPartHeaderBytes, Encoding.ASCII.GetByteCount(value));
            AddAscii(prefix + value + "\r\n\r\n");
        }
    }

    /// <summary>Returns an independent copy of the complete message.</summary>
    public byte[] ToArray()
    {
        if (ContentLength > Array.MaxLength)
            throw new InvalidOperationException("The MTOM message exceeds the byte-array limit; use streaming output.");
        if (Array.Exists(_parts, static part => part.Segments is null))
            throw new InvalidOperationException("This MTOM message requires streaming output.");
        var bytes = GC.AllocateUninitializedArray<byte>((int)ContentLength);
        int position = 0;
        foreach (var part in _parts)
        foreach (var segment in part.Segments!)
        {
            segment.Span.CopyTo(bytes.AsSpan(position));
            position += segment.Length;
        }
        return bytes;
    }

    /// <summary>Writes at the destination's current position and leaves it open.</summary>
    public async ValueTask WriteToAsync(Stream destination, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("The destination must be writable.", nameof(destination));
        cancellationToken.ThrowIfCancellationRequested();
        foreach (var part in _parts)
        {
            cancellationToken.ThrowIfCancellationRequested();
            await part.WriteToAsync(destination, cancellationToken);
        }
    }
}
