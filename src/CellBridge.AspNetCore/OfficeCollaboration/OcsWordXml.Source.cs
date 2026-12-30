using System.Text;
using System.Xml;

namespace CellBridge.AspNetCore;

internal sealed partial class OcsWordXml
{
    // Keep lexical XML in fixed pages so a changed document can reuse untouched ranges.
    private sealed class Source : TextReader
    {
        private const int PageSize = 4096;
        private StreamReader? input;
        private readonly List<char[]> pages = [];
        private int line = 1;
        private int lineStart;

        internal Source(Stream stream, CancellationToken ct)
        {
            var bytes = new LimitedStream(stream, ct);
            var signature = new byte[4];
            var count = bytes.ReadAtLeast(signature, signature.Length, false);
            var prefix = signature.AsSpan(0, count);
            Encoding encoding = prefix switch
            {
                [0x00, 0x00, 0xFE, 0xFF] or [0x00, 0x00, 0x00, 0x3C] => new UTF32Encoding(true, true, true),
                [0xFF, 0xFE, 0x00, 0x00] or [0x3C, 0x00, 0x00, 0x00] => new UTF32Encoding(false, true, true),
                [0xFE, 0xFF, ..] or [0x00, 0x3C, ..] => new UnicodeEncoding(true, true, true),
                [0xFF, 0xFE, ..] or [0x3C, 0x00, ..] => new UnicodeEncoding(false, true, true),
                _ => new UTF8Encoding(true, true)
            };
            bytes.ReplayPrefix(signature.AsMemory(0, count));
            input = new StreamReader(bytes, encoding, detectEncodingFromByteOrderMarks: false);
        }

        internal int Length { get; private set; }

        internal void CheckEncoding(string? declared)
        {
            var actual = Input.CurrentEncoding;
            if (declared is null || string.Equals(actual.WebName, declared, StringComparison.OrdinalIgnoreCase))
                return;
            if (actual is UnicodeEncoding && declared.Equals("utf-16", StringComparison.OrdinalIgnoreCase) ||
                actual is UTF32Encoding && declared.Equals("utf-32", StringComparison.OrdinalIgnoreCase))
                return;
            throw Invalid("XML encoding declaration");
        }

        private StreamReader Input => input ?? throw new ObjectDisposedException(nameof(Source));

        public override int Read(char[] buffer, int index, int count) => Read(buffer.AsSpan(index, count));

        public override int Read(Span<char> buffer)
        {
            var read = Input.Read(buffer);
            var received = buffer[..read];
            while (!received.IsEmpty)
            {
                var inPage = Length % PageSize;
                if (inPage == 0)
                    pages.Add(new char[PageSize]);
                var length = Math.Min(received.Length, PageSize - inPage);
                received[..length].CopyTo(pages[^1].AsSpan(inPage));
                received = received[length..];
                Length += length;
            }
            return read;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                input?.Dispose();
                input = null;
            }
            base.Dispose(disposing);
        }

        internal int TagStart(XmlReader reader)
        {
            var location = (IXmlLineInfo)reader;
            while (line < location.LineNumber)
            {
                var character = At(lineStart++);
                if (character == '\r' && lineStart < Length && At(lineStart) == '\n')
                    lineStart++;
                if (character is '\n' or '\r')
                    line++;
            }

            // XmlReader reports the name, after '<' or '</'.
            return lineStart + location.LinePosition - (reader.NodeType == XmlNodeType.EndElement ? 3 : 2);
        }

        internal int TagEnd(int start)
        {
            char quote = '\0';
            for (var index = start; index < Length; index++)
            {
                char character = At(index);
                if (quote != '\0')
                {
                    if (character == quote)
                        quote = '\0';
                }
                else if (character is '"' or '\'')
                    quote = character;
                else if (character == '>')
                    return index + 1;
            }
            throw Invalid("incomplete tag");
        }

        private char At(int index)
        {
            if ((uint)index >= (uint)Length)
                throw Invalid("XML source position");
            return pages[index / PageSize][index % PageSize];
        }

        internal void Copy(Range range, XmlWriter xml, CancellationToken ct)
        {
            char[]? pair = null;
            for (var position = range.Start; position < range.End;)
            {
                ct.ThrowIfCancellationRequested();
                var inPage = position % PageSize;
                var count = Math.Min(range.End - position, PageSize - inPage);
                var page = pages[position / PageSize];
                if (position + count < range.End && char.IsHighSurrogate(page[inPage + count - 1]))
                {
                    if (count > 1)
                        xml.WriteRaw(page, inPage, count - 1);
                    pair ??= new char[2];
                    pair[0] = page[inPage + count - 1];
                    pair[1] = At(position + count);
                    xml.WriteRaw(pair, 0, pair.Length);
                    position++;
                }
                else
                    xml.WriteRaw(page, inPage, count);
                position += count;
            }
        }
    }

    private sealed class LimitedStream(Stream inner, CancellationToken ct) : Stream
    {
        private int bytes;
        private ReadOnlyMemory<byte> replay;

        internal void ReplayPrefix(ReadOnlyMemory<byte> prefix) => replay = prefix;

        public override bool CanRead => inner.CanRead;
        public override bool CanWrite => inner.CanWrite;
        public override bool CanSeek => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Flush() => inner.Flush();

        public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));

        public override int Read(Span<byte> buffer)
        {
            ct.ThrowIfCancellationRequested();
            if (!replay.IsEmpty)
            {
                var count = Math.Min(buffer.Length, replay.Length);
                replay.Span[..count].CopyTo(buffer);
                replay = replay[count..];
                return count;
            }
            var read = inner.Read(buffer[..Math.Min(buffer.Length, XmlLimit - bytes + 1)]);
            Count(read);
            return read;
        }

        public override void Write(byte[] buffer, int offset, int count) => Write(buffer.AsSpan(offset, count));

        public override void Write(ReadOnlySpan<byte> buffer)
        {
            ct.ThrowIfCancellationRequested();
            Count(buffer.Length);
            inner.Write(buffer);
        }

        private void Count(int count)
        {
            if (count > XmlLimit - bytes)
                throw Invalid("XML exceeds 1 MiB");
            bytes += count;
        }
    }
}
