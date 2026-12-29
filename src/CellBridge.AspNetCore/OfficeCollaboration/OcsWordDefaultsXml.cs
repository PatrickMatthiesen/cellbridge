using System.Globalization;
using System.Xml;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.AspNetCore;

internal static partial class OcsWordDefaultsXml
{
    private const int MaxPartBytes = 1024 * 1024;
    private const string Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string StrictWord = "http://purl.oclc.org/ooxml/wordprocessingml/main";
    private const string Drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private const string StrictDrawing = "http://purl.oclc.org/ooxml/drawingml/main";
    private const string Compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private const string WordCompatibility = "http://schemas.microsoft.com/office/word";
    private const string Word2010 = "http://schemas.microsoft.com/office/word/2010/wordml";

    internal static (OcsWordDefaults Defaults, uint DocumentId) Read(
        Stream? settings, Stream? styles, Stream? theme, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        try
        {
            var configuration = settings is null ? default : ReadSettings(settings, ct);
            var baseline = new OcsWordDefaults { CompatibilityMode = configuration.CompatibilityMode };
            if (styles is null)
                return (baseline, configuration.DocumentId);

            var properties = ReadStyles(styles, ct);
            if (properties.StandardContextualLigatures && (baseline.CompatibilityMode != 15 || configuration.OpenTypeDisabled))
                throw Invalid("standard contextual ligatures require Word 2013 compatibility with OpenType features");
            var size = properties.Size ?? baseline.HalfPoints;
            if (properties.ComplexSize is { } complex && complex != size)
                throw Invalid("complex-script font size differs from the Latin font size");

            return (baseline with
            {
                FontName = ResolveFont(properties, theme, baseline.FontName, ct),
                HalfPoints = size,
                SpaceBefore = properties.SpaceBefore ?? baseline.SpaceBefore,
                SpaceAfter = properties.SpaceAfter ?? baseline.SpaceAfter,
                Line = properties.Line ?? baseline.Line,
                KernHalfPoints = properties.Kern ?? baseline.KernHalfPoints,
                Language = properties.Language ?? baseline.Language
            }, configuration.DocumentId);
        }
        catch (XmlException ex)
        {
            throw new InvalidDataException("Malformed Word defaults XML.", ex);
        }
    }

    private static (int CompatibilityMode, bool OpenTypeDisabled, uint DocumentId) ReadSettings(Stream stream, CancellationToken ct)
    {
        using var part = new Part(stream, "settings", Word, StrictWord, ct);
        var mode = 0;
        uint documentId = 0;
        var compat = false;
        bool? openType = null;
        var inCompatibility = false;
        while (part.Next())
        {
            var xml = part.Reader;
            if (xml.Depth <= 1)
                inCompatibility = false;
            if (xml.NodeType != XmlNodeType.Element)
                continue;
            if (xml.LocalName is "documentProtection" or "writeProtection" or "trackRevisions" or "attachedTemplate" or "mailMerge")
                throw Invalid(xml.LocalName);

            if (xml.NamespaceURI == Word2010 && xml.LocalName == "docId")
            {
                if (xml.Depth != 1 || documentId != 0 || xml.GetAttribute("val", Word2010) is not { Length: 8 } value ||
                    !uint.TryParse(value, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out documentId) ||
                    documentId is 0 or > int.MaxValue)
                    throw Invalid("document ID");
                part.Leaf(advance: false);
                continue;
            }

            if (xml.Depth == 1 && part.Is("compat"))
            {
                if (compat)
                    throw Invalid("duplicate compatibility settings");
                compat = true;
                inCompatibility = !xml.IsEmptyElement;
                continue;
            }

            // These settings change text or page layout before any direct formatting applies.
            if (xml.Depth == 1 && xml.NamespaceURI == part.Namespace)
            {
                switch (xml.LocalName)
                {
                    case "defaultTabStop" when part.Number("val", 1, short.MaxValue) != 720:
                    case "characterSpacingControl" when part.Required("val") != "doNotCompress":
                        throw Invalid(xml.LocalName);
                    case "autoHyphenation" or "mirrorMargins" or "gutterAtTop" or "bookFoldPrinting" or
                         "bookFoldRevPrinting" or "evenAndOddHeaders" when part.Toggle("val", true):
                        throw Invalid(xml.LocalName);
                }
            }

            if (!part.Is("compatSetting") || part.Attribute("name") is not ("compatibilityMode" or "enableOpenTypeFeatures"))
                continue;
            if (!inCompatibility || xml.Depth != 2 || part.Attribute("uri") != WordCompatibility)
                throw Invalid("compatibility setting namespace or location");
            part.Attributes("name", "uri", "val");
            if (part.Attribute("name") == "compatibilityMode")
            {
                if (mode != 0)
                    throw Invalid("duplicate compatibility mode");
                mode = part.Number("val", 11, 15);
                if (mode == 13)
                    throw Invalid("compatibility mode");
            }
            else
            {
                if (openType is not null)
                    throw Invalid("duplicate OpenType compatibility setting");
                openType = part.Toggle("val", false, required: true);
            }
            part.Leaf(advance: false);
        }
        return (mode, openType == false, documentId);
    }

    private static InvalidDataException Invalid(string property) => new($"Invalid or unsupported Word defaults: {property}.");

    private sealed class Part : IDisposable
    {
        private readonly CancellationToken ct;
        internal XmlReader Reader { get; }
        internal string Namespace { get; }

        internal Part(Stream stream, string root, string transitional, string strict, CancellationToken ct)
        {
            this.ct = ct;
            Reader = XmlReader.Create(new LimitedInput(stream, ct), new XmlReaderSettings
            {
                CloseInput = false,
                DtdProcessing = DtdProcessing.Prohibit,
                IgnoreWhitespace = true,
                IgnoreComments = true,
                IgnoreProcessingInstructions = true,
                XmlResolver = null,
                MaxCharactersInDocument = MaxPartBytes,
                MaxCharactersFromEntities = MaxPartBytes
            });
            try
            {
                Next();
                if (Reader.NodeType == XmlNodeType.XmlDeclaration)
                    Next();
                Namespace = Reader.NamespaceURI;
                if ((Namespace != transitional && Namespace != strict) || !Is(root))
                    throw Invalid($"expected {root} root");
            }
            catch
            {
                Reader.Dispose();
                throw;
            }
        }

        public void Dispose() => Reader.Dispose();

        internal bool Next()
        {
            ct.ThrowIfCancellationRequested();
            var hasNode = Reader.Read();
            if (hasNode && Reader.Depth > 48)
                throw Invalid("XML depth");
            return hasNode;
        }

        internal bool Is(string name) =>
            Reader.NodeType == XmlNodeType.Element && Reader.NamespaceURI == Namespace && Reader.LocalName == name;

        internal void Children(Action child)
        {
            if (Reader.IsEmptyElement)
            {
                Next();
                return;
            }
            var depth = Reader.Depth;
            Next();
            while (Reader.NodeType == XmlNodeType.Element)
                child();
            if (Reader.NodeType != XmlNodeType.EndElement || Reader.Depth != depth)
                throw Invalid("element content");
            Next();
        }

        internal void Leaf(bool advance = true)
        {
            if (!Reader.IsEmptyElement)
            {
                var depth = Reader.Depth;
                if (!Next() || Reader.NodeType != XmlNodeType.EndElement || Reader.Depth != depth)
                    throw Invalid("leaf element content");
            }
            if (advance)
                Next();
        }

        internal void Skip()
        {
            if (!Reader.IsEmptyElement)
            {
                var depth = Reader.Depth;
                while (Next() && Reader.Depth > depth) { }
            }
            Next();
        }

        internal void Attributes(params string[] allowed) => Attributes(Namespace, false, allowed);

        internal void Attributes(string ns, bool allowIgnorable, ReadOnlySpan<string> allowed)
        {
            if (!Reader.MoveToFirstAttribute())
                return;
            do
            {
                ct.ThrowIfCancellationRequested();
                if (Reader.NamespaceURI == "http://www.w3.org/2000/xmlns/" ||
                    allowIgnorable && Reader.NamespaceURI == Compatibility && Reader.LocalName == "Ignorable")
                    continue;
                if (Reader.NamespaceURI != ns || !allowed.Contains(Reader.LocalName))
                    throw Invalid(Reader.Name);
            }
            while (Reader.MoveToNextAttribute());
            Reader.MoveToElement();
        }

        internal string? Attribute(string name) => Reader.GetAttribute(name, Namespace);
        internal string Required(string name) => Attribute(name) ?? throw Invalid($"missing {name} on {Reader.Name}");

        internal int Number(string name, int min, int max) => Number(Required(name), name, min, max);
        internal int? OptionalNumber(string name, int min, int max) =>
            Attribute(name) is { } value ? Number(value, name, min, max) : null;

        private static int Number(string value, string name, int min, int max) =>
            int.TryParse(value, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var number) &&
            number >= min && number <= max ? number : throw Invalid($"numeric value for {name}");

        internal bool Toggle(string name, bool fallback, bool required = false) => Attribute(name) switch
        {
            null when !required => fallback,
            "1" or "true" or "on" => true,
            "0" or "false" or "off" => false,
            _ => throw Invalid($"toggle value for {name}")
        };
    }

    private sealed class LimitedInput(Stream input, CancellationToken ct) : Stream
    {
        private int remaining = MaxPartBytes;
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));

        public override int Read(Span<byte> buffer)
        {
            ct.ThrowIfCancellationRequested();
            var read = input.Read(buffer[..Math.Min(buffer.Length, remaining + 1)]);
            remaining -= read;
            if (remaining < 0)
                throw Invalid("XML part exceeds 1 MiB");
            return read;
        }
    }
}
