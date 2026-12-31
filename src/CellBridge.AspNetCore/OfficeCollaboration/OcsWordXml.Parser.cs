using System.Globalization;
using System.Text;
using System.Xml;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.AspNetCore;

internal sealed partial class OcsWordXml
{
    private sealed partial class Parser(Source source, XmlReader reader, CancellationToken ct)
    {
        private readonly HashSet<uint> paragraphIds = [];
        private readonly List<Run> contents = [];
        private readonly char[] textBuffer = new char[1024];
        private readonly StringBuilder text = new();
        private string word = "";
        private int characters;
        private int runs;

        internal OcsWordXml ReadDocument()
        {
            Next();
            string? standalone = null;
            var declarationEnd = 0;
            if (reader.NodeType == XmlNodeType.XmlDeclaration)
            {
                source.CheckEncoding(reader.GetAttribute("encoding"));
                standalone = reader.GetAttribute("standalone");
                declarationEnd = source.TagEnd(0);
                Next();
            }

            word = reader.NamespaceURI;
            if (word is not (Transitional or Strict))
                throw Invalid("WordprocessingML namespace");
            Require("document");
            CheckAttributes(extension: AttributeSet.Document);
            if (reader.IsEmptyElement)
                throw Invalid("missing body");
            Next();
            Require("body");
            CheckAttributes();
            if (reader.IsEmptyElement)
                throw Invalid("empty body");
            var bodyPrefixes = ReadPrefixes();
            var contentStart = source.TagEnd(source.TagStart(reader));
            Next();

            var paragraphs = new List<Paragraph>();
            var contentEnd = contentStart;
            while (Is("p"))
            {
                if (paragraphs.Count == OcsWordDocument.MaxParagraphs)
                    throw Invalid("paragraph count");
                var paragraph = ReadParagraph(contentEnd);
                contentEnd = paragraph.Element.End;
                paragraphs.Add(paragraph);
            }
            if (paragraphs.Count == 0)
                throw Invalid("missing paragraphs");
            OcsWordSection section = new();
            SectionMarkup? sectionMarkup = null;
            if (Is("sectPr"))
                (section, sectionMarkup) = ReadSection(section);
            RequireEnd("body");
            var bodyEnd = source.TagStart(reader);
            End("body");
            End("document");
            if (!reader.EOF)
                throw Invalid("trailing XML");
            return new(source, word, paragraphs.ToArray(), declarationEnd, contentStart, contentEnd, bodyEnd, standalone,
                section, sectionMarkup, bodyPrefixes, paragraphIds);
        }

        private Paragraph ReadParagraph(int leadingStart)
        {
            if (++characters > OcsWordDocument.MaxCharacters)
                throw Invalid("text length including paragraph marks");
            var start = source.TagStart(reader);
            var contentStart = source.TagEnd(start);
            var empty = reader.IsEmptyElement;
            var prefixes = ReadPrefixes();
            CheckAttributes("rsidR rsidRPr rsidRDefault rsidP", AttributeSet.Paragraph);
            var id = ReadWordId("paraId");
            if (id != 0 && !paragraphIds.Add(id))
                throw Invalid("duplicate paragraph ID");
            var textId = ReadWordId("textId");
            var attributes = ReadAttributes();
            Next();
            var properties = default(Properties);
            var alignment = OcsWordAlignment.Left;
            var mark = default(OcsWordStyle);
            contents.Clear();
            if (!empty)
            {
                if (Is("pPr"))
                    (properties, alignment, mark) = ReadParagraphProperties();
                while (Is("r"))
                {
                    if (ReadRun() is { } run)
                        contents.Add(run);
                }
            }

            var contentEnd = contentStart;
            var end = contentStart;
            if (!empty)
            {
                RequireEnd("p");
                contentEnd = source.TagStart(reader);
                end = End("p");
            }
            var paragraphRuns = contents.ToArray();
            var model = new OcsWordParagraph(Array.ConvertAll(paragraphRuns, static run => run.Model), mark, alignment)
                { ParagraphId = id, TextId = textId };
            return new(model, leadingStart, new(start, end), new(contentStart, contentEnd),
                prefixes, attributes, properties, paragraphRuns);
        }

        private uint ReadWordId(string name)
        {
            if (reader.GetAttribute(name, Word2010) is not { } id)
                return 0;
            var value = ParseHex(id, 8, name);
            return value is > 0 and <= MaxWordId ? value : throw Invalid(name);
        }

        private Prefixes ReadPrefixes() => new(reader.Prefix, PrefixFor(Word2010, "w14"), PrefixFor(Compatibility, "mc"));

        private string PrefixFor(string ns, string preferred)
        {
            if (reader is IXmlNamespaceResolver resolver && resolver.LookupPrefix(ns) is { Length: > 0 } existing)
                return existing;
            var prefix = preferred;
            for (var suffix = 1; reader.LookupNamespace(prefix) is { } bound && bound != ns; suffix++)
                prefix = preferred + suffix.ToString(CultureInfo.InvariantCulture);
            return prefix;
        }

        private (Properties, OcsWordAlignment, OcsWordStyle) ReadParagraphProperties()
        {
            CheckAttributes();
            var start = source.TagStart(reader);
            var empty = reader.IsEmptyElement;
            var prefix = reader.Prefix;
            var attributes = ReadAttributes();
            Next();
            var style = default(Range);
            var alignmentRange = default(Range);
            var markRange = default(Range);
            var alignment = OcsWordAlignment.Left;
            var mark = default(OcsWordStyle);
            if (!empty)
            {
                if (Is("pStyle"))
                {
                    if (Value() != "Normal")
                        throw Invalid("paragraph style");
                    style = Leaf("val");
                }
                if (Is("jc"))
                {
                    alignment = Value() switch
                    {
                        "left" or "start" => OcsWordAlignment.Left,
                        "center" => OcsWordAlignment.Center,
                        "right" or "end" => OcsWordAlignment.Right,
                        "both" => OcsWordAlignment.Justify,
                        _ => throw Invalid("paragraph alignment")
                    };
                    alignmentRange = Leaf("val");
                }
                if (Is("rPr"))
                    (mark, markRange) = ReadStyle();
            }
            var end = empty ? source.TagEnd(start) : End("pPr");
            return (new(new(start, end), style, alignmentRange, markRange, prefix, attributes), alignment, mark);
        }

        private Run? ReadRun()
        {
            if (++runs > OcsWordDocument.MaxRuns)
                throw Invalid("run count");
            CheckAttributes("rsidR rsidRPr");
            var start = source.TagStart(reader);
            var empty = reader.IsEmptyElement;
            var prefix = reader.Prefix;
            var attributes = ReadAttributes();
            Next();
            if (empty)
                return null;

            var style = default(OcsWordStyle);
            var properties = default(Range);
            if (Is("rPr"))
                (style, properties) = ReadStyle();
            text.Clear();
            while (reader.NodeType == XmlNodeType.Element)
            {
                if (Is("t"))
                    ReadText();
                else if (Is("tab") || Is("cr"))
                {
                    AppendControl(Is("tab") ? '\t' : '\v');
                    Leaf();
                }
                else if (Is("br"))
                {
                    if (reader.GetAttribute("type", word) is not (null or "textWrapping") ||
                        reader.GetAttribute("clear", word) is not (null or "none"))
                        throw Invalid("line break type");
                    AppendControl('\v');
                    Leaf("type clear");
                }
                else
                    throw Invalid(reader.Name);
            }
            var end = End("r");
            return text.Length == 0 ? null : new(new(text.ToString(), style), new(start, end), properties, prefix, attributes);
        }

        private void ReadText()
        {
            CheckAttributes(extension: AttributeSet.Text);
            if (reader.IsEmptyElement)
            {
                Next();
                return;
            }

            var preserveSpace = reader.GetAttribute("space", Xml) == "preserve";
            var trimLeading = !preserveSpace;
            var pendingSpaces = 0;
            ReadNode();
            while (reader.NodeType is XmlNodeType.Text or XmlNodeType.CDATA or XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace)
            {
                for (int count; (count = reader.ReadValueChunk(textBuffer, 0, textBuffer.Length)) != 0;)
                {
                    ct.ThrowIfCancellationRequested();
                    var chunk = textBuffer.AsSpan(0, count);
                    if (chunk.IndexOfAny('\r', '\n', '\t') >= 0)
                        throw Invalid("control character inside w:t");
                    if (trimLeading)
                    {
                        chunk = chunk.TrimStart(' ');
                        if (chunk.IsEmpty)
                            continue;
                        trimLeading = false;
                    }
                    var content = preserveSpace ? chunk : chunk.TrimEnd(' ');
                    if (content.IsEmpty)
                    {
                        pendingSpaces += chunk.Length;
                        continue;
                    }

                    CountText(pendingSpaces + content.Length);
                    text.Append(' ', pendingSpaces);
                    text.Append(content);
                    pendingSpaces = chunk.Length - content.Length;
                }
                ReadNode();
            }
            End("t", findRange: false);
        }

        private void AppendControl(char character)
        {
            CountText(1);
            text.Append(character);
        }

        private void CountText(int count)
        {
            if (count > OcsWordDocument.MaxRunCharacters - text.Length ||
                count > OcsWordDocument.MaxCharacters - characters)
                throw Invalid("text length");
            characters += count;
        }

        private (OcsWordStyle, Range) ReadStyle()
        {
            CheckAttributes();
            var start = source.TagStart(reader);
            var empty = reader.IsEmptyElement;
            Next();
            var style = default(OcsWordStyle);
            bool? complexBold = null;
            bool? complexItalic = null;
            int? complexSize = null;
            const int fontProperty = 512;
            var seen = 0;
            while (!empty && reader.NodeType == XmlNodeType.Element && reader.NamespaceURI == word)
            {
                var property = reader.LocalName switch
                {
                    "b" => 1,
                    "i" => 2,
                    "strike" => 4,
                    "color" => 8,
                    "sz" => 16,
                    "u" => 32,
                    "bCs" => 64,
                    "iCs" => 128,
                    "szCs" => 256,
                    "rFonts" => fontProperty,
                    _ => throw Invalid(reader.Name)
                };
                if ((seen & property) != 0)
                    throw Invalid("duplicate run property");
                seen |= property;
                if (property == fontProperty)
                {
                    style = NormalizeFonts(style with { Fonts = ReadFonts() });
                    continue;
                }
                style = property switch
                {
                    1 => style with { Bold = Toggle() },
                    2 => style with { Italic = Toggle() },
                    4 => style with { Strike = Toggle() },
                    8 => style with { ColorRgb = ParseHex(Value(), 6, "RGB color") },
                    16 => style with { HalfPoints = HalfPoints() },
                    32 => style with { Underline = Value() switch
                    {
                        "single" => true,
                        "none" => false,
                        _ => throw Invalid("underline style")
                    } },
                    _ => style
                };
                if (property == 64)
                    complexBold = Toggle();
                if (property == 128)
                    complexItalic = Toggle();
                if (property == 256)
                    complexSize = HalfPoints();
                Leaf("val");
            }
            if (complexBold is { } bold && bold != style.Bold ||
                complexItalic is { } italic && italic != style.Italic ||
                complexSize is { } size && size != style.HalfPoints)
                throw Invalid("complex-script run formatting differs from regular formatting");
            var end = empty ? source.TagEnd(start) : End("rPr");
            return (style, new(start, end));
        }

        private bool Toggle() => reader.GetAttribute("val", word) switch
        {
            null or "true" or "1" or "on" => true,
            "false" or "0" or "off" => false,
            _ => throw Invalid("boolean run property")
        };

        private int HalfPoints() =>
            int.TryParse(Value(), NumberStyles.None, CultureInfo.InvariantCulture, out var value) && value is >= 2 and <= 1638
                ? value : throw Invalid("font size");

        private string Value() => reader.GetAttribute("val", word) ?? throw Invalid($"missing value for {reader.Name}");

        private Range Leaf(string attributes = "")
        {
            CheckAttributes(attributes);
            var start = source.TagStart(reader);
            var name = reader.LocalName;
            var empty = reader.IsEmptyElement;
            Next();
            return new(start, empty ? source.TagEnd(start) : End(name));
        }

        private int End(string name, bool findRange = true)
        {
            RequireEnd(name);
            var end = findRange ? source.TagEnd(source.TagStart(reader)) : 0;
            Next();
            return end;
        }

        private void RequireEnd(string name)
        {
            if (reader.NodeType != XmlNodeType.EndElement || reader.NamespaceURI != word || reader.LocalName != name)
                throw Invalid($"expected end of {name}, found {reader.Name}");
        }

        private bool Is(string name) =>
            reader.NodeType == XmlNodeType.Element && reader.NamespaceURI == word && reader.LocalName == name;

        private void Require(string name)
        {
            if (!Is(name))
                throw Invalid($"expected {name}, found {reader.Name}");
        }

        private void Next()
        {
            do
                ReadNode();
            while (reader.NodeType is XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace);
        }

        private void ReadNode()
        {
            ct.ThrowIfCancellationRequested();
            if (reader.Read() && reader.Depth > 8)
                throw Invalid("XML depth");
        }

        private enum AttributeSet { Plain, Document, Paragraph, Text }

        private void CheckAttributes(string wordNames = "", AttributeSet extension = AttributeSet.Plain)
        {
            if (!reader.MoveToFirstAttribute())
                return;
            do
            {
                ct.ThrowIfCancellationRequested();
                if (reader.NamespaceURI == "http://www.w3.org/2000/xmlns/")
                    continue;
                if (reader.NamespaceURI == word && ContainsName(wordNames, reader.LocalName))
                {
                    if (reader.LocalName.StartsWith("rsid", StringComparison.Ordinal))
                        ParseHex(reader.Value, 8, "revision ID");
                    continue;
                }
                if (extension is AttributeSet.Document or AttributeSet.Paragraph &&
                    reader.NamespaceURI == Compatibility && reader.LocalName == "Ignorable")
                    continue;
                if (extension == AttributeSet.Paragraph && reader.NamespaceURI == Word2010 && reader.LocalName is "paraId" or "textId")
                    continue;
                if (extension == AttributeSet.Text && reader.NamespaceURI == Xml && reader.LocalName == "space" &&
                    reader.Value is "default" or "preserve")
                    continue;
                throw Invalid(reader.Name);
            }
            while (reader.MoveToNextAttribute());
            reader.MoveToElement();
        }

        private Attribute[] ReadAttributes()
        {
            if (!reader.HasAttributes) return [];
            var attributes = new Attribute[reader.AttributeCount];
            for (var i = 0; i < attributes.Length; i++)
            {
                reader.MoveToAttribute(i);
                attributes[i] = new(reader.Prefix, reader.LocalName, reader.NamespaceURI, reader.Value);
            }
            reader.MoveToElement();
            return attributes;
        }

        private static bool ContainsName(ReadOnlySpan<char> names, string name)
        {
            foreach (var range in names.Split(' '))
                if (names[range].SequenceEqual(name))
                    return true;
            return false;
        }

        private static uint ParseHex(string value, int digits, string label) =>
            value.Length == digits && uint.TryParse(value, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var parsed)
                ? parsed : throw Invalid(label);
    }
}
