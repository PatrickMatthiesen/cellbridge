using System.Globalization;
using System.Text;
using System.Xml;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.AspNetCore;

internal sealed partial class OcsWordXml
{
    private void WriteDocument(OcsWordDocument edited, Placement[] placements, Stream output, CancellationToken ct)
    {
        using var text = new StreamWriter(new LimitedStream(output, ct), new UTF8Encoding(false, true));
        if (declarationEnd > 0)
        {
            text.Write("<?xml version=\"1.0\" encoding=\"UTF-8\"");
            if (standalone is not null)
            {
                text.Write(" standalone=\"");
                text.Write(standalone);
                text.Write('"');
            }
            text.Write("?>");
        }
        using var xml = XmlWriter.Create(text, new XmlWriterSettings
        {
            ConformanceLevel = ConformanceLevel.Fragment,
            OmitXmlDeclaration = true,
            NewLineHandling = NewLineHandling.None
        });
        source.Copy(new(declarationEnd, contentStart), xml.WriteRaw, ct);
        for (var i = 0; i < edited.Paragraphs.Length; i++)
        {
            ct.ThrowIfCancellationRequested();
            var placement = placements[i];
            var original = placement.SourceIndex < 0 ? null : paragraphs[placement.SourceIndex];
            if (original is not null)
            {
                source.Copy(new(original.LeadingStart, original.Element.Start), xml.WriteRaw, ct);
                if (placement.CopyOriginal)
                {
                    source.Copy(original.Element, xml.WriteRaw, ct);
                    continue;
                }
            }

            WriteParagraph(xml, edited.Paragraphs[i], original, placement, ct);
        }
        var tail = contentEnd;
        if (section != edited.Section)
        {
            source.Copy(new(contentEnd, sectionMarkup?.Element.Start ?? bodyEnd), xml.WriteRaw, ct);
            WriteSection(xml, edited.Section, ct);
            tail = sectionMarkup?.Element.End ?? bodyEnd;
        }
        source.Copy(new(tail, source.Length), xml.WriteRaw, ct);
    }

    private void WriteParagraph(XmlWriter xml, OcsWordParagraph paragraph, Paragraph? original, Placement placement,
        CancellationToken ct)
    {
        var prefixes = original?.Prefixes ?? bodyPrefixes;
        var prefix = prefixes.Word;
        xml.WriteStartElement(prefix, "p", word);
        WriteParagraphAttributes(xml, original?.Attributes, prefixes, placement);
        if (original is not null && ParagraphComparer.Instance.Equals(original.Model, paragraph))
        {
            source.Copy(original.Content, xml.WriteRaw, ct);
            xml.WriteEndElement();
            return;
        }
        var old = original?.Model;
        var mark = NormalizeFonts(paragraph.Mark);
        var properties = original?.Properties ?? default;
        if (old is not null && old.Mark == mark && old.Alignment == paragraph.Alignment)
            source.Copy(properties.Element, xml.WriteRaw, ct);
        else if (properties.Element != default || mark != default || paragraph.Alignment != OcsWordAlignment.Left)
        {
            var propertyPrefix = properties.Prefix ?? prefix;
            xml.WriteStartElement(propertyPrefix, "pPr", word);
            WriteAttributes(xml, properties.Attributes);
            source.Copy(properties.Style, xml.WriteRaw, ct);
            if (old is not null && paragraph.Alignment == old.Alignment)
                source.Copy(properties.Alignment, xml.WriteRaw, ct);
            else if (paragraph.Alignment != OcsWordAlignment.Left || properties.Alignment != default)
            {
                WriteProperty(xml, propertyPrefix, "jc", paragraph.Alignment switch
                {
                    OcsWordAlignment.Left => word == Strict ? "start" : "left",
                    OcsWordAlignment.Center => "center",
                    OcsWordAlignment.Right => word == Strict ? "end" : "right",
                    _ => "both"
                });
            }

            if (old is not null && mark == old.Mark)
                source.Copy(properties.Mark, xml.WriteRaw, ct);
            else
                WriteStyle(xml, propertyPrefix, mark, old?.Mark ?? default);
            xml.WriteEndElement();
        }

        for (var i = 0; i < paragraph.Runs.Length; i++)
        {
            ct.ThrowIfCancellationRequested();
            var run = paragraph.Runs[i];
            if (run.Text.Length == 0)
                continue;
            var oldRun = original is not null && i < original.Runs.Length ? original.Runs[i] : null;
            WriteRun(xml, prefix, run, oldRun, ct);
        }
        xml.WriteEndElement();
    }

    private void WriteRun(XmlWriter xml, string prefix, OcsWordRun run, Run? original, CancellationToken ct)
    {
        var style = NormalizeFonts(run.Style);
        if (original is not null && original.Model.Text == run.Text && original.Model.Style == style)
        {
            source.Copy(original.Element, xml.WriteRaw, ct);
            return;
        }

        var runPrefix = original?.Prefix ?? prefix;
        xml.WriteStartElement(runPrefix, "r", word);
        WriteAttributes(xml, original?.Attributes);
        if (original is not null && original.Model.Style == style)
            source.Copy(original.Properties, xml.WriteRaw, ct);
        else
            WriteStyle(xml, runPrefix, style, original?.Model.Style ?? default);

        var start = 0;
        for (var i = 0; i < run.Text.Length; i++)
        {
            if (run.Text[i] is not ('\t' or '\v'))
                continue;
            WriteText(xml, runPrefix, run.Text, start, i);
            xml.WriteStartElement(runPrefix, run.Text[i] == '\t' ? "tab" : "br", word);
            xml.WriteEndElement();
            start = i + 1;
        }
        WriteText(xml, runPrefix, run.Text, start, run.Text.Length);
        xml.WriteEndElement();
    }

    private void WriteText(XmlWriter xml, string prefix, string text, int start, int end)
    {
        if (start == end)
            return;
        xml.WriteStartElement(prefix, "t", word);
        if (text[start] == ' ' || text[end - 1] == ' ')
            xml.WriteAttributeString("xml", "space", Xml, "preserve");
        xml.WriteString(text[start..end]);
        xml.WriteEndElement();
    }

    private void WriteStyle(XmlWriter xml, string prefix, OcsWordStyle style, OcsWordStyle previous)
    {
        if (style == default && previous == default)
            return;
        xml.WriteStartElement(prefix, "rPr", word);
        if (style.Fonts is { } fonts)
            WriteFonts(xml, prefix, fonts);
        WriteToggle(xml, prefix, "b", style.Bold, previous.Bold);
        WriteToggle(xml, prefix, "bCs", style.Bold, previous.Bold);
        WriteToggle(xml, prefix, "i", style.Italic, previous.Italic);
        WriteToggle(xml, prefix, "iCs", style.Italic, previous.Italic);
        WriteToggle(xml, prefix, "strike", style.Strike, previous.Strike);
        if (style.ColorRgb is { } color)
            WriteProperty(xml, prefix, "color", color.ToString("X6", CultureInfo.InvariantCulture));
        if (style.HalfPoints is { } size)
        {
            WriteProperty(xml, prefix, "sz", size.ToString(CultureInfo.InvariantCulture));
            WriteProperty(xml, prefix, "szCs", size.ToString(CultureInfo.InvariantCulture));
        }
        if (style.Underline || previous.Underline)
            WriteProperty(xml, prefix, "u", style.Underline ? "single" : "none");
        xml.WriteEndElement();
    }

    private void WriteToggle(XmlWriter xml, string prefix, string name, bool enabled, bool previouslyEnabled)
    {
        if (enabled || previouslyEnabled)
            WriteProperty(xml, prefix, name, enabled ? null : "0");
    }

    private void WriteProperty(XmlWriter xml, string prefix, string name, string? value)
    {
        xml.WriteStartElement(prefix, name, word);
        if (value is not null)
            xml.WriteAttributeString("val", word, value);
        xml.WriteEndElement();
    }

    private static void WriteParagraphAttributes(XmlWriter xml, Attribute[]? attributes, Prefixes prefixes, Placement placement)
    {
        string? ignorable = null;
        if (attributes is not null)
        {
            foreach (var attribute in attributes)
            {
                if (attribute.Namespace == Word2010 && attribute.Name is "paraId" or "textId")
                    continue;
                if (attribute.Namespace == Compatibility && attribute.Name == "Ignorable")
                    ignorable = attribute.Value;
                else
                    xml.WriteAttributeString(attribute.Prefix, attribute.Name, attribute.Namespace, attribute.Value);
            }
        }
        if (string.IsNullOrWhiteSpace(ignorable))
            ignorable = prefixes.Identity;
        else if (!ignorable.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Contains(prefixes.Identity, StringComparer.Ordinal))
            ignorable += " " + prefixes.Identity;
        xml.WriteAttributeString(prefixes.Compatibility, "Ignorable", Compatibility, ignorable);
        xml.WriteAttributeString(prefixes.Identity, "paraId", Word2010, placement.ParagraphId.ToString("X8", CultureInfo.InvariantCulture));
        xml.WriteAttributeString(prefixes.Identity, "textId", Word2010, placement.TextId.ToString("X8", CultureInfo.InvariantCulture));
    }

    private static void WriteAttributes(XmlWriter xml, Attribute[]? attributes)
    {
        if (attributes is null)
            return;
        foreach (var attribute in attributes)
            xml.WriteAttributeString(attribute.Prefix, attribute.Name, attribute.Namespace, attribute.Value);
    }
}
