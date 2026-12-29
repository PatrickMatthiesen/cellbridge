using System.Globalization;
using System.Xml;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.AspNetCore;

internal sealed partial class OcsWordXml
{
    private sealed record SectionMarkup(Range Element, string Prefix, Attribute[] Attributes,
        Range Type, Range Size, Range Margins, Range Columns, Range Grid);

    private static void ValidateSection(OcsWordSection value)
    {
        if (value is null || value.Width is < 144 or > 31680 || value.Height is < 144 or > 31680 ||
            value.Top is < short.MinValue or > short.MaxValue || value.Bottom is < short.MinValue or > short.MaxValue ||
            value.Right is < 0 or > short.MaxValue || value.Left is < 0 or > short.MaxValue ||
            value.Header is < 0 or > short.MaxValue || value.Footer is < 0 or > short.MaxValue ||
            value.Gutter is < 0 or > short.MaxValue || value.ColumnSpace is < 0 or > short.MaxValue ||
            value.LinePitch is < 1 or > short.MaxValue)
            throw Invalid("section geometry");
    }

    private sealed partial class Parser
    {
        private (OcsWordSection, SectionMarkup) ReadSection(OcsWordSection section)
        {
            CheckAttributes("rsidR rsidRPr rsidSect");
            var start = source.TagStart(reader);
            var empty = reader.IsEmptyElement;
            var prefix = reader.Prefix;
            var attributes = ReadAttributes();
            Next();
            if (empty)
                return (section, new(new(start, source.TagEnd(start)), prefix, attributes, default, default, default, default, default));

            var type = default(Range);
            var size = default(Range);
            var margins = default(Range);
            var columns = default(Range);
            var grid = default(Range);
            if (Is("type"))
            {
                if (Value() != "nextPage")
                    throw Invalid("section type");
                type = Leaf("val");
            }
            if (Is("pgSz"))
            {
                section = section with
                {
                    Width = Twips("w", section.Width),
                    Height = Twips("h", section.Height),
                    Landscape = reader.GetAttribute("orient", word) switch
                    {
                        null or "portrait" => false,
                        "landscape" => true,
                        _ => throw Invalid("page orientation")
                    }
                };
                size = Leaf("w h orient");
            }
            if (Is("pgMar"))
            {
                section = section with
                {
                    Top = Twips("top", section.Top), Right = Twips("right", section.Right),
                    Bottom = Twips("bottom", section.Bottom), Left = Twips("left", section.Left),
                    Header = Twips("header", section.Header), Footer = Twips("footer", section.Footer),
                    Gutter = Twips("gutter", section.Gutter)
                };
                margins = Leaf("top right bottom left header footer gutter");
            }
            if (Is("cols"))
            {
                section = section with { ColumnSpace = Twips("space", section.ColumnSpace) };
                columns = Leaf("space");
            }
            if (Is("docGrid"))
            {
                if (reader.GetAttribute("type", word) is not (null or "default") || Twips("charSpace", 0) != 0)
                    throw Invalid("document grid type or character spacing");
                section = section with { LinePitch = Twips("linePitch", section.LinePitch) };
                grid = Leaf("type linePitch charSpace");
            }
            ValidateSection(section);
            var end = End("sectPr");
            return (section, new(new(start, end), prefix, attributes, type, size, margins, columns, grid));
        }

        private int Twips(string name, int fallback)
        {
            if (reader.GetAttribute(name, word) is not { } value)
                return fallback;
            return int.TryParse(value, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var units)
                ? units : throw Invalid($"twips value for {name}");
        }
    }

    private void WriteSection(XmlWriter xml, OcsWordSection value, CancellationToken ct)
    {
        var prefix = sectionMarkup?.Prefix ?? "w";
        xml.WriteStartElement(prefix, "sectPr", word);
        WriteAttributes(xml, sectionMarkup?.Attributes);
        source.Copy(sectionMarkup?.Type ?? default, xml.WriteRaw, ct);
        if ((value.Width, value.Height, value.Landscape) == (section.Width, section.Height, section.Landscape))
            source.Copy(sectionMarkup?.Size ?? default, xml.WriteRaw, ct);
        else
        {
            xml.WriteStartElement(prefix, "pgSz", word);
            WriteTwips(xml, "w", value.Width);
            WriteTwips(xml, "h", value.Height);
            if (value.Landscape)
                xml.WriteAttributeString("orient", word, "landscape");
            xml.WriteEndElement();
        }

        if ((value.Top, value.Right, value.Bottom, value.Left, value.Header, value.Footer, value.Gutter) ==
            (section.Top, section.Right, section.Bottom, section.Left, section.Header, section.Footer, section.Gutter))
            source.Copy(sectionMarkup?.Margins ?? default, xml.WriteRaw, ct);
        else
        {
            xml.WriteStartElement(prefix, "pgMar", word);
            WriteTwips(xml, "top", value.Top);
            WriteTwips(xml, "right", value.Right);
            WriteTwips(xml, "bottom", value.Bottom);
            WriteTwips(xml, "left", value.Left);
            WriteTwips(xml, "header", value.Header);
            WriteTwips(xml, "footer", value.Footer);
            WriteTwips(xml, "gutter", value.Gutter);
            xml.WriteEndElement();
        }

        if (value.ColumnSpace == section.ColumnSpace)
            source.Copy(sectionMarkup?.Columns ?? default, xml.WriteRaw, ct);
        else
        {
            xml.WriteStartElement(prefix, "cols", word);
            WriteTwips(xml, "space", value.ColumnSpace);
            xml.WriteEndElement();
        }

        if (value.LinePitch == section.LinePitch)
            source.Copy(sectionMarkup?.Grid ?? default, xml.WriteRaw, ct);
        else
        {
            xml.WriteStartElement(prefix, "docGrid", word);
            WriteTwips(xml, "linePitch", value.LinePitch);
            xml.WriteEndElement();
        }
        xml.WriteEndElement();
    }

    private void WriteTwips(XmlWriter xml, string name, int value) =>
        xml.WriteAttributeString(name, word, value.ToString(CultureInfo.InvariantCulture));
}
