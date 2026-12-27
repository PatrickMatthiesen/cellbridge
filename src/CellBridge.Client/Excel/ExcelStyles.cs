using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Client.Excel;

internal sealed partial class ExcelStyles(XElement? root, Func<string> themeSignature)
{
    private readonly XElement[] _cells = Items(root, "cellXfs");
    private readonly XElement[] _bases = Items(root, "cellStyleXfs");
    private readonly XElement[] _fonts = Items(root, "fonts");
    private readonly XElement[] _fills = Items(root, "fills");
    private readonly XElement[] _borders = Items(root, "borders");
    private readonly Dictionary<uint, string> _formats = Items(root, "numFmts").ToDictionary(
        format => (uint?)format.Attribute("numFmtId") ?? 0, format => Required(format, "formatCode"));
    private readonly XElement? _colors = root?.Element(S + "colors");
    private readonly Dictionary<uint, string> _signatures = [];
    private Dictionary<uint, bool>? _dateFormats;

    private static XElement[] Items(XElement? root, string collection) => root?.Element(S + collection)?.Elements().ToArray() ?? [];

    private XElement? Cell(uint index) => At(_cells, index);
    private XElement? Base(XElement? cell) => At(_bases, Index(cell, "xfId"));
    private static XElement? At(XElement[] collection, uint index) => index < collection.Length ? collection[index] : null;
    private static uint Index(XElement? cell, string attribute) => (uint?)cell?.Attribute(attribute) ?? 0;
    private static bool Applied(XElement? cell, string attribute) => (string?)cell?.Attribute(attribute) is not ("0" or "false");

    internal XElement? CellFormat(uint index) => Cell(index);

    internal XElement? Font(uint index) => At(_fonts, Index(Effective(Cell(index), "applyFont", "fontId"), "fontId"));

    internal XElement? Fill(uint index) => FillRecord(FillId(index));

    internal uint FillId(uint index) => Index(Effective(Cell(index), "applyFill", "fillId"), "fillId");

    internal XElement? FillRecord(uint id) => At(_fills, id);

    internal XElement? Border(uint index) => At(_borders, Index(Effective(Cell(index), "applyBorder", "borderId"), "borderId"));

    internal XElement? Alignment(uint index) => Effective(Cell(index), "applyAlignment", S + "alignment")?.Element(S + "alignment");

    internal uint NumberFormatId(uint index) => Index(Effective(Cell(index), "applyNumberFormat", "numFmtId"), "numFmtId");

    internal string? NumberFormatCode(uint id) => _formats.GetValueOrDefault(id);

    internal bool IsLocked(uint index)
    {
        var cell = Cell(index);
        var protection = (Applied(cell, "applyProtection") ? cell?.Element(S + "protection") : null)
            ?? Base(cell)?.Element(S + "protection");
        return (string?)protection?.Attribute("locked") is not ("0" or "false");
    }

    internal bool IsDate(uint index)
    {
        var id = NumberFormatId(index);
        if (_dateFormats is not null && _dateFormats.TryGetValue(id, out var cached))
            return cached;
        if (_formats.TryGetValue(id, out var format))
        {
            var tokens = NonDateFormatLiterals().Replace(format, "");
            var isDate = tokens.IndexOfAny(['d', 'D', 'y', 'Y', 'm', 'M', 'h', 'H', 's', 'S']) >= 0;
            (_dateFormats ??= []).Add(id, isDate);
            return isDate;
        }
        return id is >= 14 and <= 22 or >= 27 and <= 36 or >= 45 and <= 47 or >= 50 and <= 58;
    }

    [GeneratedRegex("\"[^\"]*\"|\\\\.|_.|\\*.|\\[(?![hms]+\\])[^\\]]*\\]", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex NonDateFormatLiterals();

    internal string Signature(uint index)
    {
        if (_signatures.TryGetValue(index, out var signature))
            return signature;
        var cell = Cell(index);
        var format = NumberFormatId(index);
        var builder = new StringBuilder();
        Append(builder, _formats.GetValueOrDefault(format) ?? $"builtin:{format}");
        var components = new[]
        {
            Font(index),
            Fill(index),
            Border(index),
            Alignment(index),
            Effective(cell, "applyProtection", S + "protection")?.Element(S + "protection"),
            _colors
        };
        foreach (var component in components)
            Canonical(builder, component);
        if (components.Any(component => component?.DescendantsAndSelf().Any(element =>
                element.Attribute("theme") is not null || (element.Name == S + "scheme" &&
                (string?)element.Attribute("val") is "major" or "minor")) == true))
            Append(builder, themeSignature());
        Append(builder, (string?)cell?.Attribute("quotePrefix") ?? "0");
        Append(builder, (string?)cell?.Attribute("pivotButton") ?? "0");
        signature = builder.ToString();
        _signatures.Add(index, signature);
        return signature;
    }

    private XElement? Effective(XElement? cell, string flag, XName member) =>
        Applied(cell, flag) && (cell?.Attribute(member) is not null || cell?.Element(member) is not null) ? cell : Base(cell);

    internal static string Signature(XElement element)
    {
        var builder = new StringBuilder();
        Canonical(builder, element);
        return Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(
            Encoding.UTF8.GetBytes(builder.ToString())));
    }

    private static void Canonical(StringBuilder builder, XElement? element)
    {
        if (element is null)
        {
            Append(builder, "");
            return;
        }
        Append(builder, element.Name.ToString());
        foreach (var attr in element.Attributes().Where(attr => !attr.IsNamespaceDeclaration)
                     .OrderBy(attr => attr.Name.ToString(), StringComparer.Ordinal))
        {
            Append(builder, attr.Name.ToString());
            Append(builder, attr.Value);
        }
        Append(builder, "");
        foreach (var node in element.Nodes())
        {
            if (node is XElement child)
                Canonical(builder, child);
            else if (node is XText text && (!string.IsNullOrWhiteSpace(text.Value) || !element.HasElements))
                Append(builder, text.Value);
        }
        Append(builder, "");
    }

    private static void Append(StringBuilder builder, string value) =>
        builder.Append(value.Length.ToString(CultureInfo.InvariantCulture)).Append(':').Append(value);
}
