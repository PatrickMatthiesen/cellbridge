using System.Globalization;
using System.Xml.Linq;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookStructure
{
    private static void ShiftValidations(ExcelPackage package, uint? sheetId, Worksheet worksheet, bool visible,
        AxisShift? shift)
    {
        var containers = worksheet.Elements<DataValidations>().Take(2).ToArray();
        if (containers.Length == 0)
            return;
        if (containers is not [var container] || sheetId is not { } id || !package.HasSheet(id) ||
            !visible || HasProtectedReferences(worksheet) ||
            container.ChildElements.Count is 0 or > ExcelPlainValidation.MaxRules)
            throw Unsupported("worksheet validation dependencies");

        var markup = XElement.Parse(container.OuterXml);
        if (ExcelPlainTable.HasText(markup) ||
            markup.Attributes().Any(attribute => attribute.Name.LocalName is "xWindow" or "yWindow" &&
                !uint.TryParse(attribute.Value, NumberStyles.None, CultureInfo.InvariantCulture, out _)) ||
            markup.Elements().Any(rule => ExcelPlainTable.HasText(rule) ||
                (string?)rule.Attribute("type") == "list" &&
                !IsLiteralValidationSource(rule.Elements().FirstOrDefault()?.Value)))
            throw Unsupported("worksheet validation dependencies");

        var root = new XElement(ExcelPackage.S + "worksheet", markup);
        if (ExcelPlainValidation.Read(package, root, package.SheetPath(id)) is not { } parsed ||
            parsed.Length != container.ChildElements.Count || parsed.Any(rule => !rule.LiteralList && rule.Numeric is null))
            throw Unsupported("formula-based or unsupported worksheet validation");

        // Literal validations on other sheets bind only to their own ranges.
        if (shift is not { } axis)
            return;

        // Excel keeps a rule's input and error messages and changes only its sqref.
        var nativeRules = container.Elements<DataValidation>().ToArray();
        if (nativeRules.Length != parsed.Length)
            throw Unsupported("worksheet validation dependencies");
        var removed = false;
        for (var index = 0; index < nativeRules.Length; index++)
        {
            var rule = nativeRules[index];
            var references = rule.SequenceOfReferences!.Items.ToArray();
            var ranges = parsed[index].Ranges;
            if (references.Length != ranges.Length)
                throw Unsupported("worksheet validation ranges");
            var moved = new List<string>(ranges.Length);
            var changed = false;
            for (var target = 0; target < ranges.Length; target++)
            {
                var range = ranges[target];
                var mapped = axis.Map(range);
                changed |= mapped != range;
                if (mapped is { } remaining)
                    moved.Add(FormatValidationRange(references[target].Value!, range, remaining, axis));
            }
            if (moved.Count == 0)
            {
                rule.Remove();
                removed = true;
            }
            else if (changed)
                rule.SequenceOfReferences = new ListValue<StringValue> { InnerText = string.Join(' ', moved) };
        }
        if (!container.HasChildren)
            container.Remove();
        else if (removed)
            container.Count = (uint)container.ChildElements.Count;
    }

    private static bool IsLiteralValidationSource(string? text) =>
        text is { Length: > 0 } && (text.StartsWith('"') || text.StartsWith("=\"", StringComparison.Ordinal));

    private static string FormatValidationRange(string text, CellRange oldRange, CellRange range, AxisShift shift)
    {
        if (oldRange == range)
            return text;
        var separator = text.IndexOf(':');
        return separator < 0 ? Format(text, oldRange.Start, range.Start) :
            Format(text[..separator], oldRange.Start, range.Start) + ":" +
            Format(text[(separator + 1)..], oldRange.End, range.End);

        string Format(string reference, CellAddress oldAddress, CellAddress address) =>
            FormatShiftedCell(reference, oldAddress, shift.Coordinate(address), shift.Rows);
    }

    private static void ShiftInternalLinks(WorksheetPart part, WorksheetPart target, bool visible,
        IReadOnlyDictionary<string, (WorksheetPart Part, bool Visible)> sheets,
        Dictionary<WorksheetPart, CellRange[]> merges, AxisShift shift)
    {
        var worksheet = Root(part);
        var edited = part == target;
        if (!edited && !worksheet.Descendants<Hyperlink>().Any(link => link.Location is not null))
            return;

        var containers = worksheet.Elements<Hyperlinks>().Take(2).ToArray();
        if (containers.Length == 0 && !worksheet.Descendants<Hyperlink>().Any())
            return;
        if (containers is not [var container] || !visible || HasProtectedReferences(worksheet) ||
            container.MCAttributes is not null || container.GetAttributes().Count != 0 ||
            !container.HasChildren || !string.IsNullOrWhiteSpace(container.InnerText) ||
            container.ChildElements.Any(child => child is not Hyperlink) ||
            worksheet.Descendants<Hyperlink>().Any(link => link.Parent != container) ||
            container.ChildElements.Count + (long)(worksheet.GetFirstChild<MergeCells>()?.ChildElements.Count ?? 0) > 512)
            throw Unsupported("worksheet hyperlink dependencies");

        var sources = new HashSet<CellAddress>();
        foreach (var link in container.Elements<Hyperlink>().ToArray())
        {
            if (link.Id is not null || link.MCAttributes is not null || link.HasChildren ||
                link.GetAttributes().Any(attribute => attribute.NamespaceUri.Length != 0 ||
                    attribute.LocalName is not ("ref" or "location" or "tooltip" or "display")) ||
                link.Reference?.Value is not { } reference || !TryLinkCell(reference, out var source) ||
                !sources.Add(source) || !IsLinkAnchor(part, source) ||
                link.Location?.Value is not { Length: > 0 and <= 77 } location)
                throw Unsupported("worksheet hyperlinks with ambiguous sources or destinations");

            var separator = location.LastIndexOf('!');
            if (separator <= 0 || !TryWorksheetQualifier(location[..separator], out var name) ||
                !sheets.TryGetValue(name, out var destination) || !destination.Visible ||
                HasProtectedReferences(Root(destination.Part)) ||
                !TryLinkCell(location[(separator + 1)..], out var address) || !IsLinkAnchor(destination.Part, address))
                throw Unsupported("worksheet hyperlink destinations");

            if (destination.Part == target)
            {
                var moved = shift.MapPoint(shift.Coordinate(address));
                if (moved is null || !BrowserWorkbook.Grid.Contains(shift.WithCoordinate(address, moved.Value)))
                    throw Unsupported("rows or columns that remove a hyperlink destination or move it outside the browser grid");
                if (moved != shift.Coordinate(address))
                    link.Location = location[..(separator + 1)] +
                        FormatShiftedCell(location[(separator + 1)..], address, moved.Value, shift.Rows);
            }

            if (!edited)
                continue;
            var movedSource = shift.MapPoint(shift.Coordinate(source));
            if (movedSource is null)
                link.Remove();
            else if (!BrowserWorkbook.Grid.Contains(shift.WithCoordinate(source, movedSource.Value)))
                throw new InvalidDataException("This shift would move a hyperlink outside the browser grid.");
            else if (movedSource != shift.Coordinate(source))
                link.Reference = FormatShiftedCell(reference, source, movedSource.Value, shift.Rows);
        }
        if (!container.HasChildren)
            container.Remove();
        return;

        bool IsLinkAnchor(WorksheetPart sheet, CellAddress address)
        {
            if (!merges.TryGetValue(sheet, out var ranges))
            {
                var sections = Root(sheet).Elements<MergeCells>().Take(2).ToArray();
                if (sections.Length > 1 || sections.Any(section => section.ChildElements.Count > 512 ||
                        section.ChildElements.Any(child => child is not MergeCell)))
                    throw Unsupported("worksheet hyperlinks with complex merged ranges");
                ranges = sections.SelectMany(section => section.Elements<MergeCell>())
                    .Select(merge => ReadRange(merge.Reference?.Value)).ToArray();
                merges.Add(sheet, ranges);
            }

            foreach (var range in ranges)
                if (range.Contains(address))
                    return range.Start == address && ranges.Count(other => ExcelPlainTable.Intersects(other, range)) == 1;
            return true;
        }
    }

    private static bool TryLinkCell(string text, out CellAddress address)
    {
        address = default;
        if (text.Length > 12 || text.Contains(':') || !ExcelPlainTable.TryRange(text, out var range) ||
            text.AsSpan(RowStart(text)).TrimStart('$')[0] == '0' || !BrowserWorkbook.Grid.Contains(range.Start))
            return false;
        address = range.Start;
        return true;
    }

    private static bool TryWorksheetQualifier(string qualifier, out string name)
    {
        name = qualifier;
        if (qualifier is ['\'', .., '\''])
        {
            var escaped = qualifier[1..^1];
            name = escaped.Replace("''", "'", StringComparison.Ordinal);
            if (name.Replace("'", "''", StringComparison.Ordinal) != escaped)
                return false;
        }
        else if (qualifier.Any(character => !char.IsLetterOrDigit(character) && character is not ('_' or '.')))
            return false;

        return name.Length is > 0 and <= 31 && name.IndexOfAny(['[', ']', ':', '\\', '/', '?', '*']) < 0 &&
            !name.Any(char.IsControl);
    }

    private static bool HasProtectedReferences(Worksheet sheet) =>
        sheet.ChildElements.Any(child => child is SheetProtection or ProtectedRanges or CustomSheetViews);
}
