using System.Globalization;
using System.Text.Json.Serialization;
using System.Xml;
using System.Xml.Linq;
using CellBridge.Client.Excel;

namespace CellBridge.Editors.AspNetCore;

[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
[JsonNumberHandling(JsonNumberHandling.Strict)]
internal sealed record BrowserSlideChartLabel([property: JsonRequired] uint SlideId,
    [property: JsonRequired] int Series, [property: JsonRequired] string Expected,
    [property: JsonRequired] string Text, int? Point = null);

internal sealed record BrowserSlideChartLabelEdits(int[] SeriesNames, int? CategorySeries, int[] CategoryPoints);

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private MemoryStream EditChartLabel(Slide slide, BrowserSlideEdit edit)
        {
            if (edit is not { Shape: > 0 and { } shape, ChartLabel: { } command, X: null, Y: null,
                    Width: null, Height: null, Type: null, Text: null, Data: null, Color: null, Row: 0, Column: 0,
                    Rows: 1, Columns: 1, Target: null, Positions: null, ExtraProperties: null or { Count: 0 } } ||
                command.SlideId != slide.Id || command.Series < 0 || command.Point is < 0)
                throw new InvalidDataException("Choose a chart label on the current slide and send its saved and new text.");

            if (!IsEditableChartLabelText(command.Text))
                throw new InvalidDataException($"Enter a single line of chart label text up to {BrowserWorkbookCharts.MaxLabel} characters.");

            var frame = slide.Tree.Elements(P + "graphicFrame").FirstOrDefault(element => Id(ShapeProperties(element)) == shape);
            if (frame is null || ReadChartFrame(slide, frame) is not { } native)
                throw new InvalidDataException("Choose an editable PowerPoint chart.");

            using var editable = ReadEditableChart(slide, frame, native);
            if (editable is null || ReadChartLabelEdits(editable, native) is not { } permissions)
                throw ReadOnlyChartLabel();

            var seriesIndex = Array.FindIndex(editable.Series, series => series.Id == command.Series);
            if (seriesIndex < 0)
                throw ReadOnlyChartLabel();

            var series = editable.Series[seriesIndex];
            var point = command.Point is { } index
                ? permissions.CategoryPoints.Contains(index) ? series.Categories?[index] : null
                : permissions.SeriesNames.Contains(series.Id) ? series.Name : null;
            if (point is not { } label || label.Value.Value != command.Expected ||
                ReadChartLabelCell(editable, label) is not { } cell)
                throw ReadOnlyChartLabel();

            if (command.Text == command.Expected)
                return _zip.UnchangedForEditor();

            foreach (var cache in editable.LabelCaches[label.Source])
                cache.Value = command.Text;
            ValidateChartLabelProjection(editable, native.Chart, label.Source, command.Text);

            var changes = new Dictionary<string, XDocument> { [label.Source.Path] = label.Source.Sheet };
            if (cell.IsShared)
                WriteChartSharedString(editable.SharedStrings!, cell.Value, command.Text, changes);
            else
                SetChartLabelText(cell.Value, command.Text);
            return RewriteChartData(editable, changes);
        }

        private static InvalidDataException ReadOnlyChartLabel() =>
            new("The chart label is read-only or its saved text has changed.");

        private BrowserSlideChartLabelEdits? ReadChartLabelEdits(EditableChart editable, SlideChartFrame native)
        {
            if (!OnlyAttributes(native.Reference, R + "id") || !string.IsNullOrWhiteSpace(native.Reference.Value))
                return null;

            var withCategories = editable.Series.Where(series => series.Categories is not null).ToArray();
            var categorySeries = withCategories.FirstOrDefault();
            var ambiguous = new HashSet<ChartSheetCell>();
            if (categorySeries?.Categories is { } categories)
            {
                for (var index = 0; index < categories.Length; index++)
                {
                    var first = categories[index];
                    // PowerPoint displays one category vector. A change must keep every series in sync.
                    if (withCategories.Length == editable.Series.Length && first.Value.Value == native.Chart.Labels[index] &&
                        withCategories.All(series => series.Categories![index].Source == first.Source))
                        continue;
                    foreach (var series in withCategories)
                        ambiguous.Add(series.Categories![index].Source);
                }
            }

            for (var index = 0; index < editable.Series.Length; index++)
            {
                if (editable.Series[index].Name is { CellValue: null } name &&
                    (name.Value.Parent?.Parent?.Name != SlideChartNamespace + "strCache" ||
                        native.Chart.Series[index].Name != name.Value.Value))
                    ambiguous.Add(name.Source);
            }

            var names = editable.Series.Where(series => series.Name is { } label && CanEdit(label))
                .Select(series => series.Id).ToArray();
            var points = categorySeries?.Categories?.Select((label, index) => (Label: label, Index: index))
                .Where(point => CanEdit(point.Label)).Select(point => point.Index).ToArray() ?? [];
            return names.Length == 0 && points.Length == 0 ? null
                : new(names, points.Length > 0 ? categorySeries?.Id : null, points);

            bool CanEdit(ChartReferencePoint point) => !ambiguous.Contains(point.Source) &&
                IsEditableChartLabelText(point.Value.Value) && ReadChartLabelCell(editable, point) is not null;
        }

        private static (XElement Value, bool IsShared)? ReadChartLabelCell(EditableChart chart, ChartReferencePoint point)
        {
            if (point.CellValue is not null)
                return null;
            var cell = point.Source.Cell;
            if ((string?)cell.Attribute("t") == "inlineStr" && OnlyElement(cell, SheetNamespace + "is") is { } inline &&
                PlainChartLabelElement(inline) is { } text)
                return (text, false);

            if ((string?)cell.Attribute("t") == "s" && chart.SharedStrings is { ValidReferences: true } shared &&
                shared.Document.Root is { } table && OnlyAttributes(table, "count", "uniqueCount") &&
                OnlyElement(cell, SheetNamespace + "v") is { } index && OnlyAttributes(index) &&
                index.Nodes().All(node => node is XText and not XCData) &&
                TryChartIndex(index.Value, out var item) && item < shared.Items.Length &&
                PlainChartLabelElement(shared.Items[item]) is not null &&
                HasValidSharedStringCounts(table, shared.Items.Length))
                return (index, true);

            return null;
        }

        private static XElement? PlainChartLabelElement(XElement container) =>
            OnlyAttributes(container) && container.Elements().Take(2).ToArray() is [var text] &&
            text.Name == SheetNamespace + "t" &&
            OnlyAttributes(text, XNamespace.Xml + "space") &&
            (string?)text.Attribute(XNamespace.Xml + "space") is null or "default" or "preserve" &&
            text.Nodes().All(node => node is XText and not XCData) ? text : null;

        private static bool HasValidSharedStringCounts(XElement table, int itemCount)
        {
            var count = (string?)table.Attribute("count");
            var unique = (string?)table.Attribute("uniqueCount");
            return count is null && unique is null ||
                uint.TryParse(count, NumberStyles.None, CultureInfo.InvariantCulture, out _) &&
                TryChartIndex(unique, out var known) && known == itemCount;
        }

        private static void WriteChartSharedString(ChartSharedStrings shared, XElement cellIndex, string text,
            Dictionary<string, XDocument> changes)
        {
            var item = Array.FindIndex(shared.Items, entry => PlainChartLabelElement(entry)?.Value == text);
            if (item < 0)
            {
                item = shared.Items.Length;
                var table = shared.Document.Root!;
                var value = new XElement(SheetNamespace + "t");
                SetChartLabelText(value, text);
                // Leave the old index in place. Other cells may still refer to it.
                table.Add(new XElement(SheetNamespace + "si", value));
                if (table.Attribute("uniqueCount") is not null)
                    table.SetAttributeValue("uniqueCount", item + 1);
                changes.Add(shared.Path, shared.Document);
            }
            cellIndex.Value = item.ToString(CultureInfo.InvariantCulture);
        }

        private static void SetChartLabelText(XElement text, string value)
        {
            if (char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[^1]))
                text.SetAttributeValue(XNamespace.Xml + "space", "preserve");
            text.Value = value;
        }

        private static bool IsEditableChartLabelText(string? text)
        {
            if (text is null || text.Length > BrowserWorkbookCharts.MaxLabel || string.IsNullOrWhiteSpace(text) ||
                text.Any(character => char.IsControl(character) || character is '\u2028' or '\u2029') ||
                ExcelPackage.DecodeString(text) != text)
                return false;
            try
            {
                XmlConvert.VerifyXmlChars(text);
                return true;
            }
            catch (XmlException)
            {
                return false;
            }
        }

        private static void ValidateChartLabelProjection(EditableChart editable, BrowserWorkbookChart previous,
            ChartSheetCell source, string text)
        {
            BrowserWorkbookChart? updated;
            try
            {
                updated = BrowserWorkbookCharts.ReadSlideCache(editable.Chart.Root!);
            }
            catch (ArgumentException)
            {
                throw new InvalidDataException("Enter text that the chart can display as a label.");
            }
            if (updated is null)
                throw new InvalidDataException("Enter text that the chart can display as a label.");

            for (var index = 0; index < updated.Series.Length; index++)
            {
                var expected = editable.Series[index].Name?.Source == source ? text : previous.Series[index].Name;
                if (updated.Series[index].Name != expected)
                    throw new InvalidDataException("Enter text that the chart can display as a label.");
            }

            var categories = editable.Series.FirstOrDefault(series => series.Categories is not null)?.Categories;
            for (var index = 0; index < updated.Labels.Length; index++)
            {
                var expected = categories?[index].Source == source ? text : previous.Labels[index];
                if (updated.Labels[index] != expected)
                    throw new InvalidDataException("Enter text that the chart can display as a label.");
            }
        }
    }
}
