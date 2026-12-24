using System.Xml;
using System.Xml.Linq;
using CellBridge.Client;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private static readonly XNamespace SlideChartNamespace = Transitional + "drawingml/2006/chart";
        private readonly Dictionary<string, SlideChartCache?> _slideChartCaches = new(StringComparer.OrdinalIgnoreCase);
        private readonly PackageMemoryBudget _slideChartBudget = new(16 * 1024 * 1024);
        private int _remainingSlideCharts = BrowserWorkbookCharts.MaxCharts;
        private int _remainingSlideChartPoints = BrowserWorkbookCharts.MaxProjectedPoints;

        private sealed record SlideChartCache(BrowserWorkbookChart Chart, bool Protected);
        private sealed record SlideChartFrame(Bounds Bounds, XElement Transform, ChartPart Part, XElement Reference,
            BrowserWorkbookChart Chart, bool Protected);

        private bool IsChartFrame(XElement frame) =>
            (string?)frame.Element(A + "graphic")?.Element(A + "graphicData")?.Attribute("uri") ==
            SlideChartNamespace.NamespaceName;

        private BrowserShape? ReadChartShape(Slide slide, XElement frame, int id, bool project, out bool incomplete)
        {
            var native = project ? ReadChartProjection(slide, frame) : null;
            incomplete = native is null;
            if (native is null)
                return null;

            var bounds = native.Bounds;
            using var editable = ReadEditableChart(slide, frame, native);
            return new(id, bounds.X, bounds.Y, bounds.Width, bounds.Height, 24, false, null, [], null,
                Chart: native.Chart, ChartSeriesIds: editable?.Series.Select(series => series.Id).ToArray(),
                ChartTransform: ReadChartTransformPermissions(slide, frame, native),
                ChartLabelEdits: editable is null ? null : ReadChartLabelEdits(editable, native),
                ChartSeriesEdits: ReadChartSeriesEdits(frame, native, editable),
                CanDeleteChart: CanDeleteChart(slide, frame, native, editable));
        }

        private SlideChartFrame? ReadChartProjection(Slide slide, XElement frame)
        {
            if (_remainingSlideCharts == 0 || _remainingSlideChartPoints == 0 ||
                ReadChartFrame(slide, frame) is not { } native)
                return null;
            var points = native.Chart.Labels.Length * native.Chart.Series.Length;
            if (points > _remainingSlideChartPoints)
                return null;

            _remainingSlideCharts--;
            _remainingSlideChartPoints -= points;
            return native;
        }

        private void TransformChart(Slide slide, XElement frame, BrowserSlideEdit edit)
        {
            if (edit is not { Type: null, Text: null, Data: null, Color: null, Row: 0, Column: 0, Rows: 1, Columns: 1,
                    Target: null, ExtraProperties: null or { Count: 0 } } ||
                edit is { X: null, Y: null, Width: null, Height: null })
                throw new InvalidDataException("Send only a chart and its position or size for a chart transform.");
            if (frame.Parent != slide.Tree || FindProjectedChart(frame) is not { } native ||
                ReadChartTransformPermissions(slide, frame, native) is not { } permissions)
                throw new InvalidDataException("Choose a visible PowerPoint chart that supports this transform.");

            var after = ObjectBounds(edit, native.Bounds);
            if (SetObjectBounds(native.Transform, native.Bounds, after, permissions.CanMove, permissions.CanResize))
                MarkChanged(slide.Path);
        }

        private bool CanDeleteChart(Slide slide, XElement frame, SlideChartFrame native, EditableChart? editable) =>
            editable is not null && !native.Protected &&
            TryReadObjectLocks(frame, out var locks) && !HasObjectLock(locks, "noDelete") &&
            HasValidChartTransformMarkup(frame, native, locks) &&
            !HasObjectReferences(slide, Id(ShapeProperties(frame))) &&
            frame.DescendantsAndSelf().Attributes().Count(attribute => attribute.Name.Namespace == R) == 1 &&
            editable.Chart.Root!.DescendantsAndSelf().Attributes().Count(attribute => attribute.Name.Namespace == R) == 1;

        private void DeleteChart(Slide slide, XElement frame, BrowserSlideEdit edit)
        {
            if (edit is not { X: null, Y: null, Width: null, Height: null, Type: null, Text: null, Data: null,
                    Color: null, Row: 0, Column: 0, Rows: 1, Columns: 1, Target: null, ExtraProperties: null or { Count: 0 } } ||
                FindProjectedChart(frame) is not { } native)
                throw new InvalidDataException("Choose a chart that can be deleted on this slide.");

            using var editable = ReadEditableChart(slide, frame, native);
            if (editable is null || !CanDeleteChart(slide, frame, native, editable))
                throw new InvalidDataException("Delete this protected, shared or unsupported chart in PowerPoint.");

            var relationshipsPath = RelationshipsPath(slide.Path);
            var relationshipId = (string)native.Reference.Attribute(R + "id")!;
            var relationship = Root(relationshipsPath, Relationships + "Relationships")
                .Elements(Relationships + "Relationship").Single(element => (string?)element.Attribute("Id") == relationshipId);
            relationship.Remove();
            frame.Remove();
            _removedSlideParts.Add(editable.Path);
            _removedSlideParts.Add(RelationshipsPath(editable.Path));
            _removedSlideParts.Add(editable.WorkbookPath);
            foreach (var type in _types.Elements(ContentTypes + "Override").Where(type =>
                _removedSlideParts.Contains(((string?)type.Attribute("PartName"))?.TrimStart('/') ?? "")).ToArray())
                type.Remove();
            MarkChanged(slide.Path);
            MarkChanged(relationshipsPath);
            MarkChanged(ContentTypesPath);
        }

        private SlideChartFrame? FindProjectedChart(XElement target)
        {
            // Count frames in the same order as ReadSlides without reading notes or chart source workbooks.
            foreach (var slide in _slides)
            {
                foreach (var frame in slide.Tree.Elements(P + "graphicFrame"))
                {
                    if (_remainingSlideCharts == 0 || _remainingSlideChartPoints == 0)
                        return null;
                    if (!IsChartFrame(frame))
                        continue;
                    var chart = ReadChartProjection(slide, frame);
                    if (frame == target)
                        return chart;
                }
            }
            return null;
        }

        private BrowserSlideTransform? ReadChartTransformPermissions(Slide slide, XElement frame, SlideChartFrame native)
        {
            if (_locked || native.Protected || HasProtection(slide.Tree.Document!.Root!) ||
                !TryReadObjectLocks(frame, out var locks) ||
                !HasValidChartTransformMarkup(frame, native, locks))
                return null;

            var move = !HasObjectLock(locks, "noMove");
            // The browser's resize capability allows independent changes to width and height.
            var resize = !HasObjectLock(locks, "noResize") && !HasObjectLock(locks, "noChangeAspect");
            return move || resize ? new(move, resize) : null;
        }

        private bool HasValidChartTransformMarkup(XElement frame, SlideChartFrame native, XElement? locks)
        {
            var nonVisual = frame.Element(P + "nvGraphicFramePr")!;
            var drawing = nonVisual.Element(P + "cNvGraphicFramePr")!;
            var transform = native.Transform;
            return frame.Elements().Where(child => child.Name != P + "extLst").Select(child => child.Name)
                    .SequenceEqual([P + "nvGraphicFramePr", P + "xfrm", A + "graphic"]) &&
                nonVisual.Elements().Select(child => child.Name)
                    .SequenceEqual([P + "cNvPr", P + "cNvGraphicFramePr", P + "nvPr"]) &&
                drawing.Elements().All(child => child == locks || child.Name == A + "extLst") &&
                frame.Element(A + "graphic")!.Elements().Count() == 1 &&
                transform.Elements().Select(child => child.Name).SequenceEqual([A + "off", A + "ext"]) &&
                transform.Elements().All(child => !child.HasElements) &&
                native.Reference.Attributes().All(attribute => attribute.IsNamespaceDeclaration || attribute.Name == R + "id") &&
                string.IsNullOrWhiteSpace(native.Reference.Value) &&
                (locks is null || !locks.HasElements && locks.Attributes().All(attribute =>
                    attribute.IsNamespaceDeclaration || attribute.Name.Namespace == XNamespace.None &&
                    (attribute.Name.LocalName is "noSelect" or "noMove" or "noResize" or "noChangeAspect" or "noGrp" or "noDrilldown") &&
                    IsValidFlip(attribute.Value)));
        }

        private SlideChartFrame? ReadChartFrame(Slide slide, XElement frame)
        {
            var properties = ShapeProperties(frame);
            var id = Id(properties);
            var transform = OnlyElement(frame, P + "xfrm");
            var data = OnlyElement(OnlyElement(frame, A + "graphic"), A + "graphicData");
            if (frame.Name != P + "graphicFrame" || frame.Parent != slide.Tree ||
                id is 0 or > int.MaxValue || slide.AmbiguousIds.Contains(id) ||
                IsHidden(frame) || !IsValidFlip((string?)properties?.Attribute("hidden")) ||
                transform is null || !HasValidOrientation(transform) || Number(transform, "rot") is not (null or 0) ||
                IsOn((string?)transform.Attribute("flipH")) || IsOn((string?)transform.Attribute("flipV")) ||
                ReadBounds(transform) is not { } bounds ||
                (string?)data?.Attribute("uri") != SlideChartNamespace.NamespaceName ||
                data!.Elements().Take(2).ToArray() is not [var reference] ||
                reference.Name != SlideChartNamespace + "chart" || reference.HasElements ||
                (string?)reference.Attribute(R + "id") is not { Length: > 0 and <= 128 } relationship ||
                slide.Part is not { } source || !source.TryGetPartById(relationship, out var target) || target is not ChartPart part)
                return null;

            var path = PartPath(part);
            if (!_slideChartCaches.TryGetValue(path, out var chart))
            {
                if (_slideChartCaches.Count == BrowserWorkbookCharts.MaxDistinctChartParts)
                    return null;
                chart = ReadSlideChartPart(path);
                _slideChartCaches.Add(path, chart);
            }
            return chart is null ? null : new(bounds, transform, part, reference,
                part.ThemeOverridePart is null ? ResolveChartAccents(slide, chart.Chart) : chart.Chart, chart.Protected);
        }

        private BrowserWorkbookChart ResolveChartAccents(Slide slide, BrowserWorkbookChart chart) =>
            chart.Series.Any(series => series.SchemeAccent is not null) ? chart with
            {
                Series = Array.ConvertAll(chart.Series, series => series.SchemeAccent is { } accent
                    ? series with { Color = ResolveChartAccent(slide, accent) }
                    : series)
            } : chart;

        private string? ResolveChartAccent(Slide slide, string accent)
        {
            var color = ThemeColor(slide, accent);
            var rgb = color?.Name == A + "srgbClr" ? (string?)color.Attribute("val")
                : color?.Name == A + "sysClr" ? (string?)color.Attribute("lastClr")
                : null;
            return color?.HasElements == false && IsRgb(rgb) ? "#" + rgb!.ToLowerInvariant() : null;
        }

        private SlideChartCache? ReadSlideChartPart(string path)
        {
            if (!_zip.Contains(path) || _zip.PartLength(path) > BrowserWorkbookCharts.MaxDrawingPartBytes)
                return null;
            try
            {
                var root = _zip.ReadXml(path, _slideChartBudget, Limits.MaxXmlDepth).Root;
                return root is not null && BrowserWorkbookCharts.ReadSlideCache(root) is { } chart
                    ? new(chart, root.Element(SlideChartNamespace + "protection") is not null)
                    : null;
            }
            catch (Exception error) when (error is InvalidDataException or IOException or XmlException
                or ArgumentException or FormatException or InvalidOperationException or NotSupportedException)
            {
                return null;
            }
        }
    }
}
