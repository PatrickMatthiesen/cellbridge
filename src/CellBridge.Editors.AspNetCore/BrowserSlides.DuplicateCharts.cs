using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private const string ChartContentType = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
        private readonly List<(string Path, ReadOnlyMemory<byte> Data)> _copiedChartWorkbooks = [];

        private Dictionary<string, string> CopySlideCharts(Slide source)
        {
            var copies = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var chartNumber = 1;
            var workbookNumber = 1;
            foreach (var reference in source.Tree.Document!.Root!.Descendants(SlideChartNamespace + "chart"))
            {
                if (reference.Parent?.Parent?.Parent is not { } frame ||
                    !OnlyAttributes(reference, R + "id") ||
                    ReadChartFrame(source, frame) is not { } native || native.Reference != reference)
                    throw InvalidChartData();

                // ReadEditableChart checks the workbook's content type and contents. Its source part can end in .bin.
                using var chart = ReadEditableChart(source, frame, native);
                if (chart is null ||
                    chart.Chart.Root!.DescendantsAndSelf().Attributes().Count(attribute => attribute.Name.Namespace == R) != 1)
                    throw InvalidChartData();

                var chartPath = NextPart("charts/chart", ref chartNumber);
                var workbookPath = NextPart("embeddings/worksheet", ref workbookNumber, "xlsx");
                _budget.Charge(chart.Workbook.PackageBytes);
                var workbookBytes = new byte[chart.Workbook.PackageBytes];
                using (var stream = _zip.OpenPart(chart.WorkbookPath))
                    stream.ReadExactly(workbookBytes);
                _copiedChartWorkbooks.Add((workbookPath, workbookBytes));
                AddContentType(workbookPath, EmbeddedWorkbookType);

                var relationships = CopySlideXml(RelationshipsPath(chart.Path));
                relationships.Element(Relationships + "Relationship")!.SetAttributeValue("Target",
                    SlidePartUri(chartPath).MakeRelativeUri(SlidePartUri(workbookPath)).OriginalString);
                AddPart(RelationshipsPath(chartPath), relationships);

                var root = chart.Chart.Root!;
                root.Remove();
                AddPart(chartPath, root);
                AddContentType(chartPath, ChartContentType);
                copies.Add(chart.Path, chartPath);
            }
            return copies;
        }
    }
}
