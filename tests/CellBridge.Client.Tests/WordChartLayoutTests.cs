using System.IO.Compression;
using System.Text;
using CellBridge.Client.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Tests;

public sealed class WordChartLayoutTests
{
    private const string ChartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private const string DrawingNamespace = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string Editable = "<w:p><w:r><w:t>Caption</w:t></w:r></w:p>";

    [Fact]
    public void ReadsCachedClusteredBarDataAndPreservesChartWhenTextChanges()
    {
        using var input = Package(Paragraph(Drawing()) + Editable, Chart());
        var view = WordEditingPackage.ReadView(input);
        var chart = Assert.IsType<WordChartLayout>(view.Layout.Blocks[0].Chart);
        Assert.True(view.Paragraphs[0].ReadOnly);
        Assert.Equal("bar", chart.Direction);
        Assert.Equal(["Aluminum", "Steel", "Brass"], chart.Categories);
        Assert.Equal(["Dry", "Frosted"], chart.Series.Select(series => series.Name));
        Assert.Equal("#16777D", chart.Series[0].Color);
        Assert.Equal(new double?[] { 4.5, -2, 0 }, chart.Series[0].Values);
        Assert.Equal(new double?[] { 3, null, 2 }, chart.Series[1].Values);
        Assert.Equal(-2, chart.Min);
        Assert.Equal(6, chart.Max);
        Assert.Equal(1, chart.MajorUnit);
        Assert.Equal(600, chart.Width);
        Assert.Equal(240, chart.Height);
        Assert.Equal("center", chart.Align);
        Assert.Equal("Ring times", chart.Title);
        Assert.Equal("Dry and frosted comparisons", chart.Description);
        Assert.True(chart.ShowLegend);

        var paragraphs = view.Paragraphs;
        paragraphs[1] = paragraphs[1] with { Runs = [paragraphs[1].Runs[0] with { Text = "New caption" }] };
        input.Position = 0;
        using var edited = WordEditingPackage.Apply(input, paragraphs);
        var beforeParts = ReadChartEntries(input);
        var afterParts = ReadChartEntries(edited);
        Assert.Equal(beforeParts.Keys, afterParts.Keys);
        Assert.All(beforeParts, entry => Assert.Equal(entry.Value, afterParts[entry.Key]));
        edited.Position = 0;
        Assert.Equal("New caption", Assert.Single(WordEditingPackage.ReadView(edited).Paragraphs[1].Runs).Text);
    }

    [Fact]
    public void KeepsCategoryOrderForColumnChartAndReversesAnAscendingBarAxis()
    {
        var ascending = Chart().Replace("maxMin", "minMax", StringComparison.Ordinal);
        using var bar = Package(Paragraph(Drawing()), ascending);
        var horizontal = Assert.IsType<WordChartLayout>(Assert.Single(WordEditingPackage.ReadView(bar).Layout.Blocks).Chart);
        Assert.Equal(["Brass", "Steel", "Aluminum"], horizontal.Categories);
        Assert.Equal(new double?[] { 0, -2, 4.5 }, horizontal.Series[0].Values);

        using var col = Package(Paragraph(Drawing()), ascending.Replace("val=\"bar\"", "val=\"col\"", StringComparison.Ordinal));
        var vertical = Assert.IsType<WordChartLayout>(Assert.Single(WordEditingPackage.ReadView(col).Layout.Blocks).Chart);
        Assert.Equal("col", vertical.Direction);
        Assert.Equal(["Aluminum", "Steel", "Brass"], vertical.Categories);
    }

    [Fact]
    public void SkipsHiddenDeletedMixedAndExternalChartDrawings()
    {
        var drawing = Drawing();
        using var input = Package(string.Concat(
            Paragraph(Drawing(id: "missing")),
            Paragraph(Drawing(id: "external")),
            Paragraph(drawing.Replace("wp:inline", "wp:anchor", StringComparison.Ordinal)),
            Paragraph(drawing.Replace("<wp:docPr ", "<wp:docPr hidden=\"1\" ", StringComparison.Ordinal)),
            $"<w:p><w:pPr><w:pStyle w:val=\"HiddenStyle\"/></w:pPr><w:r>{drawing}</w:r></w:p>",
            $"<w:p><w:r><w:rPr><w:vanish/></w:rPr>{drawing}</w:r></w:p>",
            $"<w:p><w:del w:id=\"2\" w:author=\"A\"><w:r>{drawing}</w:r></w:del></w:p>",
            $"<w:p><w:r><w:t>Caption</w:t>{drawing}</w:r></w:p>",
            "<w:p><w:moveFromRangeStart w:id=\"4\"/></w:p>",
            Paragraph(drawing),
            "<w:p><w:moveFromRangeEnd w:id=\"4\"/></w:p>",
            "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r></w:p>",
            Paragraph(drawing),
            "<w:p><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>",
            Paragraph(drawing)), Chart());

        var blocks = WordEditingPackage.ReadView(input).Layout.Blocks;
        Assert.All(blocks[..^1], block => Assert.Null(block.Chart));
        Assert.NotNull(blocks[^1].Chart);
    }

    [Theory]
    [InlineData("val=\"clustered\"", "val=\"stacked\"")]
    [InlineData("c:barChart", "c:lineChart")]
    [InlineData("idx=\"2\"", "idx=\"1\"")]
    [InlineData("<c:v>-2</c:v>", "<c:v>INF</c:v>")]
    [InlineData("ptCount val=\"3\"", "ptCount val=\"100000\"")]
    [InlineData("<c:plotArea>", "<c:plotArea><c:lineChart/>")]
    [InlineData("<c:chart>", "<c:chart")]
    public void FallsBackForMalformedOrUnsupportedCaches(string original, string replacement)
    {
        using var input = Package(Paragraph(Drawing()) + Editable, Chart().Replace(original, replacement, StringComparison.Ordinal));

        var view = WordEditingPackage.ReadView(input);
        Assert.Null(view.Layout.Blocks[0].Chart);
        Assert.True(view.Paragraphs[0].ReadOnly);
        Assert.False(view.Paragraphs[1].ReadOnly);
    }

    [Fact]
    public void CapsChartPartSizeAndRepeatedDrawings()
    {
        using var oversized = Package(Paragraph(Drawing()), Chart() + "<!--" + new string('x', 128 * 1024) + "-->");
        Assert.Null(Assert.Single(WordEditingPackage.ReadView(oversized).Layout.Blocks).Chart);

        using var repeated = Package(string.Concat(Enumerable.Repeat(Paragraph(Drawing()), 30)), Chart());
        var blocks = WordEditingPackage.ReadView(repeated).Layout.Blocks;
        Assert.Equal(24, blocks.Count(block => block.Chart is not null));
        Assert.Null(blocks[^1].Chart);
    }

    private static string Paragraph(string drawing) => $"""<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r>{drawing}</w:r></w:p>""";

    private static string Drawing(string id = "rIdChart") => $$"""
        <w:drawing><wp:inline>
          <wp:extent cx="5715000" cy="2286000"/>
          <wp:docPr id="1" name="Chart" descr="Dry and frosted comparisons"/>
          <a:graphic><a:graphicData uri="{{ChartNamespace}}"><c:chart r:id="{{id}}"/></a:graphicData></a:graphic>
        </wp:inline></w:drawing>
        """;

    private static string Chart() => $$"""
        <c:chartSpace xmlns:c="{{ChartNamespace}}" xmlns:a="{{DrawingNamespace}}" xmlns:r="{{Relationships}}">
          <c:chart>
            <c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Ring times</a:t></a:r></a:p></c:rich></c:tx></c:title>
            <c:plotArea><c:barChart>
              <c:barDir val="bar"/><c:grouping val="clustered"/>
              {{Series(1, "Frosted", "<c:numLit><c:ptCount val=\"3\"/><c:pt idx=\"0\"><c:v>3</c:v></c:pt><c:pt idx=\"2\"><c:v>2</c:v></c:pt></c:numLit>")}}
              {{Series(0, "Dry", "<c:numRef><c:f>Measurements!$B$2:$B$4</c:f><c:numCache><c:ptCount val=\"3\"/><c:pt idx=\"2\"><c:v>0</c:v></c:pt><c:pt idx=\"0\"><c:v>4.5</c:v></c:pt><c:pt idx=\"1\"><c:v>-2</c:v></c:pt></c:numCache></c:numRef>")}}
            </c:barChart>
            <c:catAx><c:scaling><c:orientation val="maxMin"/></c:scaling></c:catAx>
            <c:valAx><c:scaling><c:max val="6"/><c:min val="-2"/></c:scaling><c:majorUnit val="1"/></c:valAx>
            </c:plotArea><c:legend/>
          </c:chart>
          <c:externalData r:id="chartWorkbook"><c:autoUpdate val="1"/></c:externalData>
        </c:chartSpace>
        """;

    private static string Series(int order, string name, string values) => $$"""
        <c:ser>
          <c:idx val="{{order}}"/><c:order val="{{order}}"/>
          <c:tx><c:strRef><c:f>Measurements!$B$1</c:f><c:strCache>
            <c:ptCount val="1"/><c:pt idx="0"><c:v>{{name}}</c:v></c:pt>
          </c:strCache></c:strRef></c:tx>
          <c:spPr><a:solidFill><a:srgbClr val="16777D"/></a:solidFill></c:spPr>
          <c:cat><c:strRef><c:f>Measurements!$A$2:$A$4</c:f><c:strCache>
            <c:ptCount val="3"/><c:pt idx="2"><c:v>Brass</c:v></c:pt>
            <c:pt idx="0"><c:v>Aluminum</c:v></c:pt><c:pt idx="1"><c:v>Steel</c:v></c:pt>
          </c:strCache></c:strRef></c:cat>
          <c:val>{{values}}</c:val>
        </c:ser>
        """;

    private static MemoryStream Package(string body, string chart)
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            Feed(main, $$"""
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                    xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                    xmlns:a="{{DrawingNamespace}}" xmlns:c="{{ChartNamespace}}" xmlns:r="{{Relationships}}">
                  <w:body>{{body}}</w:body>
                </w:document>
                """);
            Feed(main.AddNewPart<ChartPart>("rIdChart"), chart);
            Feed(main.AddNewPart<StyleDefinitionsPart>(), """
                <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:style w:type="paragraph" w:styleId="HiddenStyle"><w:rPr><w:webHidden/></w:rPr></w:style>
                </w:styles>
                """);
            var url = new Uri("https://example.invalid/chart.xml");
            main.AddExternalRelationship(Relationships + "/chart", url, "external");
            // Only the chart's cached data is needed even if the workbook points outside the package.
            ((ChartPart)main.GetPartById("rIdChart")).AddExternalRelationship(Relationships + "/package", url, "chartWorkbook");
        }
        stream.Position = 0;
        return stream;
    }

    private static void Feed(OpenXmlPart part, string xml)
    {
        using var data = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        part.FeedData(data);
    }

    private static Dictionary<string, byte[]> ReadChartEntries(Stream stream)
    {
        stream.Position = 0;
        using var zip = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        return zip.Entries.Where(entry => entry.FullName.Contains("/charts/", StringComparison.Ordinal))
            .OrderBy(entry => entry.FullName, StringComparer.Ordinal).ToDictionary(entry => entry.FullName, entry =>
            {
                using var data = entry.Open();
                using var bytes = new MemoryStream();
                data.CopyTo(bytes);
                return bytes.ToArray();
            }, StringComparer.Ordinal);
    }
}
