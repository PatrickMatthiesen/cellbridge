using System.Globalization;
using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.ExtendedProperties;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;

namespace CellBridge.WebDemo.Tests;

public sealed class WordFormattingTests
{
    private const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string EmphasisStyle = """
        <w:style w:type="character" w:styleId="Emphasis">
          <w:name w:val="Emphasis"/><w:rPr><w:i/></w:rPr>
        </w:style>
        """;

    [Fact]
    public void ApplyHighlightAndSpacingPreservesImportedPropertiesAndUnsupportedNeighbors()
    {
        using var input = ImportDocument("""
            <w:p><w:pPr><w:spacing w:before="80" w:line="420" w:lineRule="exact"/></w:pPr>
              <w:r><w:t>Fixed spacing</w:t></w:r>
            </w:p>
            <w:p>
              <w:pPr><w:keepNext/><w:spacing w:before="120" w:after="200" w:afterLines="50" w:line="276"/>
                <w:ind w:left="360"/><w:jc w:val="center"/>
              </w:pPr>
              <w:r><w:rPr><w:color w:val="4472C4" w:themeColor="accent1"/><w:highlight w:val="darkCyan"/>
                <w:u w:val="double"/><w:shd w:val="clear" w:fill="EEEEEE"/><w:lang w:val="da-DK"/>
              </w:rPr><w:t>Change some words</w:t></w:r>
              <w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>!</w:t></w:r>
            </w:p>
            <w:p><w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>
            <w:p><w:pPr><w:spacing w:after="60" w:line="400" w:lineRule="atLeast"/></w:pPr>
              <w:r><w:t>Minimum spacing</w:t></w:r>
            </w:p>
            """);
        using var originalStream = new MemoryStream(input.ToArray());
        using var original = OpenValidated(originalStream);
        var originalParagraphs = ReadParagraphs(original);
        var paragraphs = BrowserWord.Read(input);
        var target = paragraphs[1];
        var run = target.Runs[0];
        Assert.Null(paragraphs[0].LineSpacing);
        Assert.Equal("exact", paragraphs[0].LineRule);
        Assert.Equal(420, paragraphs[0].LineTwips);
        Assert.Equal(1.15, target.LineSpacing);
        Assert.Null(target.LineRule);
        Assert.Null(target.LineTwips);
        Assert.Equal("darkCyan", run.Highlight);
        Assert.True(paragraphs[2].ReadOnly);
        Assert.Null(paragraphs[3].LineSpacing);
        Assert.Equal("atLeast", paragraphs[3].LineRule);
        Assert.Equal(400, paragraphs[3].LineTwips);

        input.Position = 0;
        using var unchanged = BrowserWord.Apply(input, paragraphs);
        Assert.Equal(input.ToArray(), unchanged.ToArray());

        paragraphs[0] = paragraphs[0] with
        {
            LineRule = null, LineTwips = null, Runs = [paragraphs[0].Runs[0] with { Text = "Edited fixed spacing" }]
        };
        paragraphs[1] = target with
        {
            LineSpacing = 2,
            Runs = [run with { Text = "Change ", Highlight = null }, run with { Text = "some", Highlight = "lightGray" },
                run with { Text = " words", Highlight = "none" }, target.Runs[1]]
        };
        paragraphs[3] = paragraphs[3] with
        {
            LineRule = null, LineTwips = null, Runs = [paragraphs[3].Runs[0] with { Text = "Edited minimum spacing" }]
        };
        input.Position = 0;
        using var saved = BrowserWord.Apply(input, paragraphs);
        using var inspection = new MemoryStream(saved.ToArray());
        using var document = OpenValidated(inspection);
        var savedParagraphs = ReadParagraphs(document);
        Assert.Equal(originalParagraphs[0].ParagraphProperties!.OuterXml, savedParagraphs[0].ParagraphProperties!.OuterXml);
        Assert.Equal(originalParagraphs[3].ParagraphProperties!.OuterXml, savedParagraphs[3].ParagraphProperties!.OuterXml);
        Assert.Equal(originalParagraphs[2].OuterXml, savedParagraphs[2].OuterXml);
        Assert.Equal("Imported metadata", document.ExtendedFilePropertiesPart?.Properties?.GetFirstChild<Company>()?.Text);

        var properties = Assert.IsType<ParagraphProperties>(savedParagraphs[1].ParagraphProperties);
        var spacing = Assert.IsType<SpacingBetweenLines>(properties.SpacingBetweenLines);
        Assert.Equal("480", spacing.Line?.Value);
        Assert.Equal(LineSpacingRuleValues.Auto, spacing.LineRule?.Value);
        Assert.Equal("120", spacing.Before?.Value);
        Assert.Equal("200", spacing.After?.Value);
        Assert.Equal(50, spacing.AfterLines?.Value);
        Assert.Equal(originalParagraphs[1].ParagraphProperties!.ChildElements.Where(child => child is not SpacingBetweenLines)
            .Select(child => child.OuterXml), properties.ChildElements.Where(child => child is not SpacingBetweenLines).Select(child => child.OuterXml));

        var savedRuns = savedParagraphs[1].Elements<Run>().ToArray();
        var originalRunProperties = originalParagraphs[1].Elements<Run>().First().RunProperties!;
        Assert.Equal(new[] { "Change ", "some", " words", "!" }, savedRuns.Select(item => item.InnerText));
        Assert.Equal(new[] { HighlightColorValues.DarkCyan, HighlightColorValues.LightGray, HighlightColorValues.None, HighlightColorValues.Yellow },
            savedRuns.Select(item => item.RunProperties!.Highlight!.Val!.Value));
        foreach (var savedRun in savedRuns.Take(3))
            Assert.Equal(originalRunProperties.ChildElements.Where(child => child is not Highlight).Select(child => child.OuterXml),
                savedRun.RunProperties!.ChildElements.Where(child => child is not Highlight).Select(child => child.OuterXml));

        var reopened = BrowserWord.Read(saved)[1];
        Assert.Equal(2, reopened.LineSpacing);
        Assert.Equal(["darkCyan", "lightGray", "none", "yellow"], reopened.Runs.Select(item => item.Highlight));
    }

    [Theory]
    [InlineData(null, null, false)]
    [InlineData(null, null, true)]
    [InlineData("exact", 421, true)]
    [InlineData("atLeast", 403, true)]
    public void UndoSavedLineSpacingRestoresOriginalXml(string? rule, int? twips, bool hasBeforeAndAfter)
    {
        var beforeAndAfter = hasBeforeAndAfter ? " w:before=\"80\" w:after=\"60\" w:afterLines=\"50\"" : "";
        var line = twips?.ToString(CultureInfo.InvariantCulture);
        var lineAttributes = rule is null ? "" : $" w:line=\"{line}\" w:lineRule=\"{rule}\"";
        var spacingXml = hasBeforeAndAfter || rule is not null ? $"<w:spacing{beforeAndAfter}{lineAttributes}/>" : "";
        using var input = ImportDocument($"""
            <w:p><w:pPr>{spacingXml}<w:ind w:left="360"/></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>
            """);
        var original = Assert.Single(BrowserWord.Read(input));
        Assert.Null(original.LineSpacing);
        Assert.Equal(rule, original.LineRule);
        Assert.Equal(twips, original.LineTwips);

        input.Position = 0;
        using var saved = BrowserWord.Apply(input, [original with { LineSpacing = 2, LineRule = null, LineTwips = null }]);
        XNamespace word = WordNamespace;
        var savedSpacing = Assert.IsType<XElement>(ReadParagraphPropertiesXml(saved).Element(word + "spacing"));
        Assert.Equal("480", (string?)savedSpacing.Attribute(word + "line"));
        Assert.Equal("auto", (string?)savedSpacing.Attribute(word + "lineRule"));

        var undo = original with { LineRule = original.LineRule ?? "inherit" };
        var undoJson = JsonSerializer.Serialize(undo, JsonSerializerOptions.Web);
        saved.Position = 0;
        using var undone = BrowserWord.Apply(saved, [JsonSerializer.Deserialize<BrowserParagraph>(undoJson, JsonSerializerOptions.Web)!]);
        var properties = ReadParagraphPropertiesXml(undone);
        var spacing = properties.Element(word + "spacing");
        if (hasBeforeAndAfter)
        {
            Assert.NotNull(spacing);
            Assert.Equal(line, (string?)spacing.Attribute(word + "line"));
            Assert.Equal(rule, (string?)spacing.Attribute(word + "lineRule"));
            Assert.Equal("80", (string?)spacing.Attribute(word + "before"));
            Assert.Equal("60", (string?)spacing.Attribute(word + "after"));
            Assert.Equal("50", (string?)spacing.Attribute(word + "afterLines"));
        }
        else
        {
            Assert.Null(spacing);
        }
        var originalIndentation = Assert.IsType<XElement>(ReadParagraphPropertiesXml(input).Element(word + "ind"));
        Assert.True(XNode.DeepEquals(originalIndentation, properties.Element(word + "ind")));
        undone.Position = 0;
        using var inspection = OpenValidated(undone);
    }

    [Theory]
    [InlineData(1, "240", "green")]
    [InlineData(1.15, "276", "cyan")]
    [InlineData(1.5, "360", "magenta")]
    [InlineData(2, "480", "darkYellow")]
    public void JsonFormattingInsertsPropertiesInOpenXmlOrder(double multiple, string line, string color)
    {
        using var input = ImportDocument("""
            <w:p><w:pPr><w:ind w:left="360"/><w:jc w:val="center"/></w:pPr>
              <w:r><w:rPr><w:u w:val="single"/><w:lang w:val="en-GB"/></w:rPr><w:t>Text</w:t></w:r>
            </w:p>
            """);
        var json = $$"""
            { "source": 0, "style": "normal", "align": "center", "lineSpacing": {{JsonSerializer.Serialize(multiple)}},
              "runs": [{ "text": "Text", "underline": true, "sourceRun": 0, "highlight": "{{color}}" }] }
            """;
        var edit = JsonSerializer.Deserialize<BrowserParagraph>(json, JsonSerializerOptions.Web)!;
        using var saved = BrowserWord.Apply(input, [edit]);
        using var document = OpenValidated(saved);
        var paragraph = Assert.Single(ReadParagraphs(document));
        Assert.Equal(line, paragraph.ParagraphProperties?.SpacingBetweenLines?.Line?.Value);
        Assert.Equal(LineSpacingRuleValues.Auto, paragraph.ParagraphProperties?.SpacingBetweenLines?.LineRule?.Value);
        Assert.Equal(color, Assert.Single(paragraph.Elements<Run>()).RunProperties?.Highlight?.Val?.InnerText);
    }

    [Fact]
    public void ImportedCharacterStyleHighlightIsIgnoredAndPreservedOnSave()
    {
        using var input = ImportDocument("""
            <w:p>
              <w:r><w:rPr><w:rStyle w:val="DerivedYellow"/></w:rPr><w:t>Text</w:t></w:r>
              <w:r><w:rPr><w:rStyle w:val="DerivedYellow"/><w:highlight w:val="green"/></w:rPr><w:t>Green</w:t></w:r>
              <w:r><w:rPr><w:rStyle w:val="DerivedYellow"/><w:highlight w:val="none"/></w:rPr><w:t>None</w:t></w:r>
            </w:p>
            """, """
            <w:style w:type="character" w:styleId="Yellow">
              <w:name w:val="Yellow"/><w:rPr><w:highlight w:val="yellow"/></w:rPr>
            </w:style>
            <w:style w:type="character" w:styleId="DerivedYellow">
              <w:name w:val="Derived Yellow"/><w:basedOn w:val="Yellow"/>
            </w:style>
            """);
        var paragraph = Assert.Single(BrowserWord.Read(input));
        Assert.False(paragraph.ReadOnly);
        Assert.Equal([null, "green", "none"], paragraph.Runs.Select(run => run.Highlight));
        var projectedRun = JsonSerializer.SerializeToElement(paragraph.Runs[0], JsonSerializerOptions.Web);
        Assert.False(projectedRun.TryGetProperty("inheritedHighlight", out _));

        input.Position = 0;
        using var saved = BrowserWord.Apply(input, [paragraph with
        {
            Runs = [paragraph.Runs[0] with { Text = "Edited" }, paragraph.Runs[1], paragraph.Runs[2]]
        }]);
        var reopened = Assert.Single(BrowserWord.Read(saved));
        Assert.Equal("Edited", reopened.Runs[0].Text);
        Assert.Equal([null, "green", "none"], reopened.Runs.Select(run => run.Highlight));

        using var originalPackage = WordprocessingDocument.Open(input, isEditable: false);
        using var savedPackage = WordprocessingDocument.Open(saved, isEditable: false);
        using var originalStyles = new StreamReader(originalPackage.MainDocumentPart!.StyleDefinitionsPart!.GetStream());
        using var savedStyles = new StreamReader(savedPackage.MainDocumentPart!.StyleDefinitionsPart!.GetStream());
        var originalStylesXml = originalStyles.ReadToEnd();
        XNamespace word = WordNamespace;
        var styleHighlight = Assert.Single(XDocument.Parse(originalStylesXml).Descendants(word + "highlight"));
        Assert.Equal("yellow", (string?)styleHighlight.Attribute(word + "val"));
        Assert.Equal(originalStylesXml, savedStyles.ReadToEnd());
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(savedPackage.MainDocumentPart));
    }

    [Theory]
    [InlineData(null, "green")]
    [InlineData(null, "none")]
    [InlineData("none", "green")]
    public void UndoSavedHighlightRestoresOriginalXml(string? originalHighlight, string appliedHighlight)
    {
        var directHighlight = originalHighlight is null ? "" : $"""<w:highlight w:val="{originalHighlight}"/>""";
        using var input = ImportDocument($"""
            <w:p><w:r><w:rPr><w:rStyle w:val="Emphasis"/>{directHighlight}
              <w:lang w:val="en-GB"/></w:rPr><w:t>Text</w:t></w:r></w:p>
            """, EmphasisStyle);
        AssertRunHighlight(input, originalHighlight);
        input.Position = 0;
        var original = Assert.Single(BrowserWord.Read(input));
        var originalRun = Assert.Single(original.Runs);
        Assert.Equal(originalHighlight, originalRun.Highlight);

        input.Position = 0;
        using var saved = BrowserWord.Apply(input, [original with { Runs = [originalRun with { Highlight = appliedHighlight }] }]);
        AssertRunHighlight(saved, appliedHighlight);

        saved.Position = 0;
        var reopened = Assert.Single(BrowserWord.Read(saved));
        var savedRun = Assert.Single(reopened.Runs);
        Assert.Equal(appliedHighlight, savedRun.Highlight);

        var undo = JsonSerializer.Deserialize<BrowserParagraph>($$"""
            { "source": 0, "style": "normal", "align": "left",
              "runs": [{ "text": "Text", "sourceRun": 0, "highlight": "{{originalHighlight ?? "inherit"}}" }] }
            """, JsonSerializerOptions.Web)!;
        saved.Position = 0;
        using var undone = BrowserWord.Apply(saved, [undo]);
        AssertRunHighlight(undone, originalHighlight);

        undone.Position = 0;
        var restoredRun = Assert.Single(Assert.Single(BrowserWord.Read(undone)).Runs);
        Assert.Equal(originalRun, restoredRun);

        static void AssertRunHighlight(Stream stream, string? expected)
        {
            using var document = OpenValidated(stream);
            var paragraph = Assert.Single(ReadParagraphs(document));
            var properties = Assert.IsType<RunProperties>(Assert.Single(paragraph.Elements<Run>()).RunProperties);
            Assert.Equal("Emphasis", properties.RunStyle?.Val?.Value);
            Assert.Equal("en-GB", properties.Languages?.Val?.Value);
            if (expected is null)
                Assert.Null(properties.Highlight);
            else
                Assert.Equal(expected, properties.Highlight?.Val?.InnerText);
        }
    }

    [Theory]
    [InlineData("red")]
    [InlineData("none")]
    public void ApplyOmittedJsonFormattingPreservesSourcePropertiesDuringTextEdit(string highlight)
    {
        using var input = ImportDocument($"""
            <w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr>
              <w:r><w:rPr><w:rStyle w:val="Emphasis"/><w:highlight w:val="{highlight}"/></w:rPr><w:t>Original text</w:t></w:r>
            </w:p>
            """, EmphasisStyle);
        var edit = JsonSerializer.Deserialize<BrowserParagraph>("""
            { "source": 0, "style": "normal", "align": "left", "runs": [{ "text": "Edited text", "sourceRun": 0 }] }
            """, JsonSerializerOptions.Web)!;
        using var saved = BrowserWord.Apply(input, [edit]);
        using var document = OpenValidated(saved);
        var paragraph = Assert.Single(ReadParagraphs(document));
        Assert.Equal("360", paragraph.ParagraphProperties?.SpacingBetweenLines?.Line?.Value);
        Assert.Equal(LineSpacingRuleValues.Auto, paragraph.ParagraphProperties?.SpacingBetweenLines?.LineRule?.Value);
        var run = Assert.Single(paragraph.Elements<Run>());
        Assert.Equal("Edited text", run.InnerText);
        Assert.Equal(highlight, run.RunProperties?.Highlight?.Val?.InnerText);
        Assert.Equal("Emphasis", run.RunProperties?.RunStyle?.Val?.Value);
    }

    [Theory]
    [InlineData("#ffff00", null)]
    [InlineData("Yellow", null)]
    [InlineData("", null)]
    [InlineData(null, 0d)]
    [InlineData(null, -1d)]
    [InlineData(null, 0.0001)]
    [InlineData(null, double.NaN)]
    [InlineData(null, double.PositiveInfinity)]
    [InlineData(null, double.MaxValue)]
    public void ApplyRejectsInvalidFormatting(string? highlight, double? multiple)
    {
        using var input = ImportDocument("<w:p><w:r><w:t>Text</w:t></w:r></w:p>");
        var edit = new BrowserParagraph(0, "normal", "left", [new("Text", SourceRun: 0, Highlight: highlight)], LineSpacing: multiple);
        Assert.Throws<InvalidDataException>(() => BrowserWord.Apply(input, [edit]));
    }

    [Theory]
    [InlineData(null, 420, null)]
    [InlineData("auto", null, 2d)]
    [InlineData("inherit", 420, null)]
    [InlineData("inherit", null, 2d)]
    [InlineData("exact", 420, 2d)]
    [InlineData("exact", null, null)]
    [InlineData("exact", 0, null)]
    [InlineData("atLeast", -1, null)]
    [InlineData("atleast", 420, null)]
    public void ApplyRejectsInvalidLineSpacingFields(string? rule, int? twips, double? multiple)
    {
        using var input = ImportDocument("<w:p><w:r><w:t>Text</w:t></w:r></w:p>");
        var edit = new BrowserParagraph(0, "normal", "left", [new("Text", SourceRun: 0)],
            LineSpacing: multiple, LineRule: rule, LineTwips: twips);
        Assert.Throws<InvalidDataException>(() => BrowserWord.Apply(input, [edit]));
    }

    [Theory]
    [InlineData("blue", "none")]
    [InlineData("none", "inherit")]
    public void ApplyRejectsFormattingChangesToTrackedParagraphAndAcceptsOmittedFormatting(string original, string changed)
    {
        using var input = ImportDocument($"""
            <w:p><w:pPr><w:spacing w:line="276" w:lineRule="auto"/></w:pPr>
              <w:ins w:id="1" w:author="Author"><w:r><w:rPr><w:rStyle w:val="Emphasis"/>
                <w:highlight w:val="{original}"/></w:rPr><w:t>Tracked</w:t></w:r></w:ins>
            </w:p>
            <w:p><w:r><w:t>Editable</w:t></w:r></w:p>
            """, EmphasisStyle);
        var paragraphs = BrowserWord.Read(input);
        var paragraph = paragraphs[0];
        var run = Assert.Single(paragraph.Runs);
        Assert.True(paragraph.ReadOnly);
        Assert.Equal(1.15, paragraph.LineSpacing);
        Assert.Equal(original, run.Highlight);

        input.Position = 0;
        var editable = paragraphs[1];
        Assert.Throws<InvalidDataException>(() => BrowserWord.Apply(input, [paragraph with { LineSpacing = 2 }, editable]));
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWord.Apply(input, [paragraph with { Runs = [run with { Highlight = changed }] }, editable]));
        input.Position = 0;
        using var echoed = BrowserWord.Apply(input, paragraphs);
        Assert.Equal(input.ToArray(), echoed.ToArray());
        input.Position = 0;
        var omitted = paragraph with { LineSpacing = null, Runs = [run with { Highlight = null }] };
        using var saved = BrowserWord.Apply(input, [omitted, editable with { Runs = [editable.Runs[0] with { Text = "Edited" }] }]);
        using var document = OpenValidated(saved);
        var savedParagraphs = ReadParagraphs(document);
        var trackedRun = Assert.Single(savedParagraphs[0].Descendants<Run>());
        Assert.Equal(original, trackedRun.RunProperties?.Highlight?.Val?.InnerText);
        Assert.Equal("Emphasis", trackedRun.RunProperties?.RunStyle?.Val?.Value);
        Assert.Equal("Edited", savedParagraphs[1].InnerText);
    }

    [Fact]
    public void ApplyRejectsChangesToTrackedFixedLineSpacing()
    {
        using var input = ImportDocument("""
            <w:p><w:pPr><w:spacing w:line="420" w:lineRule="exact"/></w:pPr>
              <w:ins w:id="1" w:author="Author"><w:r><w:t>Tracked</w:t></w:r></w:ins>
            </w:p>
            """);
        var paragraph = Assert.Single(BrowserWord.Read(input));
        Assert.True(paragraph.ReadOnly);
        Assert.Null(paragraph.LineSpacing);
        Assert.Equal("exact", paragraph.LineRule);
        Assert.Equal(420, paragraph.LineTwips);

        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWord.Apply(input, [paragraph with { LineRule = "inherit", LineTwips = null }]));
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWord.Apply(input, [paragraph with { LineRule = "atLeast" }]));
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWord.Apply(input, [paragraph with { LineTwips = 360 }]));

        input.Position = 0;
        using var echoed = BrowserWord.Apply(input, [paragraph]);
        Assert.Equal(input.ToArray(), echoed.ToArray());
        input.Position = 0;
        using var omitted = BrowserWord.Apply(input, [paragraph with { LineRule = null, LineTwips = null }]);
        Assert.Equal(input.ToArray(), omitted.ToArray());
    }

    private static WordprocessingDocument OpenValidated(Stream stream)
    {
        var package = WordprocessingDocument.Open(stream, isEditable: false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(package).Select(error => error.Description));
        return package;
    }

    private static Paragraph[] ReadParagraphs(WordprocessingDocument package) =>
        Assert.IsType<Body>(package.MainDocumentPart?.Document?.Body).Elements<Paragraph>().ToArray();

    private static XElement ReadParagraphPropertiesXml(Stream stream)
    {
        stream.Position = 0;
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        using var documentXml = archive.GetEntry("word/document.xml")!.Open();
        return Assert.Single(XDocument.Load(documentXml).Descendants(XName.Get("pPr", WordNamespace)));
    }

    private static MemoryStream ImportDocument(string bodyXml, string? stylesXml = null)
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new Document(new Body($"""
                <w:body xmlns:w="{WordNamespace}">{bodyXml}</w:body>
                """));
            if (stylesXml is not null)
            {
                main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles($"""
                    <w:styles xmlns:w="{WordNamespace}">{stylesXml}</w:styles>
                    """);
            }
            document.AddExtendedFilePropertiesPart().Properties = new Properties(new Company("Imported metadata"));
        }
        stream.Position = 0;
        return stream;
    }
}
