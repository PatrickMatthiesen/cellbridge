using System.Text;
using CellBridge.Client.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;

namespace CellBridge.Client.Tests;

public sealed class WordParagraphLayoutTests
{
    private const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    [Fact]
    public void MergesDirectPropertiesWithParagraphStylesAndDocumentDefaults()
    {
        using var package = CreatePackage("""
            <w:p><w:pPr><w:pStyle w:val="Child"/><w:pageBreakBefore w:val="0"/>
              <w:pBdr><w:bottom w:val="none"/></w:pBdr><w:spacing w:before="0"/>
              <w:ind w:start="-40" w:hanging="60"/><w:rPr><w:sz w:val="60"/></w:rPr>
            </w:pPr><w:r><w:t>Child</w:t></w:r></w:p>
            <w:p><w:r><w:t>Default</w:t></w:r></w:p>
            """, """
            <w:docDefaults>
              <w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>
              <w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="300" w:lineRule="auto"/></w:pPr></w:pPrDefault>
            </w:docDefaults>
            <w:style w:type="paragraph" w:styleId="Normal" w:default="1">
              <w:pPr><w:spacing w:before="80"/></w:pPr>
            </w:style>
            <w:style w:type="paragraph" w:styleId="Base">
              <w:basedOn w:val="Normal"/>
              <w:pPr><w:pageBreakBefore/><w:pBdr>
                <w:top w:val="single" w:sz="8" w:color="ABCDEF" w:space="2"/>
                <w:bottom w:val="single" w:sz="8" w:color="112233"/>
              </w:pBdr><w:shd w:val="clear" w:fill="EEDDFF"/>
              <w:ind w:left="240" w:right="160" w:firstLine="100"/></w:pPr>
              <w:rPr><w:b/><w:i/><w:color w:val="AABB22"/></w:rPr>
            </w:style>
            <w:style w:type="paragraph" w:styleId="Child">
              <w:basedOn w:val="Base"/>
              <w:pPr><w:pBdr><w:left w:val="single" w:sz="12" w:color="auto" w:space="3"/></w:pBdr></w:pPr>
              <w:rPr><w:rFonts w:eastAsia="MS Gothic"/><w:b w:val="false"/></w:rPr>
            </w:style>
            """);

        var blocks = WordEditingPackage.ReadView(package).Layout.Blocks;

        Assert.Equal(new WordParagraphLayout(0, 6, -2, 8, -3, "#eeddff",
            new WordParagraphBorder(1, "#abcdef", 2), null, new WordParagraphBorder(1.5, "#000000", 3),
            "Calibri", 11, "#aabb22", false, true, 1.25, false,
            Inherited: new WordParagraphGeometry(4, 6, 12, 8, true, LineHeight: 1.25),
            StyleId: "Child", CanApplyStyle: true), blocks[0].Paragraph);
        Assert.Equal(new WordParagraphLayout(4, 6, null, null, null, null, null, null, null,
            "Calibri", 11, null, false, false, 1.25, false, StyleId: "Normal", CanApplyStyle: true), blocks[1].Paragraph);
    }

    [Fact]
    public void ProjectsInheritedExactSpacingAndKeepsDirectLineSpacingInTheEditProjection()
    {
        using var package = CreatePackage("""
            <w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr><w:r><w:t>Exact</w:t></w:r></w:p>
            <w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:t>Multiple</w:t></w:r></w:p>
            <w:p><w:pPr><w:spacing w:lineRule="atLeast"/></w:pPr><w:r><w:t>Minimum</w:t></w:r></w:p>
            """, """
            <w:style w:type="paragraph" w:styleId="Normal" w:default="1">
              <w:pPr><w:pageBreakBefore/><w:spacing w:after="80" w:line="320" w:lineRule="exact"/></w:pPr>
            </w:style>
            """);
        var original = package.ToArray();

        var view = WordEditingPackage.ReadView(package);
        var blocks = view.Layout.Blocks;

        Assert.Equal(16, blocks[0].Paragraph!.ExactLineHeight);
        Assert.Null(blocks[0].Paragraph!.LineHeight);
        Assert.True(blocks[0].Paragraph!.BreakBefore);
        Assert.Null(view.Paragraphs[0].LineSpacing);
        Assert.Null(view.Paragraphs[0].LineTwips);
        Assert.Equal(1.5, view.Paragraphs[1].LineSpacing);
        Assert.Null(blocks[1].Paragraph!.LineHeight);
        Assert.Null(blocks[1].Paragraph!.ExactLineHeight);
        Assert.Equal(16, blocks[1].Paragraph!.Inherited!.ExactLineHeight);
        Assert.Null(blocks[2].Paragraph!.LineHeight);
        Assert.Null(blocks[2].Paragraph!.ExactLineHeight);
        Assert.Equal(16, blocks[2].Paragraph!.MinimumLineHeight);
        Assert.Equal(WordParagraphSettingLocks.Line, view.Paragraphs[2].SettingLocks);

        package.Position = 0;
        using var unchanged = WordEditingPackage.Apply(package, view.Paragraphs);
        Assert.Equal(original, unchanged.ToArray());
    }

    [Fact]
    public void StopsStyleCyclesAndHonorsExplicitShadingRemoval()
    {
        using var package = CreatePackage("""
            <w:p><w:pPr><w:pStyle w:val="A"/><w:shd w:val="nil" w:fill="FFFFFF"/></w:pPr>
              <w:r><w:t>Cycle</w:t></w:r>
            </w:p>
            <w:p><w:r><w:t>Plain</w:t></w:r></w:p>
            """, """
            <w:style w:type="paragraph" w:styleId="A"><w:basedOn w:val="B"/></w:style>
            <w:style w:type="paragraph" w:styleId="B">
              <w:basedOn w:val="A"/><w:pPr><w:shd w:val="clear" w:fill="112233"/>
              <w:spacing w:before="100"/></w:pPr>
            </w:style>
            """);

        var blocks = WordEditingPackage.ReadView(package).Layout.Blocks;

        Assert.Equal(5, blocks[0].Paragraph!.Before);
        Assert.Null(blocks[0].Paragraph!.Fill);
        Assert.Null(blocks[1].Paragraph);
    }

    [Fact]
    public void ParagraphSettingsRoundTripAndClearToStyleWithoutRemovingImportedFormatting()
    {
        using var input = CreatePackage("""
            <w:p><w:pPr><w:pStyle w:val="Custom"/><w:keepNext/>
              <w:pageBreakBefore w:val="0"/><w:spacing w:before="240" w:after="60" w:afterLines="100"
                w:line="360" w:lineRule="auto"/><w:ind w:left="-80" w:hanging="60"/>
            </w:pPr><w:r><w:t>Layout</w:t></w:r></w:p>
            """, """
            <w:style w:type="paragraph" w:styleId="Custom">
              <w:pPr><w:pageBreakBefore/><w:spacing w:before="100" w:line="320" w:lineRule="atLeast"/>
                <w:ind w:left="240" w:right="80"/></w:pPr>
            </w:style>
            """);
        var view = WordEditingPackage.ReadView(input);
        var paragraph = Assert.Single(view.Paragraphs);
        Assert.False(paragraph.ReadOnly);
        Assert.Equal(new WordParagraphSettings(BeforeTwips: 240, LeftTwips: -80, PageBreakBefore: false), paragraph.Settings);
        Assert.Equal(WordParagraphSettingLocks.After, paragraph.SettingLocks);
        Assert.Equal(new WordParagraphGeometry(5, null, 12, 4, true, MinimumLineHeight: 16),
            view.Layout.Blocks[0].Paragraph?.Inherited);

        input.Position = 0;
        using var saved = WordEditingPackage.Apply(input, [paragraph with
        {
            Settings = new WordParagraphSettings(BeforeTwips: 135, LeftTwips: 360, RightTwips: -40, PageBreakBefore: true),
            LineSpacing = null, LineRule = "exact", LineTwips = 410
        }]);
        var reopened = Assert.Single(WordEditingPackage.Read(saved));
        Assert.Equal(new WordParagraphSettings(135, null, 360, -40, true), reopened.Settings);
        Assert.Equal("exact", reopened.LineRule);
        Assert.Equal(410, reopened.LineTwips);

        saved.Position = 0;
        using var cleared = WordEditingPackage.Apply(saved, [reopened with { Settings = new(), LineRule = "inherit", LineTwips = null }]);
        var clearedView = WordEditingPackage.ReadView(cleared);
        Assert.Null(Assert.Single(clearedView.Paragraphs).Settings);
        var layout = Assert.IsType<WordParagraphLayout>(clearedView.Layout.Blocks[0].Paragraph);
        Assert.Equal(5, layout.Before);
        Assert.Equal(12, layout.Left);
        Assert.Equal(4, layout.Right);
        Assert.Equal(16, layout.MinimumLineHeight);
        Assert.True(layout.BreakBefore);

        cleared.Position = 0;
        using var document = WordprocessingDocument.Open(cleared, isEditable: false);
        var props = Assert.Single(document.MainDocumentPart!.Document!.Body!.Descendants<ParagraphProperties>());
        Assert.Equal("Custom", props.ParagraphStyleId?.Val?.Value);
        Assert.NotNull(props.KeepNext);
        Assert.Null(props.PageBreakBefore);
        Assert.Equal("60", props.Indentation?.Hanging?.Value);
        Assert.Equal("60", props.SpacingBetweenLines?.After?.Value);
        Assert.Equal(100, props.SpacingBetweenLines?.AfterLines?.Value);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document));
    }

    [Fact]
    public void PageBreakSplitReopensAsParagraphPropertyWithOriginalStyleAndTextMarks()
    {
        using var input = CreatePackage("""
            <w:p><w:pPr><w:pStyle w:val="Custom"/><w:keepLines/><w:spacing w:after="140"/>
              <w:ind w:left="160" w:hanging="20"/></w:pPr>
              <w:r><w:rPr><w:b/><w:highlight w:val="yellow"/></w:rPr><w:t>First</w:t></w:r></w:p>
            """, """
            <w:style w:type="paragraph" w:styleId="Custom">
              <w:pPr><w:spacing w:before="120"/></w:pPr><w:rPr><w:rFonts w:ascii="Georgia"/></w:rPr>
            </w:style>
            """);
        var paragraph = Assert.Single(WordEditingPackage.Read(input));
        var run = Assert.Single(paragraph.Runs);
        input.Position = 0;
        using var saved = WordEditingPackage.Apply(input, [
            paragraph with { Runs = [run with { Text = "Fi" }] },
            paragraph with
            {
                Source = null, SplitFrom = 0, Runs = [run with { Text = "rst", SourceRun = null }],
                Settings = paragraph.Settings! with { PageBreakBefore = true }
            }
        ]);
        var view = WordEditingPackage.ReadView(saved);
        Assert.Collection(view.Paragraphs,
            first => Assert.Equal("Fi", Assert.Single(first.Runs).Text),
            second =>
            {
                Assert.Equal(run with { Text = "rst" }, Assert.Single(second.Runs));
                Assert.True(second.Settings?.PageBreakBefore);
            });
        Assert.Equal("Georgia", view.Layout.Blocks[1].Paragraph?.Font);
        Assert.Equal(6, view.Layout.Blocks[1].Paragraph?.Before);
        Assert.True(view.Layout.Blocks[1].Paragraph?.BreakBefore);

        saved.Position = 0;
        using var document = WordprocessingDocument.Open(saved, isEditable: false);
        var body = document.MainDocumentPart!.Document!.Body!;
        var props = body.Descendants<ParagraphProperties>().ToArray();
        Assert.Null(props[0].PageBreakBefore);
        Assert.NotNull(props[1].PageBreakBefore);
        Assert.NotNull(props[1].KeepLines);
        Assert.Equal("20", props[1].Indentation?.Hanging?.Value);
        Assert.Empty(body.Descendants<Break>());
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document));
    }

    private static MemoryStream CreatePackage(string body, string styles)
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            using var documentXml = new MemoryStream(Encoding.UTF8.GetBytes(
                $"<w:document xmlns:w=\"{WordNamespace}\"><w:body>{body}</w:body></w:document>"));
            main.FeedData(documentXml);
            using var stylesXml = new MemoryStream(Encoding.UTF8.GetBytes(
                $"<w:styles xmlns:w=\"{WordNamespace}\">{styles}</w:styles>"));
            main.AddNewPart<StyleDefinitionsPart>().FeedData(stylesXml);
        }
        stream.Position = 0;
        return stream;
    }
}
