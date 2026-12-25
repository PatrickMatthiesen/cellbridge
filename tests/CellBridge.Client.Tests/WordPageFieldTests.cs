using System.Text;
using CellBridge.Client.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Tests;

public sealed class WordPageFieldTests
{
    private const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string RelationshipsNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string Prefix = "<w:r><w:t xml:space=\"preserve\">Page </w:t></w:r>";

    [Fact]
    public void ProjectsComplexFieldsInPageStoriesAndKeepsCachedXmlAfterABodyEdit()
    {
        var pageField = Field(" PAGE ", """<w:r><w:rPr><w:rStyle w:val="Visible"/></w:rPr><w:t>1</w:t></w:r>""");
        const string pageCount = """
            <w:r><w:fldChar w:fldCharType="begin" w:fldLock="false" w:dirty="true"/></w:r>
            <w:r><w:instrText xml:space="preserve"> NUM</w:instrText></w:r>
            <w:r><w:instrText xml:space="preserve">PAGES </w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:r><w:rPr><w:b/></w:rPr><w:t>1</w:t></w:r>
            <w:r><w:t>7</w:t></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
            """;
        const string simple = """<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>17</w:t></w:r></w:fldSimple>""";
        const string middle = """<w:r><w:t xml:space="preserve"> of </w:t></w:r>""";
        var footer = $"""
            <w:p><w:pPr><w:pStyle w:val="Story"/></w:pPr>
              <w:r><w:t>Report</w:t><w:tab/></w:r>{Prefix}{pageField}{middle}{pageCount}
              <w:r><w:t xml:space="preserve"> end</w:t></w:r>
            </w:p>
            """;
        using var package = CreatePackage(footer,
            header: $"<w:p>{Prefix}{pageField}{middle}{simple}</w:p>",
            body: $"<w:p>{Prefix}{pageField}</w:p><w:p><w:r><w:t>Draft</w:t></w:r></w:p>",
            numbering: """<w:pgNumType w:fmt="decimal" w:start="1"/>""");
        var originalFooter = ReadFooter(package);

        var view = WordEditingPackage.ReadView(package);
        var page = Assert.IsType<WordPageLayout>(view.Layout.Page);
        Assert.Equal("Page \f of \v", Assert.Single(page.Header).Text);
        var line = Assert.Single(page.Footer);
        Assert.Equal("Report\tPage \f of \v end", line.Text);
        Assert.Equal("right", line.Align);
        Assert.Equal(9, line.Paragraph!.Size);
        Assert.True(view.Paragraphs[0].ReadOnly);
        Assert.Equal("Page 1", Assert.Single(view.Paragraphs[0].Runs).Text);

        var editable = view.Paragraphs[1];
        view.Paragraphs[1] = editable with { Runs = [Assert.Single(editable.Runs) with { Text = "Final" }] };
        package.Position = 0;
        using var saved = WordEditingPackage.Apply(package, view.Paragraphs);
        Assert.Equal(originalFooter, ReadFooter(saved));
        var savedView = WordEditingPackage.ReadView(saved);
        Assert.Equal("Final", Assert.Single(savedView.Paragraphs[1].Runs).Text);
        Assert.Equal(line, Assert.Single(savedView.Layout.Page!.Footer));
    }

    [Theory]
    [InlineData(" PAGE \\* ROMAN ", "1")]
    [InlineData(" PAGE \\* MERGEFORMAT ", "1")]
    [InlineData(" SECTIONPAGES ", "1")]
    [InlineData(" NUMPAGES ", "01")]
    [InlineData(" PAGE ", "IV")]
    [InlineData(" PAGE ", "1.0")]
    [InlineData(" PAGE ", " 1 ")]
    public void LeavesUnsupportedInstructionsAndResultsCached(string instruction, string cached)
    {
        using var package = CreatePackage($"<w:p>{Prefix}{Field(instruction, $"<w:r><w:t>{cached}</w:t></w:r>")}</w:p>");
        Assert.Equal("Page " + cached, Assert.Single(WordEditingPackage.ReadView(package).Layout.Page!.Footer).Text);
    }

    [Theory]
    [InlineData("""<w:pgNumType w:fmt="upperRoman"/>""")]
    [InlineData("""<w:pgNumType w:start="4"/>""")]
    [InlineData("""<w:pgNumType w:chapStyle="1"/>""")]
    public void KeepsCachedValuesWithCustomSectionNumbering(string numbering)
    {
        var field = Field(" PAGE ", "<w:r><w:t>4</w:t></w:r>");
        using var package = CreatePackage($"<w:p>{Prefix}{field}</w:p>", numbering: numbering);
        Assert.Equal("Page 4", Assert.Single(WordEditingPackage.ReadView(package).Layout.Page!.Footer).Text);
    }

    [Fact]
    public void KeepsLockedNestedWrappedAndMixedContentFieldsCached()
    {
        const string cached = "<w:r><w:t>1</w:t></w:r>";
        var field = Field(" PAGE ", cached);
        var locked = Field(" PAGE ", cached, """ w:fldLock="true" """);
        var nested = Field(" IF ", field);
        var wrapped = $"<w:hyperlink>{field}</w:hyperlink>";
        var mixed = Field(" PAGE ", "<w:r><w:t>2</w:t><w:tab/><w:t>3</w:t></w:r>");
        using var package = CreatePackage($"""
            <w:p>{Prefix}{locked}</w:p><w:p>{Prefix}{nested}</w:p>
            <w:p>{Prefix}{wrapped}{field}</w:p><w:p>{Prefix}{mixed}</w:p>
            """);
        Assert.Equal(["Page 1", "Page 1", "Page 1\f", "Page 2\t3"],
            WordEditingPackage.ReadView(package).Layout.Page!.Footer.Select(line => line.Text));
    }

    [Fact]
    public void KeepsVisibilityRulesForFieldRunsAndParagraphs()
    {
        var hiddenResult = Field(" PAGE ", """<w:r><w:rPr><w:rStyle w:val="Hidden"/></w:rPr><w:t>1</w:t></w:r>""");
        var hiddenInstruction = Field(" PAGE ", "<w:r><w:t>2</w:t></w:r>").Replace("<w:r><w:instrText",
            "<w:r><w:rPr><w:vanish/></w:rPr><w:instrText", StringComparison.Ordinal);
        using var package = CreatePackage($"""
            <w:p>{Prefix}{hiddenResult}</w:p><w:p>{Prefix}{hiddenInstruction}</w:p>
            <w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr>{Prefix}{hiddenResult}</w:p>
            """);
        Assert.Equal(["Page ", "Page 2"], WordEditingPackage.ReadView(package).Layout.Page!.Footer.Select(line => line.Text));
    }

    [Fact]
    public void KeepsMalformedAndCrossParagraphFieldsOutOfPageNumberProjection()
    {
        var field = Field(" PAGE ", "<w:r><w:t>1</w:t></w:r>");
        using var malformed = CreatePackage($"""
            <w:p>{Prefix}{field.Replace("separate", "end", StringComparison.Ordinal)}</w:p>
            """);
        Assert.Empty(WordEditingPackage.ReadView(malformed).Layout.Page!.Footer);

        using var crossParagraph = CreatePackage($"""
            <w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r></w:p>
            <w:p>{Prefix}{field}</w:p>
            <w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
            """);
        Assert.Equal("Page 1", Assert.Single(WordEditingPackage.ReadView(crossParagraph).Layout.Page!.Footer).Text);
    }

    [Theory]
    [InlineData("first", false)]
    [InlineData("even", false)]
    [InlineData("default", true)]
    public void ProjectsOnlyDefaultStoriesInSingleSectionDocuments(string referenceType, bool multipleSections)
    {
        var field = Field(" PAGE ", "<w:r><w:t>1</w:t></w:r>");
        var body = multipleSections ? "<w:p><w:pPr><w:sectPr/></w:pPr></w:p>" : "";
        using var package = CreatePackage($"<w:p>{field}</w:p>", body: body, referenceType: referenceType);
        Assert.Empty(WordEditingPackage.ReadView(package).Layout.Page!.Footer);
    }

    private static string Field(string instruction, string result, string beginAttributes = "") => $"""
        <w:r><w:fldChar w:fldCharType="begin"{beginAttributes}/></w:r>
        <w:r><w:instrText xml:space="preserve">{instruction}</w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
        {result}
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
        """;

    private static MemoryStream CreatePackage(string footer, string header = "", string body = "", string numbering = "",
        string referenceType = "default")
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            Write(main.AddNewPart<HeaderPart>("rIdHeader"), "hdr", header);
            Write(main.AddNewPart<FooterPart>("rIdFooter"), "ftr", footer);
            Write(main.AddNewPart<StyleDefinitionsPart>(), "styles", """
                <w:style w:type="paragraph" w:styleId="Story">
                  <w:pPr><w:jc w:val="right"/></w:pPr><w:rPr><w:sz w:val="18"/></w:rPr>
                </w:style>
                <w:style w:type="character" w:styleId="Visible"><w:rPr><w:i/></w:rPr></w:style>
                <w:style w:type="character" w:styleId="Hidden"><w:basedOn w:val="HiddenBase"/></w:style>
                <w:style w:type="character" w:styleId="HiddenBase"><w:rPr><w:vanish/></w:rPr></w:style>
                """);
            Write(main, "document", $"""
                <w:body>{body}<w:sectPr>
                  <w:headerReference w:type="{referenceType}" r:id="rIdHeader"/>
                  <w:footerReference w:type="{referenceType}" r:id="rIdFooter"/>
                  {numbering}
                </w:sectPr></w:body>
                """);
        }
        stream.Position = 0;
        return stream;

        static void Write(OpenXmlPart part, string root, string content)
        {
            using var xml = new MemoryStream(Encoding.UTF8.GetBytes(
                $"<w:{root} xmlns:w=\"{WordNamespace}\" xmlns:r=\"{RelationshipsNamespace}\">{content}</w:{root}>"));
            part.FeedData(xml);
        }
    }

    private static byte[] ReadFooter(Stream package)
    {
        package.Position = 0;
        using var document = WordprocessingDocument.Open(package, false);
        using var part = Assert.Single(document.MainDocumentPart!.FooterParts).GetStream();
        using var copy = new MemoryStream();
        part.CopyTo(copy);
        package.Position = 0;
        return copy.ToArray();
    }
}
