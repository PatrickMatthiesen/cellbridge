using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.Client.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.Client.Tests;

public sealed class WordStyleEditTests
{
    private static readonly XNamespace Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    [Fact]
    public void AppliesNativeStyleToSeveralParagraphsAndPreservesItAcrossTextEdits()
    {
        using var input = CreatePackage();
        var view = WordEditingPackage.ReadView(input);
        Assert.Equal("heading2", view.Paragraphs[0].Style);
        Assert.Equal("Lead", view.Layout.Blocks[0].Paragraph?.StyleId);
        Assert.Equal("Normal", view.Layout.Blocks[2].Paragraph?.StyleId);
        Assert.True(view.Layout.Blocks[0].Paragraph?.CanApplyStyle);
        Assert.False(view.Layout.Blocks[1].Paragraph?.CanApplyStyle);
        var note = Assert.Single(view.Layout.Styles, style => style.Id == "Note");
        Assert.Equal("Project note", note.Name);
        Assert.True(note.CanApply);
        Assert.True(note.Editable);
        Assert.DoesNotContain(view.Layout.Styles, style => style.Id == "Emphasis");

        input.Position = 0;
        using var styled = WordEditingPackage.EditStyle(input, new("applyStyle", "Note", [0, 2]));
        var styledView = WordEditingPackage.ReadView(styled);
        Assert.Equal(new[] { "Note", "Note", "Note", "Lead" }, styledView.Layout.Blocks.Select(block => block.Paragraph?.StyleId));
        Assert.Equal("normal", styledView.Paragraphs[0].Style);
        Assert.Equal("right", styledView.Paragraphs[0].Align);
        Assert.True(Assert.Single(styledView.Paragraphs[0].Runs).Underline);
        Assert.Equal(ReadBody(input)[1].ToString(), ReadBody(styled)[1].ToString());
        Assert.Equal(ReadPart(input, "word/styles.xml"), ReadPart(styled, "word/styles.xml"));

        var paragraphs = styledView.Paragraphs;
        paragraphs[0] = paragraphs[0] with { Runs = [paragraphs[0].Runs[0] with { Text = "Edited nearby" }] };
        styled.Position = 0;
        using var edited = WordEditingPackage.Apply(styled, paragraphs);
        var editedView = WordEditingPackage.ReadView(edited);
        Assert.Equal("Edited nearby", Assert.Single(editedView.Paragraphs[0].Runs).Text);
        Assert.Equal("Note", editedView.Layout.Blocks[0].Paragraph?.StyleId);
        Assert.Equal(ReadBody(input)[1].ToString(), ReadBody(edited)[1].ToString());
        Assert.Equal(ReadBody(input)[3].ToString(), ReadBody(edited)[3].ToString());
        AssertValid(edited);
    }

    [Fact]
    public void UpdatesOnlyTheSelectedStyleDefinitionIncludingItsFieldParagraphs()
    {
        using var input = CreatePackage();
        using var edited = WordEditingPackage.EditStyle(input, new("updateStyle", "Note", Properties: new(
            Font: "Georgia", Size: 14.5, Bold: false, Italic: true, Color: "#764212", Align: "center",
            BeforeTwips: 100, AfterTwips: 80, LineRule: "exact", LineTwips: 340, KeepNext: false,
            KeepLines: true, PageBreakBefore: true, Fill: "#aabbcc", LeftBorder: new(2.5, "#bbccdd", 6),
            BottomBorder: new(1, "#123456"), OutlineLevel: 1)));
        var view = WordEditingPackage.ReadView(edited);
        var note = Assert.Single(view.Layout.Styles, style => style.Id == "Note");
        var preview = Assert.IsType<WordParagraphLayout>(note.Paragraph);
        Assert.Equal("center", note.Align);
        Assert.Equal("Georgia", preview.Font);
        Assert.Equal(14.5, preview.Size);
        Assert.Equal("#764212", preview.Color);
        Assert.False(preview.Bold);
        Assert.True(preview.Italic);
        Assert.False(preview.KeepNext);
        Assert.True(preview.KeepLines);
        Assert.True(preview.BreakBefore);
        Assert.Equal(5, preview.Before);
        Assert.Equal(4, preview.After);
        Assert.Equal(17, preview.ExactLineHeight);
        Assert.Equal("#aabbcc", preview.Fill);
        Assert.Equal(new WordParagraphBorder(2.5, "#bbccdd", 6), preview.LeftBorder);
        Assert.Equal(new WordParagraphBorder(1, "#123456", 0), preview.Bottom);
        Assert.NotNull(preview.Top);
        Assert.Equal(1, preview.OutlineLevel);
        Assert.Equal(preview, view.Layout.Blocks[1].Paragraph);
        Assert.Equal(ReadPart(input, "word/document.xml"), ReadPart(edited, "word/document.xml"));
        Assert.Equal(OtherStyles(input), OtherStyles(edited));
        AssertValid(edited);

        edited.Position = 0;
        using var cleared = WordEditingPackage.EditStyle(edited, new("updateStyle", "Note", Properties: new(
            LineRule: "inherit", Fill: "none", LeftBorder: new(0))));
        var inherited = Assert.Single(WordEditingPackage.ReadView(cleared).Layout.Styles, style => style.Id == "Note").Paragraph!;
        Assert.Equal(1.25, inherited.LineHeight);
        Assert.Null(inherited.Fill);
        Assert.Null(inherited.LeftBorder);
        Assert.Equal(preview.Bottom, inherited.Bottom);
        Assert.Equal(preview.Top, inherited.Top);
        Assert.Equal(1, inherited.OutlineLevel);
        AssertValid(cleared);
    }

    [Fact]
    public void ChangesInheritedHeadingLevelAndContentsEligibilityWithoutChangingParagraphMarkup()
    {
        using var input = CreatePackage(directOutline: """<w:outlineLvl w:val="7"/>""");
        var initial = WordEditingPackage.ReadView(input);
        var lead = Assert.Single(initial.Layout.Styles, style => style.Id == "Lead");
        Assert.Equal(2, lead.Paragraph?.OutlineLevel);
        Assert.True(JsonSerializer.SerializeToElement(lead, JsonSerializerOptions.Web).GetProperty("canEditOutlineLevel").GetBoolean());

        var headingEdit = JsonSerializer.Deserialize<WordStyleEdit>(
            """{"kind":"updateStyle","id":"Lead","properties":{"outlineLevel":9}}""", JsonSerializerOptions.Web)!;
        input.Position = 0;
        using var heading = WordEditingPackage.EditStyle(input, headingEdit);
        var headingView = WordEditingPackage.ReadView(heading);
        Assert.Equal(9, Assert.Single(headingView.Layout.Styles, style => style.Id == "Lead").Paragraph?.OutlineLevel);
        Assert.Equal(8, headingView.Layout.Blocks[0].Paragraph?.OutlineLevel);
        Assert.Equal(9, headingView.Layout.Blocks[3].Paragraph?.OutlineLevel);
        var definition = ReadStyle(heading, "Lead");
        Assert.Equal(new[] { "name", "basedOn", "pPr", "rPr" }, definition.Elements().Select(element => element.Name.LocalName));
        Assert.Equal("8", (string?)definition.Element(Word + "pPr")?.Element(Word + "outlineLvl")?.Attribute(Word + "val"));
        Assert.Equal(ReadPart(input, "word/document.xml"), ReadPart(heading, "word/document.xml"));
        Assert.Equal(OtherStyles(input, "Lead"), OtherStyles(heading, "Lead"));
        AssertValid(heading);

        WordReferenceEdit contents = new("setContents", -1, Entries: [new(3, "Another section")]);
        heading.Position = 0;
        using var withContents = WordEditingPackage.EditReference(heading, contents);
        var contentsView = WordEditingPackage.ReadView(withContents);
        Assert.Equal(new WordReferenceLayout("entry", "Another section", 4, 1), contentsView.Layout.Blocks[0].Reference);

        heading.Position = 0;
        using var body = WordEditingPackage.EditStyle(heading, new("updateStyle", "Lead", Properties: new(OutlineLevel: 0)));
        var bodyView = WordEditingPackage.ReadView(body);
        Assert.Null(Assert.Single(bodyView.Layout.Styles, style => style.Id == "Lead").Paragraph!.OutlineLevel);
        Assert.Equal(8, bodyView.Layout.Blocks[0].Paragraph?.OutlineLevel);
        Assert.Null(bodyView.Layout.Blocks[3].Paragraph!.OutlineLevel);
        Assert.Equal("9", (string?)ReadStyle(body, "Lead").Element(Word + "pPr")?.Element(Word + "outlineLvl")?.Attribute(Word + "val"));
        Assert.Equal(ReadPart(input, "word/document.xml"), ReadPart(body, "word/document.xml"));
        Assert.Equal(OtherStyles(input, "Lead"), OtherStyles(body, "Lead"));
        AssertValid(body);

        body.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditReference(body, contents));

        var formatting = JsonSerializer.Deserialize<WordStyleEdit>(
            """{"kind":"updateStyle","id":"Lead","properties":{"keepLines":true,"outlineLevel":null}}""", JsonSerializerOptions.Web)!;
        body.Position = 0;
        using var formatted = WordEditingPackage.EditStyle(body, formatting);
        var paragraphProperties = ReadStyle(formatted, "Lead").Element(Word + "pPr")!;
        Assert.Equal(new[] { "keepLines", "outlineLvl" }, paragraphProperties.Elements().Select(element => element.Name.LocalName));
        Assert.Equal("9", (string?)paragraphProperties.Element(Word + "outlineLvl")?.Attribute(Word + "val"));
        AssertValid(formatted);
    }

    [Fact]
    public void RejectsOutlineEditsForProtectedOrUnsupportedStylesAndInvalidLevels()
    {
        using var input = CreatePackage("""
            <w:style w:type="paragraph" w:styleId="DefaultBody" w:default="true"/>
            <w:style w:type="paragraph" w:styleId="NamedHeading"><w:name w:val="heading 7"/></w:style>
            <w:style w:type="paragraph" w:styleId="OpaqueOutline"><w:pPr><w:outlineLvl w:val="2" w:extra="1"/></w:pPr></w:style>
            <w:style w:type="paragraph" w:styleId="InvalidOutline"><w:pPr><w:outlineLvl w:val="10"/></w:pPr></w:style>
            """, normalIsDefault: false);
        var before = input.ToArray();
        var styles = WordEditingPackage.ReadView(input).Layout.Styles.ToDictionary(style => style.Id);
        Assert.True(styles["Lead"].CanEditOutlineLevel);
        Assert.True(styles["Note"].CanEditOutlineLevel);
        Assert.True(styles["Heading2"].Editable);
        foreach (var id in new[] { "Normal", "DefaultBody", "Heading2", "NamedHeading", "Locked", "OpaqueOutline", "InvalidOutline" })
        {
            Assert.False(styles[id].CanEditOutlineLevel);
            input.Position = 0;
            Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditStyle(input,
                new("updateStyle", id, Properties: new(OutlineLevel: 1))));
        }
        foreach (var level in new[] { -1, 10 })
        {
            input.Position = 0;
            Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditStyle(input,
                new("updateStyle", "Lead", Properties: new(OutlineLevel: level))));
        }
        Assert.Equal(before, input.ToArray());
    }

    [Fact]
    public void RejectsUnsupportedStylesTargetsAndProperties()
    {
        using var input = CreatePackage("""
            <w:style w:type="paragraph" w:styleId="Cycle"><w:basedOn w:val="Cycle"/></w:style>
            """);
        var before = input.ToArray();
        foreach (var edit in new WordStyleEdit[]
        {
            new("applyStyle", "Note", [0, 1]),
            new("applyStyle", "Note", [0, 0]),
            new("applyStyle", "Note", [-1]),
            new("applyStyle", "Note", []),
            new("applyStyle", "Note", [0], new(Font: "Arial")),
            new("applyStyle", "Emphasis", [0]),
            new("applyStyle", "Locked", [0]),
            new("applyStyle", "Cycle", [0]),
            new("applyStyle", "note", [0]),
            new("updateStyle", "Note", [0], new(Font: "Arial")),
            new("updateStyle", "Note", Properties: new()),
            new("updateStyle", "Note", Properties: new(Fill: "red")),
            new("updateStyle", "Note", Properties: new(BottomBorder: new(15, "#123456"))),
            new("updateStyle", "Note", Properties: new(LineSpacing: 1.5, LineRule: "exact", LineTwips: 120)),
            new("updateStyle", "Note", Properties: new(AfterTwips: -1)),
            new("updateStyle", "Automatic", Properties: new(AfterTwips: 60)),
            new("renameStyle", "Note")
        })
        {
            input.Position = 0;
            Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditStyle(input, edit));
            Assert.Equal(before, input.ToArray());
        }

        input.Position = 0;
        using var unchanged = WordEditingPackage.EditStyle(input, new("applyStyle", "Lead", [0]));
        Assert.Equal(before, unchanged.ToArray());
    }

    [Theory]
    [InlineData("""{"kind":"updateStyle","id":"Note","properties":{"name":"Renamed"}}""")]
    [InlineData("""{"kind":"updateStyle","id":"Note","properties":{"size":"14"}}""")]
    [InlineData("""{"kind":"updateStyle","id":"Note","properties":{"outlineLevel":"2"}}""")]
    [InlineData("""{"kind":"updateStyle","id":"Note","properties":{"outlineLevel":2.5}}""")]
    [InlineData("""{"kind":"updateStyle","id":"Note","properties":{"leftBorder":{"color":"#000000"}}}""")]
    [InlineData("""{"kind":"applyStyle","id":"Note","source":[0]}""")]
    [InlineData("""{"kind":"applyStyle","id":"Note","sources":["0"]}""")]
    public void RequiresStrictJson(string json) =>
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<WordStyleEdit>(json, new JsonSerializerOptions(JsonSerializerDefaults.Web)));

    private static MemoryStream CreatePackage(string extraStyles = "", string directOutline = "", bool normalIsDefault = true)
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            Feed(main, $"""
                <w:document xmlns:w="{Word}"><w:body>
                  <w:p><w:pPr><w:pStyle w:val="Lead"/><w:jc w:val="right"/>{directOutline}</w:pPr>
                    <w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>Opening</w:t></w:r>
                  </w:p>
                  <w:p><w:pPr><w:pStyle w:val="Note"/></w:pPr>
                    <w:r><w:t>Figure </w:t></w:r>
                    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
                    <w:r><w:instrText xml:space="preserve"> SEQ Figure </w:instrText></w:r>
                    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
                    <w:r><w:t>1</w:t></w:r>
                    <w:r><w:fldChar w:fldCharType="end"/></w:r>
                  </w:p>
                  <w:p><w:r><w:t>Closing</w:t></w:r></w:p>
                  <w:p><w:pPr><w:pStyle w:val="Lead"/></w:pPr><w:r><w:t>Another section</w:t></w:r></w:p>
                </w:body></w:document>
                """);
            Feed(main.AddNewPart<StyleDefinitionsPart>(), $"""
                <w:styles xmlns:w="{Word}">
                  <w:style w:type="paragraph" w:styleId="Normal" w:default="{(normalIsDefault ? "1" : "0")}">
                    <w:name w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:line="300" w:lineRule="auto"/></w:pPr>
                    <w:rPr><w:b/></w:rPr>
                  </w:style>
                  <w:style w:type="paragraph" w:styleId="Heading2">
                    <w:name w:val="heading 2"/><w:basedOn w:val="Normal"/>
                  </w:style>
                  <w:style w:type="paragraph" w:styleId="Lead" w:customStyle="1">
                    <w:name w:val="Section introduction"/><w:basedOn w:val="Heading2"/>
                    <w:rPr><w:lang w:val="en-GB"/></w:rPr>
                  </w:style>
                  <w:style w:type="paragraph" w:styleId="Note" w:customStyle="1">
                    <w:name w:val="Project note"/><w:basedOn w:val="Normal"/>
                    <w:pPr><w:pBdr><w:top w:val="single" w:sz="8" w:color="224466"/></w:pBdr>
                      <w:shd w:val="clear" w:fill="DFEFE9"/><w:ind w:left="240"/></w:pPr>
                    <w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="MS Gothic"/><w:lang w:val="en-GB"/></w:rPr>
                  </w:style>
                  <w:style w:type="character" w:styleId="Emphasis"><w:rPr><w:i/></w:rPr></w:style>
                  <w:style w:type="paragraph" w:styleId="Locked"><w:locked/></w:style>
                  <w:style w:type="paragraph" w:styleId="Automatic">
                    <w:pPr><w:spacing w:afterAutospacing="1"/></w:pPr>
                  </w:style>
                  {extraStyles}
                </w:styles>
                """);
        }
        stream.Position = 0;
        return stream;
    }

    private static void Feed(OpenXmlPart part, string xml)
    {
        using var content = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        part.FeedData(content);
    }

    private static byte[] ReadPart(MemoryStream package, string path)
    {
        using var copy = new MemoryStream(package.ToArray());
        using var archive = new ZipArchive(copy);
        using var part = archive.GetEntry(path)!.Open();
        using var output = new MemoryStream();
        part.CopyTo(output);
        return output.ToArray();
    }

    private static XElement[] ReadBody(MemoryStream package) =>
        ReadXml(package, "word/document.xml").Element(Word + "body")!.Elements().ToArray();

    private static XElement ReadStyle(MemoryStream package, string id) =>
        Assert.Single(ReadXml(package, "word/styles.xml").Elements(Word + "style"), style => (string?)style.Attribute(Word + "styleId") == id);

    private static string[] OtherStyles(MemoryStream package, string id = "Note") =>
        ReadXml(package, "word/styles.xml").Elements(Word + "style")
            .Where(style => (string?)style.Attribute(Word + "styleId") != id).Select(style => style.ToString()).ToArray();

    private static XElement ReadXml(MemoryStream package, string path)
    {
        using var content = new MemoryStream(ReadPart(package, path));
        return XDocument.Load(content).Root!;
    }

    private static void AssertValid(MemoryStream package)
    {
        package.Position = 0;
        using var document = WordprocessingDocument.Open(package, isEditable: false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document).Select(error => error.Description));
    }
}
