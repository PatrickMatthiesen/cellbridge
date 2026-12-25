using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWordRunAuthoringTests
{
    private const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string RelationshipNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string FirstUrl = "https://example.test/a?x=1&y=2#part";
    private const string SecondUrl = "http://example.test/b";
    private static readonly JsonSerializerOptions JsonOptions = new(JsonSerializerDefaults.Web);

    [Fact]
    public void AddsAndReusesLinkAlongsideNewStylesAndNumbering()
    {
        using var input = CreateDocument("""
            <w:p><w:r><w:t>H2O x2</w:t></w:r></w:p>
            <w:p><w:r><w:t>Heading</w:t></w:r></w:p>
            """);
        var paragraphs = BrowserWord.Read(input);
        var source = Assert.Single(paragraphs[0].Runs);
        var runs = new[]
        {
            source with { Text = "H" },
            source with { Text = "2", Link = FirstUrl, VerticalAlign = "subscript" },
            source with { Text = "O x" },
            source with { Text = "2", Link = FirstUrl, VerticalAlign = "superscript" }
        };
        var edits = new[]
        {
            paragraphs[0] with { Runs = runs },
            paragraphs[1] with { Style = "heading1", List = "bullet" }
        };
        input.Position = 0;
        using var saved = BrowserWord.Apply(input, RoundTrip(edits));
        using (var document = OpenCopy(saved))
        {
            var main = Assert.IsType<MainDocumentPart>(document.MainDocumentPart);
            Assert.NotNull(main.StyleDefinitionsPart);
            Assert.NotNull(main.NumberingDefinitionsPart);
            var relationship = Assert.Single(main.HyperlinkRelationships);
            Assert.True(relationship.IsExternal);
            Assert.Equal(FirstUrl, relationship.Uri.OriginalString);
            var links = main.Document!.Body!.Descendants<Hyperlink>().ToArray();
            Assert.Equal(2, links.Length);
            Assert.All(links, link => Assert.Equal(relationship.Id, link.Id?.Value));
            Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document));
        }

        var reopened = BrowserWord.Read(saved);
        Assert.False(reopened[0].ReadOnly);
        Assert.Equal(runs.Select((run, index) => run with { SourceRun = index }), reopened[0].Runs);
        var anonymous = reopened.Select(paragraph => paragraph with
        {
            Runs = paragraph.Runs.Select(run => run with { SourceRun = null }).ToArray()
        }).ToArray();
        saved.Position = 0;
        using var unchanged = BrowserWord.Apply(saved, RoundTrip(anonymous));
        Assert.Equal(saved.ToArray(), unchanged.ToArray());
    }

    [Fact]
    public void EditsImportedLinkTextAndClearsOrChangesOnlySelectedCharacters()
    {
        using var input = CreateDocument("""
            <w:p>
              <w:r><w:rPr><w:color w:val="4472C4" w:themeColor="accent1"/></w:rPr><w:t xml:space="preserve">Before </w:t></w:r>
              <w:hyperlink r:id="rIdImported" w:history="1" w:tooltip="Open example">
                <w:r><w:rPr><w:b/><w:vertAlign w:val="superscript"/><w:lang w:val="da-DK"/></w:rPr><w:t>abc</w:t></w:r>
                <w:r><w:rPr><w:i/></w:rPr><w:t>def</w:t></w:r>
              </w:hyperlink>
              <w:r><w:rPr><w:vertAlign w:val="baseline"/></w:rPr><w:t xml:space="preserve"> After</w:t></w:r>
            </w:p>
            <w:p><w:hyperlink r:id="rIdImported"><w:r><w:t>Other link</w:t></w:r></w:hyperlink></w:p>
            """, ("rIdImported", FirstUrl), ("rIdOther", SecondUrl));
        var paragraphs = BrowserWord.Read(input);
        Assert.False(paragraphs[0].ReadOnly);
        var original = paragraphs[0].Runs;
        Assert.Equal([null, FirstUrl, FirstUrl, null], original.Select(run => run.Link));
        Assert.Equal([null, "superscript", null, null], original.Select(run => run.VerticalAlign));
        input.Position = 0;
        using (var unchanged = BrowserWord.Apply(input, RoundTrip(paragraphs)))
            Assert.Equal(input.ToArray(), unchanged.ToArray());

        paragraphs[0] = paragraphs[0] with
        {
            Runs =
            [
                original[0],
                original[1] with { Text = "a" },
                original[1] with { Text = "B", Link = null, VerticalAlign = null },
                original[1] with { Text = "c", Link = SecondUrl, VerticalAlign = "subscript" },
                original[2] with { Text = "def!" },
                original[3]
            ]
        };
        input.Position = 0;
        using var saved = BrowserWord.Apply(input, RoundTrip(paragraphs));
        using (var document = OpenCopy(saved))
        {
            var main = Assert.IsType<MainDocumentPart>(document.MainDocumentPart);
            Assert.Equal(2, main.HyperlinkRelationships.Count());
            var paragraph = main.Document!.Body!.Elements<Paragraph>().First();
            Assert.Equal("Before aBcdef! After", paragraph.InnerText);
            var links = paragraph.Elements<Hyperlink>().ToArray();
            Assert.Equal(["a", "c", "def!"], links.Select(link => link.InnerText));
            Assert.Equal(["rIdImported", "rIdOther", "rIdImported"], links.Select(link => link.Id?.Value));
            Assert.All(links, link => Assert.Equal("Open example", link.GetAttribute("tooltip", WordNamespace).Value));
            var cleared = Assert.Single(paragraph.Elements<Run>(), run => run.InnerText == "B");
            Assert.NotNull(cleared.RunProperties?.Bold);
            Assert.Equal("da-DK", cleared.RunProperties?.Languages?.Val?.Value);
            Assert.Null(cleared.RunProperties?.GetFirstChild<VerticalTextAlignment>());
            Assert.Equal(ThemeColorValues.Accent1, paragraph.Elements<Run>().First().RunProperties?.Color?.ThemeColor?.Value);
            Assert.Equal(VerticalPositionValues.Baseline,
                paragraph.Elements<Run>().Last().RunProperties?.GetFirstChild<VerticalTextAlignment>()?.Val?.Value);
            Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document));
        }
        var reopened = BrowserWord.Read(saved);
        Assert.Equal(paragraphs[0].Runs.Select((run, index) => run with { SourceRun = index }), reopened[0].Runs);
        Assert.Equal(paragraphs[1].Runs, reopened[1].Runs);
    }

    [Fact]
    public void PreservesUnsupportedHyperlinksAndSuppressesTheirTargets()
    {
        const string credentialUrl = "https://user:password@example.test/private";
        using var input = CreateDocument("""
            <w:p><w:hyperlink w:anchor="destination"><w:r><w:t>Bookmark</w:t></w:r></w:hyperlink></w:p>
            <w:p><w:hyperlink r:id="rIdFile"><w:r><w:t>File</w:t></w:r></w:hyperlink></w:p>
            <w:p><w:hyperlink r:id="rIdCredential"><w:r><w:t>Private</w:t></w:r></w:hyperlink></w:p>
            <w:p><w:hyperlink r:id="rIdWeb" w:docLocation="chapter"><w:r><w:t>Location</w:t></w:r></w:hyperlink></w:p>
            <w:p><w:r><w:t>Editable</w:t></w:r></w:p>
            """, ("rIdFile", "file:///example.docx"), ("rIdCredential", credentialUrl), ("rIdWeb", FirstUrl));
        var paragraphs = BrowserWord.Read(input);
        Assert.All(paragraphs[..^1], paragraph =>
        {
            Assert.True(paragraph.ReadOnly);
            Assert.Null(Assert.Single(paragraph.Runs).Link);
        });
        Assert.DoesNotContain(credentialUrl, JsonSerializer.Serialize(paragraphs, JsonOptions));

        Assert.False(paragraphs[^1].ReadOnly);
        paragraphs[^1] = paragraphs[^1] with { Runs = [new("Edited")] };
        input.Position = 0;
        using var saved = BrowserWord.Apply(input, paragraphs);
        using var original = OpenCopy(input);
        using var reopened = OpenCopy(saved);
        Assert.Equal(original.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().Take(4).Select(p => p.OuterXml),
            reopened.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().Take(4).Select(p => p.OuterXml));
        Assert.Contains(reopened.MainDocumentPart.HyperlinkRelationships,
            relationship => relationship.Id == "rIdCredential" && relationship.Uri.OriginalString == credentialUrl);
    }

    [Theory]
    [InlineData("javascript:alert(1)")]
    [InlineData("data:text/html,test")]
    [InlineData("//example.test/")]
    [InlineData("/relative")]
    [InlineData("https:\\example.test")]
    [InlineData("https://user:pass@example.test/")]
    [InlineData("https://@example.test/")]
    public void RejectsUnsupportedLinkTargets(string target)
    {
        using var input = CreateDocument("<w:p><w:r><w:t>Text</w:t></w:r></w:p>");
        var paragraph = Assert.Single(BrowserWord.Read(input));
        var run = Assert.Single(paragraph.Runs);
        input.Position = 0;
        var error = Assert.Throws<InvalidDataException>(() =>
            BrowserWord.Apply(input, [paragraph with { Runs = [run with { Link = target }] }]));
        Assert.Contains("HTTP or HTTPS", error.Message);
    }

    [Fact]
    public void RejectsUnsupportedVerticalAlignmentAndProtectsLinkedReviewText()
    {
        using var input = CreateDocument("""
            <w:p><w:hyperlink r:id="rIdImported"><w:r><w:t>Linked</w:t></w:r></w:hyperlink></w:p>
            """, ("rIdImported", FirstUrl));
        var paragraph = Assert.Single(BrowserWord.Read(input));
        var run = Assert.Single(paragraph.Runs);
        input.Position = 0;
        var alignment = Assert.Throws<InvalidDataException>(() => BrowserWord.Apply(input,
            [paragraph with { Runs = [run with { VerticalAlign = "raised" }] }]));
        Assert.Contains("vertical alignment", alignment.Message);
        input.Position = 0;
        var singleReview = Assert.Throws<InvalidDataException>(() =>
            BrowserWord.Review(input, new("suggest", 0, Text: "Changed"), "Reviewer"));
        Assert.Contains("hyperlinks", singleReview.Message);
        input.Position = 0;
        var rangeReview = Assert.Throws<InvalidDataException>(() => BrowserWord.Review(input,
            new("suggest", 0, Start: 0, EndSource: 0, End: 3, ReplacementParagraphs: ["Changed"]), "Reviewer"));
        Assert.Contains("hyperlinks", rangeReview.Message);
    }

    private static BrowserParagraph[] RoundTrip(BrowserParagraph[] paragraphs) =>
        JsonSerializer.Deserialize<BrowserParagraph[]>(JsonSerializer.Serialize(paragraphs, JsonOptions), JsonOptions)!;

    private static WordprocessingDocument OpenCopy(MemoryStream stream) =>
        WordprocessingDocument.Open(new MemoryStream(stream.ToArray()), isEditable: false);

    private static MemoryStream CreateDocument(string bodyXml, params (string Id, string Target)[] relationships)
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new Document(new Body($"""<w:body xmlns:w="{WordNamespace}" xmlns:r="{RelationshipNamespace}">{bodyXml}</w:body>"""));
            foreach (var (id, target) in relationships)
                main.AddHyperlinkRelationship(new Uri(target), true, id);
        }
        stream.Position = 0;
        return stream;
    }
}
