using System.IO.Compression;
using System.IO.Packaging;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.Client.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.Client.Tests;

public sealed class WordPageStoryEditTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string DocumentPath = "word/document.xml";
    private const string RelationshipsPath = "word/_rels/document.xml.rels";
    private const string HeaderReference = "<w:headerReference w:type='default' r:id='rIdHeader'/>";
    private const string FooterReference = "<w:footerReference w:type='default' r:id='rIdFooter'/>";
    private const string FirstHeaderReference = "<w:headerReference w:type='first' r:id='rIdFirstHeader'/>";
    private const string FirstFooterReference = "<w:footerReference w:type='first' r:id='rIdFooter'/>";
    private const string IndependentFirstFooterReference = "<w:footerReference w:type='first' r:id='rIdFirstFooter'/>";
    private const string Footer = "<w:p><w:r><w:t>Draft footer</w:t></w:r></w:p>";
    private const string FooterLabel = "<w:r><w:rPr><w:i/></w:rPr><w:t>Project delivery</w:t></w:r>";
    private const string FooterPagePrefix = """
        <w:r><w:tab/></w:r><w:r><w:t xml:space="preserve">Page </w:t></w:r>
        """;
    private const string FooterPageSeparator = """<w:r><w:t xml:space="preserve"> of </w:t></w:r>""";

    [Fact]
    public void ReadsDefaultStoriesBeforeAnOversizedFirstPageStoryWhileReservingItsStyles()
    {
        const string section = "<w:sectPr>" + HeaderReference + FirstHeaderReference + FooterReference + "</w:sectPr>";
        const string headerText = "Running header";
        const string alternate = """
            <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                                 xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
              <mc:Choice Requires="w14"><w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr></w:p></mc:Choice>
              <mc:Fallback><w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr></w:p></mc:Fallback>
            </mc:AlternateContent>
            """;
        // The small session budget fits the padded default header once. The empty paragraphs overflow the tree budget.
        var header = $"<w:p><w:r><w:t>{headerText}</w:t></w:r></w:p>" + new string(' ', 24 * 1024);
        var firstHeader = string.Concat(Enumerable.Repeat("<w:p/>", 2_048)) + alternate;
        using var original = CreatePackage(section, header, Footer, firstHeader: firstHeader);
        original.Position = 0;
        string firstHeaderPath;
        using (var document = WordprocessingDocument.Open(original, false))
            firstHeaderPath = document.MainDocumentPart!.GetPartById("rIdFirstHeader").Uri.OriginalString;

        const string typesPath = "[Content_Types].xml";
        using (var zip = new ZipArchive(original, ZipArchiveMode.Update, leaveOpen: true))
        {
            var entry = zip.GetEntry(typesPath)!;
            XDocument types;
            using (var source = entry.Open())
                types = XDocument.Load(source);
            var root = types.Root!;
            var overrideName = root.Name.Namespace + "Override";
            root.Elements(overrideName).Where(element => (string?)element.Attribute("PartName") == firstHeaderPath).Remove();
            root.AddFirst(new XElement(overrideName, new XAttribute("PartName", firstHeaderPath),
                new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml")));
            entry.Delete();
            using var target = zip.CreateEntry(typesPath).Open();
            types.Save(target);
        }

        var view = WordEditingPackage.ReadView(original.ToArray(), maxSessionBytes: 224 * 1024);
        Assert.False(view.Layout.UseBasicStyles);
        Assert.Equal(new[] { "Normal", "Heading3", "Quote" }, view.Layout.Styles.Select(style => style.Id));
        var page = Assert.IsType<WordPageLayout>(view.Layout.Page);
        Assert.Equal(headerText, Assert.Single(page.Header).Text);
        Assert.Equal(headerText, page.HeaderText);
        Assert.Equal("Draft footer", Assert.Single(page.Footer).Text);
        Assert.Equal("Draft footer", page.FooterText);
        Assert.False(page.DifferentFirstPage);
        Assert.Empty(page.FirstHeader);
        Assert.Null(page.FirstHeaderText);
    }

    [Fact]
    public void RelationshipCheckDoesNotHideTheDefaultHeaderAndFooter()
    {
        const string section = "<w:sectPr>" + HeaderReference + FooterReference + "</w:sectPr>";
        var header = "<w:p><w:r><w:t>Running header</w:t></w:r></w:p>" + new string(' ', 24 * 1024);
        using var original = CreatePackage(section, header, Footer);
        using (var zip = new ZipArchive(original, ZipArchiveMode.Update, leaveOpen: true))
        {
            using var stream = zip.GetEntry("_rels/.rels")!.Open();
            stream.Seek(0, SeekOrigin.End);
            stream.Write(Encoding.UTF8.GetBytes(new string(' ', 20 * 1024)));
        }

        // Both stories fit if the editability check reuses the parsed root relationships.
        var page = Assert.IsType<WordPageLayout>(WordEditingPackage.ReadView(original.ToArray(), maxSessionBytes: 288 * 1024).Layout.Page);
        Assert.Equal("Running header", Assert.Single(page.Header).Text);
        Assert.Equal("Running header", page.HeaderText);
        Assert.Equal("Draft footer", Assert.Single(page.Footer).Text);
        Assert.Equal("Draft footer", page.FooterText);
    }

    [Fact]
    public void DiscardedFooterDoesNotPreventEditingTheHeader()
    {
        const string section = "<w:sectPr>" + HeaderReference + FooterReference + "</w:sectPr>";
        var header = "<w:p><w:r><w:t>Running header</w:t></w:r></w:p>" + new string(' ', 24 * 1024);
        var oversizedFooter = string.Concat(Enumerable.Repeat("<w:p/>", 2048));
        using var original = CreatePackage(section, header, oversizedFooter);

        var page = Assert.IsType<WordPageLayout>(WordEditingPackage.ReadView(original.ToArray(), maxSessionBytes: 288 * 1024).Layout.Page);
        Assert.Equal("Running header", Assert.Single(page.Header).Text);
        Assert.Equal("Running header", page.HeaderText);
        Assert.Empty(page.Footer);
        Assert.Null(page.FooterText);
    }

    [Fact]
    public void EditsImportedPageStoryLabelsAndRetainsSharedFieldsAndFormatting()
    {
        const string section = "<w:sectPr>" + HeaderReference + FooterReference + FirstFooterReference + """
            <w:pgSz w:w="11906" w:h="16838"/>
            <w:pgMar w:top="1080" w:right="1058" w:bottom="1030" w:left="1058" w:header="461" w:footer="489" w:gutter="0"/>
            <w:titlePg/>
            </w:sectPr>
            """;
        const string header = """<w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr><w:r><w:t>Project handover</w:t></w:r></w:p>""";
        const string styles = """
            <w:style w:type="paragraph" w:styleId="Header"><w:rPr><w:b/></w:rPr></w:style>
            <w:style w:type="paragraph" w:styleId="Footer">
              <w:pPr><w:tabs><w:tab w:val="right" w:pos="9790"/></w:tabs></w:pPr>
              <w:rPr><w:sz w:val="17"/></w:rPr>
            </w:style>
            """;
        var footer = "<w:p><w:pPr><w:pStyle w:val='Footer'/></w:pPr>" + NumberedFooterRuns() + "</w:p>";
        using var original = CreatePackage(section, header, footer, styles: styles);
        var page = ReadPage(original);
        Assert.True(page.DifferentFirstPage);
        Assert.Empty(page.FirstHeader);
        Assert.Equal("", page.FirstHeaderText);
        Assert.False(page.FirstHeaderShared);
        Assert.Equal("Project handover", page.HeaderText);
        Assert.Equal("Project delivery", page.FooterText);
        Assert.Equal(page.FooterText, page.FirstFooterText);
        Assert.True(page.FirstFooterShared);
        Assert.Equal("pageOfTotal", page.FooterPageNumbering);
        Assert.Equal("Project delivery\tPage \f of \v", Assert.Single(page.Footer).Text);
        Assert.Equal(page.Footer, page.FirstFooter);

        var setup = new WordPageSetup(595.3, 841.9, 54, 52.9, 51.5, 52.9,
            HeaderText: "New header", FooterText: "New label", FooterPageNumbering: "pageOfTotal");
        using var saved = Edit(original, setup);
        var before = ReadParts(original);
        var after = ReadParts(saved);
        var headerPath = StoryPath(before, "header");
        var footerPath = StoryPath(before, "footer");
        Assert.Equal(before.Keys.Order(), after.Keys.Order());
        foreach (var (path, bytes) in before)
            if (path != headerPath && path != footerPath)
                Assert.Equal(bytes, after[path]);
        var expectedHeader = ReadPart(before, headerPath);
        expectedHeader.Descendants(W + "t").Single().Value = "New header";
        var expectedFooter = ReadPart(before, footerPath);
        expectedFooter.Descendants(W + "t").First().Value = "New label";
        Assert.True(XNode.DeepEquals(expectedHeader, ReadPart(after, headerPath)));
        Assert.True(XNode.DeepEquals(expectedFooter, ReadPart(after, footerPath)));

        var paged = ReadPage(saved);
        Assert.Equal("New header", Assert.Single(paged.Header).Text);
        Assert.Empty(paged.FirstHeader);
        Assert.Equal("New label\tPage \f of \v", Assert.Single(paged.FirstFooter).Text);
        Assert.Equal("New label", paged.FirstFooterText);
        Assert.True(paged.FirstFooterShared);
        AssertValid(saved);
    }

    [Fact]
    public void EditsIndependentFirstStoriesAndPreservesFormattingAndPageFields()
    {
        const string section = "<w:sectPr>" + HeaderReference + FirstHeaderReference + FooterReference +
            IndependentFirstFooterReference + "<w:titlePg/></w:sectPr>";
        const string firstHeader = """
            <w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Draft footer</w:t></w:r></w:p>
            """;
        using var original = CreatePackage(section, Footer, Footer, firstHeader: firstHeader,
            firstFooter: "<w:p>" + NumberedFooterRuns() + "</w:p>");
        var page = ReadPage(original);
        Assert.Equal(page.HeaderText, page.FirstHeaderText);
        Assert.False(page.FirstHeaderShared);
        Assert.False(page.FirstFooterShared);
        Assert.Equal("Project delivery", page.FirstFooterText);
        Assert.Equal("none", page.FooterPageNumbering);

        var edit = WordPageSetup.Default with { FirstHeaderText = " Cover ", FirstFooterText = "" };
        using var saved = Edit(original, edit);
        var before = ReadParts(original);
        var after = ReadParts(saved);
        Assert.Equal(before.Keys.Order(), after.Keys.Order());
        var changed = new[] { (Id: "rIdFirstHeader", Text: " Cover "), (Id: "rIdFirstFooter", Text: "") };
        var relationships = ReadPart(before, RelationshipsPath).Root!.Elements().ToArray();
        foreach (var (id, value) in changed)
        {
            var link = Assert.Single(relationships, element => (string?)element.Attribute("Id") == id);
            var target = link.Attribute("Target")!.Value;
            var path = PackUriHelper.ResolvePartUri(new Uri("/" + DocumentPath, UriKind.Relative),
                new Uri(target, UriKind.Relative)).OriginalString[1..];
            var expected = ReadPart(before, path);
            var label = expected.Descendants(W + "t").First();
            label.Value = value;
            if (value.StartsWith(' '))
                label.SetAttributeValue(XNamespace.Xml + "space", "preserve");
            Assert.True(XNode.DeepEquals(expected, ReadPart(after, path)));
            before.Remove(path);
        }
        foreach (var (path, bytes) in before)
            Assert.Equal(bytes, after[path]);

        page = ReadPage(saved);
        Assert.Equal("Draft footer", page.HeaderText);
        Assert.Equal("Draft footer", page.FooterText);
        Assert.Equal(" Cover ", page.FirstHeaderText);
        Assert.Equal("right", Assert.Single(page.FirstHeader).Align);
        Assert.Equal("", page.FirstFooterText);
        Assert.Equal("\tPage \f of \v", Assert.Single(page.FirstFooter).Text);
        AssertValid(saved);
    }

    [Fact]
    public void RequiresSharedFirstStoryTextToMatchTheResultingDefaultLabel()
    {
        const string section = "<w:sectPr>" + FooterReference + FirstFooterReference + "<w:titlePg/></w:sectPr>";
        using var original = CreatePackage(section, footer: "<w:p>" + NumberedFooterRuns() + "</w:p>");
        var edit = WordPageSetup.Default with { FirstFooterText = "New label" };
        Assert.Throws<InvalidDataException>(() => Edit(original, edit));
        Assert.Throws<InvalidDataException>(() => Edit(original, edit with { FooterText = "Different label", Left = 64 }));

        using var saved = Edit(original, edit with { FooterText = edit.FirstFooterText });
        var before = ReadParts(original);
        AssertPartsPreserved(before, ReadParts(saved), StoryPath(before, "footer"));
        var page = ReadPage(saved);
        Assert.Equal("New label", page.FooterText);
        Assert.Equal(page.FooterText, page.FirstFooterText);
        Assert.True(page.FirstFooterShared);
        Assert.Equal("pageOfTotal", page.FooterPageNumbering);
        AssertValid(saved);
        using var unchanged = Edit(saved, edit);
        Assert.Equal(saved.ToArray(), unchanged.ToArray());
    }

    [Fact]
    public void CreatesDistinctFirstStoriesWhenEnablingDifferentFirstPage()
    {
        using var original = CreatePackage("");
        var page = ReadPage(original);
        Assert.Null(page.FirstHeaderText);
        Assert.Null(page.FirstFooterText);
        var edit = WordPageSetup.Default with
        {
            HeaderText = "Running header", FirstHeaderText = "Cover header", FirstFooterText = "Cover footer"
        };
        Assert.Throws<InvalidDataException>(() => Edit(original, edit));
        using var saved = Edit(original, edit with { DifferentFirstPage = true });
        var parts = ReadParts(saved);
        var section = Assert.Single(ReadPart(parts, DocumentPath).Descendants(W + "sectPr"));
        Assert.Equal(["headerReference", "headerReference", "footerReference", "titlePg"],
            section.Elements().Select(element => element.Name.LocalName));
        var references = section.Elements().Take(3).ToArray();
        Assert.Equal(["default", "first", "first"], references.Select(reference => (string?)reference.Attribute(W + "type")));
        Assert.Equal(3, references.Select(reference => (string?)reference.Attribute(R + "id")).Distinct().Count());
        page = ReadPage(saved);
        Assert.True(page.DifferentFirstPage);
        Assert.False(page.FirstHeaderShared);
        Assert.False(page.FirstFooterShared);
        Assert.Equal("Running header", page.HeaderText);
        Assert.Equal("", page.FooterText);
        Assert.Equal("Cover header", page.FirstHeaderText);
        Assert.Equal("Cover footer", page.FirstFooterText);
        AssertValid(saved);

        Assert.Throws<InvalidDataException>(() => Edit(saved, edit with { DifferentFirstPage = false }));
        using var disabled = Edit(saved, WordPageSetup.Default with { DifferentFirstPage = false });
        AssertPartsPreserved(parts, ReadParts(disabled), DocumentPath);
        page = ReadPage(disabled);
        Assert.Null(page.FirstHeaderText);
        Assert.Null(page.FirstFooterText);
    }

    [Theory]
    [InlineData(null, "")]
    [InlineData("<w:p><w:r><w:t>One</w:t></w:r><w:r><w:t>Two</w:t></w:r></w:p>", "")]
    [InlineData(Footer, "<w:documentProtection w:edit='readOnly' w:enforcement='1'/>")]
    public void RejectsUnsupportedOrRestrictedFirstStoryEdits(string? firstHeader, string settings)
    {
        const string section = "<w:sectPr>" + FirstHeaderReference + "<w:titlePg/></w:sectPr>";
        using var original = CreatePackage(section, firstHeader: firstHeader, settings: settings);
        Assert.Null(ReadPage(original).FirstHeaderText);
        Assert.Throws<InvalidDataException>(() => Edit(original,
            WordPageSetup.Default with { FirstHeaderText = "Replacement", Left = 64 }));
    }

    [Fact]
    public void RejectsAFirstStoryWithItsOwnRelationships()
    {
        const string section = "<w:sectPr>" + FirstHeaderReference + "<w:titlePg/></w:sectPr>";
        using var original = CreatePackage(section, firstHeader: Footer);
        original.Position = 0;
        using (var document = WordprocessingDocument.Open(original, true))
            document.MainDocumentPart!.GetPartById("rIdFirstHeader")
                .AddHyperlinkRelationship(new Uri("https://example.invalid"), true, "rIdLink");

        var page = ReadPage(original);
        Assert.Equal("Draft footer", Assert.Single(page.FirstHeader).Text);
        Assert.Null(page.FirstHeaderText);
        Assert.Throws<InvalidDataException>(() => Edit(original, WordPageSetup.Default with { FirstHeaderText = "Edited" }));
    }

    [Fact]
    public void SwitchesPageNumberingWithNativeFieldsAndRetainsTheExistingPageField()
    {
        const string section = "<w:sectPr>" + FooterReference + FirstFooterReference + "<w:titlePg/></w:sectPr>";
        using var original = CreatePackage(section, footer: "<w:p>" + NumberedFooterRuns() + "</w:p>");
        using var onePageField = Edit(original, WordPageSetup.Default with { FooterPageNumbering = "page" });
        var before = ReadParts(original);
        var footerPath = StoryPath(before, "footer");
        var onePageParts = ReadParts(onePageField);
        AssertPartsPreserved(before, onePageParts, footerPath);
        var footerWithBothFields = ReadPart(before, footerPath);
        var footerWithOneField = ReadPart(onePageParts, footerPath);
        Assert.Equal("page", ReadPage(onePageField).FooterPageNumbering);
        Assert.Equal("Project delivery\tPage \f", Assert.Single(ReadPage(onePageField).FirstFooter).Text);
        Assert.Equal(8, footerWithOneField.Descendants(W + "r").Count());
        Assert.All(footerWithOneField.Descendants(W + "r").Zip(footerWithBothFields.Descendants(W + "r")),
            runs => Assert.True(XNode.DeepEquals(runs.First, runs.Second)));

        using var restored = Edit(onePageField, WordPageSetup.Default with { FooterPageNumbering = "pageOfTotal" });
        var restoredXml = ReadPart(ReadParts(restored), footerPath);
        Assert.Equal(["PAGE", "NUMPAGES"], restoredXml.Descendants(W + "instrText").Select(field => field.Value.Trim()));
        Assert.All(footerWithOneField.Descendants(W + "r").Zip(restoredXml.Descendants(W + "r")),
            runs => Assert.True(XNode.DeepEquals(runs.First, runs.Second)));
        AssertValid(restored);

        using var plain = Edit(restored, WordPageSetup.Default with { FooterPageNumbering = "none" });
        var plainParts = ReadParts(plain);
        AssertPartsPreserved(before, plainParts, footerPath);
        var plainFooter = ReadPart(plainParts, footerPath);
        Assert.True(XNode.DeepEquals(footerWithBothFields.Descendants(W + "r").First(), Assert.Single(plainFooter.Descendants(W + "r"))));
        Assert.Equal("none", ReadPage(plain).FooterPageNumbering);
        Assert.Equal("Project delivery", Assert.Single(ReadPage(plain).FirstFooter).Text);
        AssertValid(plain);
    }

    [Fact]
    public void CreatesNumberedFooterAndWritesStoryDistancesAndFirstPageSetting()
    {
        using var original = CreatePackage("<w:sectPr><w:docGrid w:linePitch='360'/></w:sectPr>");
        var edit = WordPageSetup.Default with
        {
            HeaderDistance = 25.025,
            FooterDistance = 28.5,
            DifferentFirstPage = true,
            FooterText = "Project delivery",
            FooterPageNumbering = "pageOfTotal"
        };
        using var saved = Edit(original, edit);
        var page = ReadPage(saved);
        Assert.Equal(25.05, page.HeaderDistance);
        Assert.Equal(28.5, page.FooterDistance);
        Assert.True(page.DifferentFirstPage);
        Assert.Empty(page.FirstHeader);
        Assert.Empty(page.FirstFooter);
        Assert.Equal("Project delivery\tPage \f of \v", Assert.Single(page.Footer).Text);
        var parts = ReadParts(saved);
        var section = Assert.Single(ReadPart(parts, DocumentPath).Descendants(W + "sectPr"));
        Assert.Equal(["footerReference", "pgSz", "pgMar", "titlePg", "docGrid"],
            section.Elements().Select(element => element.Name.LocalName));
        Assert.Equal("501", (string?)section.Element(W + "pgMar")!.Attribute(W + "header"));
        Assert.Equal("570", (string?)section.Element(W + "pgMar")!.Attribute(W + "footer"));
        var footer = ReadPart(parts, "word/browser-footer.xml");
        Assert.Equal("9360", (string?)footer.Descendants(W + "tabs").Single().Element(W + "tab")?.Attribute(W + "pos"));
        AssertValid(saved);

        using var unchanged = Edit(saved, edit);
        Assert.Equal(saved.ToArray(), unchanged.ToArray());
        using var sameStories = Edit(saved, WordPageSetup.Default with { DifferentFirstPage = false });
        AssertPartsPreserved(parts, ReadParts(sameStories), DocumentPath);
        page = ReadPage(sameStories);
        Assert.False(page.DifferentFirstPage);
        Assert.Equal("pageOfTotal", page.FooterPageNumbering);
        Assert.Equal(25.05, page.HeaderDistance);
        Assert.Equal(28.5, page.FooterDistance);
        AssertValid(sameStories);
    }

    [Fact]
    public void AddsADefaultHeaderWhileKeepingTheSeparateFirstPageHeader()
    {
        const string section = """
            <w:sectPr><w:headerReference w:type="first" r:id="rIdHeader"/><w:titlePg w:val="0"/></w:sectPr>
            """;
        const string header = "<w:p><w:r><w:t>Cover page</w:t></w:r></w:p>";
        using var original = CreatePackage(section, header);
        var page = ReadPage(original);
        Assert.False(page.DifferentFirstPage);
        Assert.Empty(page.Header);
        Assert.Equal("Cover page", Assert.Single(page.FirstHeader).Text);

        using var saved = Edit(original, WordPageSetup.Default with { HeaderText = "Running header", DifferentFirstPage = true });
        page = ReadPage(saved);
        Assert.True(page.DifferentFirstPage);
        Assert.Equal("Running header", Assert.Single(page.Header).Text);
        Assert.Equal("Cover page", Assert.Single(page.FirstHeader).Text);
        var originalParts = ReadParts(original);
        var headerPath = StoryPath(originalParts, "header");
        Assert.Equal(originalParts[headerPath], ReadParts(saved)[headerPath]);
        AssertValid(saved);
    }

    [Fact]
    public void EditsOnlyTheSelectedStoryAndClearsItsTextWithoutRemovingThePart()
    {
        const string header = """
            <w:p w:rsidR="01234567"><w:pPr><w:jc w:val="right"/></w:pPr>
              <w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> Draft header </w:t></w:r>
            </w:p>
            """;
        using var original = CreatePackage("<w:sectPr>" + HeaderReference + FooterReference + "</w:sectPr>", header, Footer);
        var page = ReadPage(original);
        Assert.Equal(" Draft header ", page.HeaderText);
        Assert.Equal("Draft footer", page.FooterText);
        const string replacement = " Final & <approved> ü ";
        using var saved = Edit(original, WordPageSetup.Default with { HeaderText = replacement });
        var originalParts = ReadParts(original);
        var savedParts = ReadParts(saved);
        var headerPath = StoryPath(originalParts, "header");
        AssertPartsPreserved(originalParts, savedParts, headerPath);
        var expectedHeader = ReadPart(originalParts, headerPath);
        expectedHeader.Descendants(W + "t").Single().Value = replacement;
        Assert.True(XNode.DeepEquals(expectedHeader, ReadPart(savedParts, headerPath)));
        page = ReadPage(saved);
        Assert.Equal(replacement, page.HeaderText);
        var line = Assert.Single(page.Header);
        Assert.Equal(replacement, line.Text);
        Assert.Equal("right", line.Align);
        Assert.Equal("Draft footer", Assert.Single(page.Footer).Text);

        using var cleared = Edit(saved, WordPageSetup.Default with { HeaderText = "" });
        var clearedParts = ReadParts(cleared);
        AssertPartsPreserved(savedParts, clearedParts, headerPath);
        Assert.Equal("", Assert.Single(ReadPart(clearedParts, headerPath).Descendants(W + "t")).Value);
        Assert.Equal("", ReadPage(cleared).HeaderText);
        AssertValid(cleared);
        using var repeated = Edit(cleared, WordPageSetup.Default with { HeaderText = "", FooterText = "Draft footer" });
        Assert.Equal(cleared.ToArray(), repeated.ToArray());
    }

    [Theory]
    [InlineData("")]
    [InlineData("<w:sectPr><w:cols w:space='720'/></w:sectPr>")]
    public void CreatesNativePartsAndDefaultReferencesInSectionOrder(string section)
    {
        using var original = CreatePackage(section);
        var page = ReadPage(original);
        Assert.Equal("", page.HeaderText);
        Assert.Equal("", page.FooterText);
        using var unchanged = Edit(original, WordPageSetup.Default with { HeaderText = "", FooterText = "" });
        Assert.Equal(original.ToArray(), unchanged.ToArray());

        var footerText = new string('x', 512);
        using var saved = Edit(original, WordPageSetup.Default with { HeaderText = " Header ", FooterText = footerText });
        var parts = ReadParts(saved);
        var sectionProperties = ReadPart(parts, DocumentPath).Descendants(W + "sectPr").Single();
        string[] expectedOrder = section.Length == 0 ? ["headerReference", "footerReference"] :
            ["headerReference", "footerReference", "cols"];
        Assert.Equal(expectedOrder, sectionProperties.Elements().Select(element => element.Name.LocalName));
        Assert.All(sectionProperties.Elements().Take(2), reference => Assert.Equal("default", (string?)reference.Attribute(W + "type")));
        var originalBody = ReadPart(ReadParts(original), DocumentPath).Descendants(W + "p").Single();
        Assert.True(XNode.DeepEquals(originalBody, ReadPart(parts, DocumentPath).Descendants(W + "p").Single()));
        AssertValid(saved);
        page = ReadPage(saved);
        Assert.Equal(" Header ", page.HeaderText);
        Assert.Equal(page.HeaderText, Assert.Single(page.Header).Text);
        Assert.Equal(footerText, page.FooterText);
        Assert.Equal(footerText, Assert.Single(page.Footer).Text);
    }

    [Theory]
    [InlineData("<w:p/>")]
    [InlineData("<w:p><w:r><w:rPr><w:i/></w:rPr></w:r></w:p>")]
    public void FillsAnEmptyExistingStoryWithoutChangingTheRelationship(string footer)
    {
        using var original = CreatePackage("<w:sectPr>" + FooterReference + "</w:sectPr>", footer: footer);
        Assert.Equal("", ReadPage(original).FooterText);
        using var saved = Edit(original, WordPageSetup.Default with { FooterText = "Filled" });
        Assert.Equal("Filled", ReadPage(saved).FooterText);
        var before = ReadParts(original);
        AssertPartsPreserved(before, ReadParts(saved), StoryPath(before, "footer"));
        AssertValid(saved);
    }

    [Fact]
    public void AllocatesASeparatePartAndRelationshipWhenNamesAreInUse()
    {
        const string existingPath = "/word/browser-header.xml";
        const string headerType = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
        using var original = CreatePackage("", settings: "<w:evenAndOddHeaders w:val='0'/>");
        original.Position = 0;
        using (var package = Package.Open(original, FileMode.Open, FileAccess.ReadWrite))
        {
            var part = package.CreatePart(PackUriHelper.CreatePartUri(new Uri(existingPath, UriKind.Relative)), headerType);
            using var output = part.GetStream(FileMode.Create, FileAccess.Write);
            new XDocument(new XElement(W + "hdr", new XElement(W + "p"))).Save(output);
        }

        using var saved = Edit(original, WordPageSetup.Default with { HeaderText = "New header" });
        var savedParts = ReadParts(saved);
        Assert.Equal(ReadParts(original)[existingPath[1..]], savedParts[existingPath[1..]]);
        Assert.Contains("word/browser-header1.xml", savedParts.Keys);
        var reference = Assert.Single(ReadPart(savedParts, DocumentPath).Descendants(W + "headerReference"));
        Assert.Equal("rIdBrowserHeader1", (string?)reference.Attribute(R + "id"));
        Assert.Equal("New header", ReadPage(saved).HeaderText);
        AssertValid(saved);
    }

    [Fact]
    public void KeepsFieldRenderingAndPreservesTheFieldDuringOtherPageSetupEdits()
    {
        const string header = "<w:p><w:fldSimple w:instr='PAGE'><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>";
        using var original = CreatePackage("<w:sectPr>" + HeaderReference + "</w:sectPr>", header);
        var page = ReadPage(original);
        Assert.Null(page.HeaderText);
        Assert.Equal("\f", Assert.Single(page.Header).Text);
        Assert.Throws<InvalidDataException>(() => Edit(original, WordPageSetup.Default with { HeaderText = "" }));
        using var saved = Edit(original, WordPageSetup.Default with { Left = 64, FooterText = "New footer" });
        var originalParts = ReadParts(original);
        var headerPath = StoryPath(originalParts, "header");
        Assert.Equal(originalParts[headerPath], ReadParts(saved)[headerPath]);
        page = ReadPage(saved);
        Assert.Equal(64, page.Left);
        Assert.Equal("\f", Assert.Single(page.Header).Text);
        Assert.Equal("New footer", page.FooterText);
    }

    [Theory]
    [InlineData("<w:p/><w:p/>")]
    [InlineData("<w:p><w:r><w:t>One</w:t></w:r><w:r><w:t>Two</w:t></w:r></w:p>")]
    [InlineData("<w:p><w:r><w:t>Two</w:t><w:br/><w:t>lines</w:t></w:r></w:p>")]
    [InlineData("<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden</w:t></w:r></w:p>")]
    [InlineData("<w:p><w:ins w:id='1' w:author='Author'><w:r><w:t>Pending</w:t></w:r></w:ins></w:p>")]
    [InlineData("<w:p><w:permStart w:id='1' w:edGrp='everyone'/><w:r><w:t>Range</w:t></w:r><w:permEnd w:id='1'/></w:p>")]
    [InlineData("<w:p><w:r><w:t>")]
    public void RejectsUnsupportedOrMalformedStoryWithoutApplyingOtherChanges(string header)
    {
        using var original = CreatePackage("<w:sectPr>" + HeaderReference + FooterReference + "</w:sectPr>", header, Footer);
        var bytes = original.ToArray();
        var page = ReadPage(original);
        Assert.Null(page.HeaderText);
        Assert.Equal("Draft footer", page.FooterText);
        Assert.Throws<InvalidDataException>(() => Edit(original,
            WordPageSetup.Default with { HeaderText = "Replace", FooterText = "Other edit", Left = 64 }));
        Assert.Equal(bytes, original.ToArray());
    }

    [Theory]
    [InlineData("<w:sectPr><w:titlePg w:val='unknown'/></w:sectPr>", "")]
    [InlineData("<w:sectPr/>", "<w:evenAndOddHeaders/>")]
    [InlineData("<w:sectPr><w:headerReference w:type='even' r:id='rIdHeader'/></w:sectPr>", "")]
    [InlineData("<w:p><w:pPr><w:sectPr/></w:pPr></w:p><w:sectPr/>", "")]
    [InlineData("<w:sectPr/>", "<w:trackRevisions/>")]
    [InlineData("<w:sectPr/>", "<w:documentProtection w:edit='readOnly' w:enforcement='1'/>")]
    public void RequiresAnEditableSingleSectionWithDefaultStories(string section, string settings)
    {
        using var original = CreatePackage(section, header: Footer, settings: settings);
        var page = ReadPage(original);
        Assert.Null(page.HeaderText);
        Assert.Null(page.FooterText);
        Assert.Throws<InvalidDataException>(() => Edit(original, WordPageSetup.Default with { HeaderText = "New header" }));
    }

    [Theory]
    [InlineData(" PAGE \\* ROMAN ", "", "", "")]
    [InlineData(" PAGE ", " w:fldLock='true'", "", "")]
    [InlineData(" PAGE ", "", "<w:r><w:t>Unrelated suffix</w:t></w:r>", "")]
    [InlineData(" PAGE ", "", "", "<w:pgNumType w:start='4'/>")]
    [InlineData(" PAGE ", "", "", "<w:titlePg/><w:titlePg/>")]
    [InlineData(" PAGE ", "", "", FirstFooterReference + FirstFooterReference)]
    public void RejectsUnsupportedNumberedFootersWithoutApplyingOtherChanges(string instruction, string markerAttributes,
        string suffix, string sectionSettings)
    {
        var footer = "<w:p>" + FooterLabel + FooterPagePrefix + Field(instruction, "1", markerAttributes) + suffix + "</w:p>";
        using var original = CreatePackage("<w:sectPr>" + FooterReference + sectionSettings + "</w:sectPr>", footer: footer);
        var bytes = original.ToArray();
        var page = ReadPage(original);
        Assert.Null(page.FooterText);
        Assert.Null(page.FooterPageNumbering);
        Assert.Throws<InvalidDataException>(() => Edit(original, WordPageSetup.Default with { FooterText = "Edited" }));
        Assert.Throws<InvalidDataException>(() => Edit(original, WordPageSetup.Default with
        {
            Left = 64, FooterPageNumbering = "none"
        }));
        Assert.Equal(bytes, original.ToArray());
    }

    [Fact]
    public void NeverCreatesAReplacementForAnUnresolvedDefaultReference()
    {
        using var original = CreatePackage("<w:sectPr>" + HeaderReference + "</w:sectPr>");
        Assert.Null(ReadPage(original).HeaderText);
        Assert.Throws<InvalidDataException>(() => Edit(original, WordPageSetup.Default with { HeaderText = "Replacement" }));
    }

    [Fact]
    public void RejectsEditingAndCreatingStoriesWithHiddenDefaultFormatting()
    {
        const string styles = """
            <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>
              <w:rPr><w:vanish/></w:rPr>
            </w:style>
            """;
        using var original = CreatePackage("<w:sectPr>" + HeaderReference + "</w:sectPr>", header: Footer, styles: styles);
        var page = ReadPage(original);
        Assert.Null(page.HeaderText);
        Assert.Null(page.FooterText);
        Assert.Throws<InvalidDataException>(() => Edit(original, WordPageSetup.Default with { HeaderText = "Replacement" }));
        Assert.Throws<InvalidDataException>(() => Edit(original, WordPageSetup.Default with { FooterText = "New footer" }));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RejectsAStorySharedByTwoRelationshipsToTheSamePart(bool firstUsesAlias)
    {
        const string firstAlias = "<w:headerReference w:type='first' r:id='rIdAlias'/><w:titlePg/>";
        using var original = CreatePackage("<w:sectPr>" + HeaderReference + (firstUsesAlias ? firstAlias : "") +
            "</w:sectPr>", header: Footer);
        original.Position = 0;
        using (var zip = new ZipArchive(original, ZipArchiveMode.Update, leaveOpen: true))
        {
            var entry = zip.GetEntry(RelationshipsPath)!;
            XDocument relationships;
            using (var source = entry.Open())
                relationships = XDocument.Load(source);
            var alias = new XElement(Assert.Single(relationships.Root!.Elements()));
            alias.SetAttributeValue("Id", "rIdAlias");
            relationships.Root!.Add(alias);
            entry.Delete();
            using var target = zip.CreateEntry(RelationshipsPath).Open();
            relationships.Save(target);
        }

        var page = ReadPage(original);
        Assert.Equal("Draft footer", Assert.Single(page.Header).Text);
        Assert.Null(page.HeaderText);
        Assert.Equal(firstUsesAlias, page.FirstHeaderShared);
        Assert.Null(page.FirstHeaderText);
        Assert.Throws<InvalidDataException>(() => Edit(original, WordPageSetup.Default with { HeaderText = "Replacement" }));
        if (firstUsesAlias)
            Assert.Throws<InvalidDataException>(() => Edit(original, WordPageSetup.Default with { FirstHeaderText = "Replacement" }));
    }

    [Fact]
    public void RejectsInvalidCharactersAndOverlongText()
    {
        using var original = CreatePackage("");
        foreach (var text in new[] { new string('x', 513), "a\tb", "a\nb", "a\rb", "a\u007fb", "a\u2028b", "\ud800", "\ufffe" })
        {
            var edit = WordPageSetup.Default with { HeaderText = text };
            Assert.False(edit.IsValid());
            Assert.Throws<InvalidDataException>(() => Edit(original, edit));
            var firstEdit = WordPageSetup.Default with { DifferentFirstPage = true, FirstFooterText = text };
            Assert.False(firstEdit.IsValid());
            Assert.Throws<InvalidDataException>(() => Edit(original, firstEdit));
        }
    }

    [Fact]
    public void JsonKeepsStoryTextOptionalAndPageDimensionsRequired()
    {
        const string dimensions = """
            "width":612,"height":792,"top":72,"right":72,"bottom":72,"left":72
            """;
        var omitted = JsonSerializer.Deserialize<WordPageSetup>("{" + dimensions + "}", JsonSerializerOptions.Web);
        Assert.Equal(WordPageSetup.Default, omitted);
        var supplied = JsonSerializer.Deserialize<WordPageSetup>(
            "{" + dimensions + ",\"headerText\":null,\"footerText\":\"\"}", JsonSerializerOptions.Web);
        Assert.Equal(WordPageSetup.Default with { FooterText = "" }, supplied);
        var settings = JsonSerializer.Deserialize<WordPageSetup>("{" + dimensions +
            ",\"headerDistance\":18,\"footerDistance\":24,\"differentFirstPage\":true,\"footerPageNumbering\":\"page\"}",
            JsonSerializerOptions.Web);
        Assert.Equal(WordPageSetup.Default with
        {
            HeaderDistance = 18, FooterDistance = 24, DifferentFirstPage = true, FooterPageNumbering = "page"
        }, settings);
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<WordPageSetup>("{\"headerText\":\"New\"}", JsonSerializerOptions.Web));

        using var original = CreatePackage("<w:sectPr>" + HeaderReference + "</w:sectPr>");
        var layout = JsonSerializer.SerializeToElement(ReadPage(original), JsonSerializerOptions.Web);
        Assert.Equal(JsonValueKind.Null, layout.GetProperty("headerText").ValueKind);
        Assert.Equal("", layout.GetProperty("footerText").GetString());
        Assert.Equal("none", layout.GetProperty("footerPageNumbering").GetString());
        Assert.False(layout.GetProperty("differentFirstPage").GetBoolean());
        Assert.Empty(layout.GetProperty("firstHeader").EnumerateArray());
        Assert.Empty(layout.GetProperty("firstFooter").EnumerateArray());

        var firstEdit = JsonSerializer.Deserialize<WordPageSetup>("{" + dimensions +
            ",\"firstHeaderText\":\"\",\"firstFooterText\":\"Cover\"}", JsonSerializerOptions.Web);
        Assert.Equal(WordPageSetup.Default with { FirstHeaderText = "", FirstFooterText = "Cover" }, firstEdit);
        using var shared = CreatePackage("<w:sectPr>" + FooterReference + FirstFooterReference + "<w:titlePg/></w:sectPr>",
            footer: Footer);
        layout = JsonSerializer.SerializeToElement(ReadPage(shared), JsonSerializerOptions.Web);
        Assert.Equal("", layout.GetProperty("firstHeaderText").GetString());
        Assert.Equal("Draft footer", layout.GetProperty("firstFooterText").GetString());
        Assert.False(layout.GetProperty("firstHeaderShared").GetBoolean());
        Assert.True(layout.GetProperty("firstFooterShared").GetBoolean());
    }

    private static string NumberedFooterRuns() =>
        FooterLabel + FooterPagePrefix + Field(" PAGE ", "1") + FooterPageSeparator + Field(" NUMPAGES ", "7");

    private static string Field(string instruction, string cached, string markerAttributes = "") => $"""
        <w:r><w:fldChar w:fldCharType="begin"{markerAttributes}/></w:r>
        <w:r><w:instrText xml:space="preserve">{instruction}</w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:rPr><w:b/></w:rPr><w:t>{cached}</w:t></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
        """;

    private static MemoryStream CreatePackage(string section, string? header = null, string? footer = null, string settings = "",
        string styles = "", string? firstHeader = null, string? firstFooter = null)
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            if (header is not null)
                Write(main.AddNewPart<HeaderPart>("rIdHeader"), "hdr", header);
            if (footer is not null)
                Write(main.AddNewPart<FooterPart>("rIdFooter"), "ftr", footer);
            if (firstHeader is not null)
                Write(main.AddNewPart<HeaderPart>("rIdFirstHeader"), "hdr", firstHeader);
            if (firstFooter is not null)
                Write(main.AddNewPart<FooterPart>("rIdFirstFooter"), "ftr", firstFooter);
            if (settings.Length != 0)
                Write(main.AddNewPart<DocumentSettingsPart>("rIdBrowserHeader"), "settings", settings);
            if (styles.Length != 0)
                Write(main.AddNewPart<StyleDefinitionsPart>(), "styles", styles);
            Write(main, "document", "<w:body><w:p><w:r><w:t>Body</w:t></w:r></w:p>" + section + "</w:body>");
        }
        return stream;

        static void Write(OpenXmlPart part, string root, string content)
        {
            using var xml = new MemoryStream(Encoding.UTF8.GetBytes($"<w:{root} xmlns:w='{W}' xmlns:r='{R}'>{content}</w:{root}>"));
            part.FeedData(xml);
        }
    }

    private static MemoryStream Edit(MemoryStream stream, WordPageSetup edit)
    {
        stream.Position = 0;
        return WordEditingPackage.EditPageSetup(stream, edit);
    }

    private static WordPageLayout ReadPage(MemoryStream stream)
    {
        stream.Position = 0;
        return Assert.IsType<WordPageLayout>(WordEditingPackage.ReadView(stream).Layout.Page);
    }

    private static Dictionary<string, byte[]> ReadParts(MemoryStream stream)
    {
        stream.Position = 0;
        using var zip = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        var parts = new Dictionary<string, byte[]>();
        foreach (var entry in zip.Entries)
        {
            using var input = entry.Open();
            using var bytes = new MemoryStream();
            input.CopyTo(bytes);
            parts.Add(entry.FullName, bytes.ToArray());
        }
        return parts;
    }

    private static XDocument ReadPart(Dictionary<string, byte[]> parts, string path)
    {
        using var stream = new MemoryStream(parts[path]);
        return XDocument.Load(stream, LoadOptions.PreserveWhitespace);
    }

    private static string StoryPath(Dictionary<string, byte[]> parts, string kind) =>
        Assert.Single(parts.Keys, path => path.StartsWith("word/" + kind, StringComparison.Ordinal) &&
            path.EndsWith(".xml", StringComparison.Ordinal));

    private static void AssertPartsPreserved(Dictionary<string, byte[]> before, Dictionary<string, byte[]> after, string changedPath)
    {
        Assert.Equal(before.Keys.Order(), after.Keys.Order());
        foreach (var (path, bytes) in before)
            if (path != changedPath)
                Assert.Equal(bytes, after[path]);
    }

    private static void AssertValid(MemoryStream stream)
    {
        stream.Position = 0;
        using var document = WordprocessingDocument.Open(stream, false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document).Select(error => error.Description));
    }
}
