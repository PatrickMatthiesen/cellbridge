using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.Client.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.Client.Tests;

public sealed class WordPageSetupTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string Paragraph = "<w:p><w:r><w:t>Body text</w:t></w:r></w:p>";
    private static readonly WordPageSetup A4Landscape = new(841.9, 595.3, 54, 72.025, 9.5, 0);

    [Fact]
    public void EditsNativeSizeAndMarginsAndPreservesStoriesAndSectionProperties()
    {
        using var original = CreatePackage(Paragraph + """
            <w:sectPr w:rsidSect="01234567">
              <w:headerReference w:type="default" r:id="rIdHeader"/>
              <w:footerReference w:type="default" r:id="rIdFooter"/>
              <w:pgSz w:w="12240" w:h="15840" w:code="1"/>
              <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="300" w:footer="400" w:gutter="0"/>
              <w:pgNumType w:start="5"/>
              <w:cols w:num="2" w:space="600"/>
              <w:docGrid w:linePitch="360"/>
            </w:sectPr>
            """, stories: true);
        Assert.True(WordEditingPackage.ReadView(original).CanEditPageSetup);

        using var saved = Edit(original, A4Landscape with { Columns = 3 });
        var view = WordEditingPackage.ReadView(saved);
        Assert.True(view.CanEditPageSetup);
        Assert.Equal(A4Landscape with { Right = 72.05 }, PageSetup(view));
        var page = Assert.IsType<WordPageLayout>(view.Layout.Page);
        Assert.Equal(3, page.Columns);
        Assert.Equal(30, page.ColumnGap);
        Assert.Equal(15, page.HeaderDistance);
        Assert.Equal(20, page.FooterDistance);
        Assert.Equal("Header text", Assert.Single(page.Header).Text);
        Assert.Equal("Footer text", Assert.Single(page.Footer).Text);
        Assert.Equal("Body text", Assert.Single(Assert.Single(view.Paragraphs).Runs).Text);

        var originalParts = ReadParts(original);
        var savedParts = ReadParts(saved);
        Assert.Equal(originalParts.Keys.Order(), savedParts.Keys.Order());
        foreach (var path in originalParts.Keys.Where(path => path != "word/document.xml"))
            Assert.Equal(originalParts[path], savedParts[path]);
        var originalSection = ReadSection(originalParts);
        var savedSection = ReadSection(savedParts);
        Assert.Equal("landscape", (string?)savedSection.Element(W + "pgSz")!.Attribute(W + "orient"));
        Assert.Equal("16838", (string?)savedSection.Element(W + "pgSz")!.Attribute(W + "w"));
        Assert.Equal("11906", (string?)savedSection.Element(W + "pgSz")!.Attribute(W + "h"));
        Assert.Equal("1441", (string?)savedSection.Element(W + "pgMar")!.Attribute(W + "right"));
        Assert.Equal("1", (string?)savedSection.Element(W + "pgSz")!.Attribute(W + "code"));
        Assert.Equal("01234567", (string?)savedSection.Attribute(W + "rsidSect"));
        Assert.Equal("3", (string?)savedSection.Element(W + "cols")!.Attribute(W + "num"));
        Assert.Equal("600", (string?)savedSection.Element(W + "cols")!.Attribute(W + "space"));
        Assert.Equal(originalSection.Elements().Select(element => element.Name), savedSection.Elements().Select(element => element.Name));
        foreach (var node in originalSection.Elements().Where(element => element.Name.LocalName is not ("pgSz" or "pgMar" or "cols")))
            Assert.True(XNode.DeepEquals(node, savedSection.Element(node.Name)));
        AssertValid(saved);

        using var marginsOnly = Edit(original, WordPageSetup.Default with { Left = 64 });
        var marginsOnlySection = ReadSection(ReadParts(marginsOnly));
        Assert.True(XNode.DeepEquals(originalSection.Element(W + "pgSz"), marginsOnlySection.Element(W + "pgSz")));
        Assert.True(XNode.DeepEquals(originalSection.Element(W + "cols"), marginsOnlySection.Element(W + "cols")));

        using var portrait = Edit(saved, WordPageSetup.Default);
        Assert.Equal("portrait", (string?)ReadSection(ReadParts(portrait)).Element(W + "pgSz")!.Attribute(W + "orient"));
        portrait.Position = 0;
        Assert.Equal(WordPageSetup.Default, PageSetup(WordEditingPackage.ReadView(portrait)));
    }

    [Theory]
    [InlineData("")]
    [InlineData("<w:sectPr><w:pgNumType w:start='5'/><w:titlePg/><w:docGrid w:linePitch='360'/></w:sectPr>")]
    public void ReopensNativeColumnsAndPageDimensionsInSchemaOrder(string section)
    {
        using var original = CreatePackage(Paragraph + section);
        using var saved = Edit(original, A4Landscape with { Columns = 3, ColumnGap = 24.025 });
        var view = WordEditingPackage.ReadView(saved);
        Assert.True(view.CanEditPageSetup);
        Assert.Equal(A4Landscape with { Right = 72.05 }, PageSetup(view));
        var page = Assert.IsType<WordPageLayout>(view.Layout.Page);
        Assert.Equal(3, page.Columns);
        Assert.Equal(24.05, page.ColumnGap);

        var properties = ReadSection(ReadParts(saved));
        string[] names = section.Length == 0 ? ["pgSz", "pgMar", "cols"] :
            ["pgSz", "pgMar", "pgNumType", "cols", "titlePg", "docGrid"];
        Assert.Equal(names, properties.Elements().Select(element => element.Name.LocalName));
        var columns = properties.Element(W + "cols")!;
        Assert.Equal("3", (string?)columns.Attribute(W + "num"));
        Assert.Equal("481", (string?)columns.Attribute(W + "space"));
        Assert.Equal(section.Length != 0, page.DifferentFirstPage);
        AssertValid(saved);

        var dimensions = PageSetup(view);
        using var unchanged = Edit(saved, dimensions);
        Assert.Equal(saved.ToArray(), unchanged.ToArray());

        using var zeroGap = Edit(saved, dimensions with { ColumnGap = 0 });
        AssertColumns(zeroGap, 3, 0);
        using var singleColumn = Edit(zeroGap, dimensions with { Columns = 1 });
        AssertColumns(singleColumn, 1, 0);
        using var twoColumns = Edit(singleColumn, dimensions with { Columns = 2 });
        AssertColumns(twoColumns, 2, 0);
        AssertValid(twoColumns);
    }

    [Fact]
    public void ReadsNativeDefaultGapWhenPageSetupIsProtected()
    {
        using var original = CreatePackage(Paragraph + "<w:sectPr><w:cols w:num='2' w:equalWidth='true' w:sep='false'/></w:sectPr>",
            "<w:documentProtection w:edit='readOnly' w:enforcement='1'/>");
        var view = WordEditingPackage.ReadView(original);
        Assert.False(view.CanEditPageSetup);
        var page = Assert.IsType<WordPageLayout>(view.Layout.Page);
        Assert.Equal(2, page.Columns);
        Assert.Equal(36, page.ColumnGap);
        Assert.Throws<InvalidDataException>(() => Edit(original, WordPageSetup.Default with { Columns = 3 }));
    }

    [Fact]
    public void ReadsOptionalColumnSettingsAndProjectsThemAsCamelCaseJson()
    {
        const string dimensions = "\"width\":612,\"height\":792,\"top\":72,\"right\":72,\"bottom\":72,\"left\":72";
        var edit = JsonSerializer.Deserialize<WordPageSetup>("{" + dimensions + ",\"columns\":2,\"columnGap\":0}",
            JsonSerializerOptions.Web);
        Assert.Equal(WordPageSetup.Default with { Columns = 2, ColumnGap = 0 }, edit);
        using var original = CreatePackage(Paragraph);
        using var saved = Edit(original, edit!);
        var page = WordEditingPackage.ReadView(saved).Layout.Page;
        using var json = JsonSerializer.SerializeToDocument(page, JsonSerializerOptions.Web);
        Assert.Equal(2, json.RootElement.GetProperty("columns").GetInt32());
        Assert.Equal(0, json.RootElement.GetProperty("columnGap").GetDouble());
    }

    [Theory]
    [InlineData("")]
    [InlineData("<w:sectPr><w:cols w:space='720'/></w:sectPr>")]
    public void ProjectsDefaultsAndInsertsMissingPagePropertiesInSchemaOrder(string section)
    {
        using var original = CreatePackage(Paragraph + section);
        var view = WordEditingPackage.ReadView(original);
        Assert.True(view.CanEditPageSetup);
        Assert.Equal(WordPageSetup.Default, PageSetup(view));
        Assert.Equal(1, view.Layout.Page!.Columns);
        Assert.Equal(36, view.Layout.Page.ColumnGap);

        using var unchanged = Edit(original, WordPageSetup.Default);
        Assert.Equal(original.ToArray(), unchanged.ToArray());
        using var saved = Edit(original, A4Landscape);
        var properties = ReadSection(ReadParts(saved));
        string[] names = section.Length == 0 ? ["pgSz", "pgMar"] : ["pgSz", "pgMar", "cols"];
        Assert.Equal(names, properties.Elements().Select(element => element.Name.LocalName));
        Assert.Equal("720", (string?)properties.Element(W + "pgMar")!.Attribute(W + "header"));
        AssertValid(saved);
    }

    [Theory]
    [InlineData("<w:p><w:pPr><w:sectPr/></w:pPr></w:p><w:sectPr><w:cols w:num='2'/></w:sectPr>", "")]
    [InlineData("<w:p><w:pPr><w:sectPr/></w:pPr></w:p>", "")]
    [InlineData("<w:sectPr><w:cols w:equalWidth='0'><w:col w:w='6000' w:space='720'/><w:col w:w='2640'/></w:cols></w:sectPr>", "")]
    [InlineData("<w:sectPr><w:cols w:num='2' w:sep='true'/></w:sectPr>", "")]
    [InlineData("<w:sectPr><w:cols w:num='2' w:space='bad'/></w:sectPr>", "")]
    [InlineData("<w:sectPr><w:cols w:num='bad'/></w:sectPr>", "")]
    [InlineData("<w:sectPr><w:cols w:num='4'/></w:sectPr>", "")]
    [InlineData("<w:sectPr><w:cols w:num='2' w:unknown='1'/></w:sectPr>", "")]
    [InlineData("<w:sectPr><w:cols w:num='2'/><w:cols w:num='3'/></w:sectPr>", "")]
    [InlineData("<w:sectPr><w:pgMar w:left='4800' w:right='4800'/><w:cols w:num='3' w:space='720'/></w:sectPr>", "")]
    [InlineData("<w:sectPr><w:pgMar w:gutter='200'/></w:sectPr>", "")]
    [InlineData("<w:sectPr><w:pgMar w:top='-240'/></w:sectPr>", "")]
    [InlineData("<w:sectPr><w:pgSz w:w='40000' w:h='15840'/></w:sectPr>", "")]
    [InlineData("<w:sectPr><w:pgSz /><w:pgSz /></w:sectPr>", "")]
    [InlineData("<w:sectPr><w:sectPrChange w:id='2' w:author='Author'><w:sectPr/></w:sectPrChange></w:sectPr>", "")]
    [InlineData("<w:p><w:ins w:id='1' w:author='Author'><w:r><w:t>Pending</w:t></w:r></w:ins></w:p>", "")]
    [InlineData("<w:sectPr/>", "<w:mirrorMargins/>")]
    [InlineData("<w:sectPr/>", "<w:trackRevisions/>")]
    [InlineData("<w:sectPr/>", "<w:documentProtection w:edit='readOnly' w:enforcement='1'/>")]
    public void DeclinesUnsafePageSetupWithoutChangingPackage(string body, string settings)
    {
        using var original = CreatePackage(Paragraph + body, settings);
        var originalBytes = original.ToArray();
        Assert.False(WordEditingPackage.ReadView(original).CanEditPageSetup);
        Assert.Throws<InvalidDataException>(() => Edit(original, A4Landscape));
        Assert.Throws<InvalidDataException>(() => Edit(original, A4Landscape with { Columns = 2, ColumnGap = 0 }));
        Assert.Equal(originalBytes, original.ToArray());
    }

    [Fact]
    public void ValidatesColumnSettingsAgainstTheEffectivePageWidth()
    {
        using var original = CreatePackage(Paragraph);
        var minimum = WordPageSetup.Default with { Width = 540, Columns = 3, ColumnGap = 144 };
        Assert.True(minimum.IsValid());
        using var atMinimum = Edit(original, minimum);
        AssertColumns(atMinimum, 3, 144);

        foreach (var invalid in new[]
        {
            minimum with { Columns = 0 },
            minimum with { Columns = 4 },
            minimum with { ColumnGap = -0.01 },
            minimum with { ColumnGap = 144.01 },
            minimum with { ColumnGap = double.NaN },
            minimum with { ColumnGap = double.PositiveInfinity },
            minimum with { Width = 539.95 },
        })
        {
            Assert.False(invalid.IsValid());
            Assert.Throws<InvalidDataException>(() => Edit(original, invalid));
        }

        var narrow = minimum with { Width = 539.95, Columns = null, ColumnGap = null };
        Assert.Throws<InvalidDataException>(() => Edit(atMinimum, narrow));
        using var reducedGap = Edit(atMinimum, narrow with { ColumnGap = 143.95 });
        AssertColumns(reducedGap, 3, 143.95);
    }

    [Fact]
    public void RejectsDimensionsAndMarginsOutsideProjectionBounds()
    {
        using var original = CreatePackage(Paragraph);
        foreach (var invalid in new[]
        {
            A4Landscape with { Width = 143 },
            A4Landscape with { Height = double.PositiveInfinity },
            A4Landscape with { Bottom = double.NaN },
            A4Landscape with { Top = -1 },
            A4Landscape with { Right = 337 },
            A4Landscape with { HeaderDistance = -0.01 },
            A4Landscape with { FooterDistance = double.NaN },
            A4Landscape with { FooterDistance = 238.14 },
            A4Landscape with { Height = 595.35, Bottom = 238.14 },
        })
        {
            Assert.False(invalid.IsValid());
            Assert.Throws<InvalidDataException>(() => Edit(original, invalid));
        }
    }

    private static WordPageSetup PageSetup(WordEditingView view)
    {
        var page = Assert.IsType<WordPageLayout>(view.Layout.Page);
        return new(page.Width, page.Height, page.Top, page.Right, page.Bottom, page.Left);
    }

    private static void AssertColumns(MemoryStream stream, int count, double gap)
    {
        stream.Position = 0;
        var view = WordEditingPackage.ReadView(stream);
        Assert.True(view.CanEditPageSetup);
        var page = Assert.IsType<WordPageLayout>(view.Layout.Page);
        Assert.Equal(count, page.Columns);
        Assert.Equal(gap, page.ColumnGap);
    }

    private static MemoryStream CreatePackage(string body, string settings = "", bool stories = false)
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            if (stories)
            {
                Write(main.AddNewPart<HeaderPart>("rIdHeader"), "hdr", Paragraph.Replace("Body", "Header"));
                Write(main.AddNewPart<FooterPart>("rIdFooter"), "ftr", Paragraph.Replace("Body", "Footer"));
            }
            if (settings.Length != 0)
                Write(main.AddNewPart<DocumentSettingsPart>(), "settings", settings);
            Write(main, "document", $"<w:body>{body}</w:body>");
        }
        stream.Position = 0;
        return stream;
    }

    private static void Write(OpenXmlPart part, string root, string content)
    {
        const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        using var xml = new MemoryStream(Encoding.UTF8.GetBytes($"<w:{root} xmlns:w='{W}' xmlns:r='{relationships}'>{content}</w:{root}>"));
        part.FeedData(xml);
    }

    private static Dictionary<string, byte[]> ReadParts(MemoryStream stream)
    {
        stream.Position = 0;
        using var zip = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        var parts = new Dictionary<string, byte[]>();
        foreach (var entry in zip.Entries)
        {
            using var input = entry.Open();
            using var content = new MemoryStream();
            input.CopyTo(content);
            parts.Add(entry.FullName, content.ToArray());
        }
        return parts;
    }

    private static XElement ReadSection(Dictionary<string, byte[]> parts)
    {
        using var xml = new MemoryStream(parts["word/document.xml"]);
        return XDocument.Load(xml).Root!.Element(W + "body")!.Elements().Last(element => element.Name == W + "sectPr");
    }

    private static MemoryStream Edit(MemoryStream stream, WordPageSetup edit)
    {
        stream.Position = 0;
        return WordEditingPackage.EditPageSetup(stream, edit);
    }

    private static void AssertValid(MemoryStream stream)
    {
        stream.Position = 0;
        using var document = WordprocessingDocument.Open(stream, false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document).Select(error => error.Description));
    }
}
