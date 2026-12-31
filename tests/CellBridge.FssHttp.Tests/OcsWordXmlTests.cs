using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.TestFixtures;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsWordXmlTests
{
    private const string Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string Word14 = "http://schemas.microsoft.com/office/word/2010/wordml";
    private const string MarkupCompatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private static readonly XNamespace W = Word;
    private static readonly XNamespace W14 = Word14;

    [Fact]
    public void ReadsMinimalDocxAndTreatsRunSplitsAsUnchanged()
    {
        using var package = new ZipArchive(new MemoryStream(MinimalDocx.Create("One & two")));
        using var entry = package.GetEntry("word/document.xml")!.Open();
        var original = OcsWordXml.Read(entry, default);
        var document = original.Document;
        var paragraph = Assert.Single(document.Paragraphs);
        Assert.Equal(0u, paragraph.ParagraphId);
        Assert.Equal(0u, paragraph.TextId);
        Assert.Equal("One & two", Assert.Single(paragraph.Runs).Text);
        Assert.Equal(11906, document.Section.Width);
        Assert.Equal(1417, document.Section.Top);

        document.Paragraphs[0] = paragraph with { Runs = [new("One "), new("& two")] };
        using var output = new MemoryStream();
        Assert.False(original.Write(document, output, default));
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void WritesUnicodeControlsAndFormattingOnForwardOnlyStreams()
    {
        using var input = new ForwardOnlyStream();
        input.Load(Encoding.UTF8.GetBytes(DocumentXml("<w:p/>")));
        var original = OcsWordXml.Read(input, default);
        using var output = new ForwardOnlyStream();
        var style = new OcsWordStyle(Bold: true, Italic: true, Underline: true, Strike: true, HalfPoints: 27, ColorRgb: 0xC040A0);
        const string text = " \tÆ字😀العربية<&>\v tail ";
        var document = new OcsWordDocument([new([new(text, style), new("next")], style, OcsWordAlignment.Center), new([])]);
        Assert.True(original.Write(document, output, default));
        var xml = output.Xml;
        Assert.Contains("xml:space=\"preserve\"", xml, StringComparison.Ordinal);
        Assert.Contains("<w:tab", xml, StringComparison.Ordinal);
        Assert.Contains("<w:br", xml, StringComparison.Ordinal);
        Assert.Contains("<w:bCs", xml, StringComparison.Ordinal);
        Assert.Contains("C040A0", xml, StringComparison.Ordinal);

        var roundTrip = Read(xml).Document;
        Assert.Equal(OcsWordAlignment.Center, roundTrip.Paragraphs[0].Alignment);
        Assert.Equal(style, roundTrip.Paragraphs[0].Mark);
        Assert.Equal(new OcsWordRun(text, style), roundTrip.Paragraphs[0].Runs[0]);
        Assert.Equal(new OcsWordRun("next"), roundTrip.Paragraphs[0].Runs[1]);
        Assert.Empty(roundTrip.Paragraphs[1].Runs);
    }

    [Fact]
    public void RetainsOriginalXmlAndIdsThroughParagraphEdits()
    {
        const string first = "<w:p w14:paraId='00000001' w14:textId='0000000A'><w:pPr><w:pStyle w:val='Normal'/><w:rPr><w:b /></w:rPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>hi</w:t></w:r></w:p>";
        const string unchanged = "<w:p w14:paraId='00000002' w14:textId='0000000B' ><w:r><w:t>😀 &amp; <![CDATA[<there>]]></w:t></w:r></w:p>";
        const string deleted = "<w:p w14:paraId='00000003'><w:r><w:t>deleted</w:t></w:r></w:p>";
        const string blank = "<w:p w14:paraId='00000004' />";
        const string section = "<w:sectPr><w:pgSz w:w='11906' w:h='16838' /></w:sectPr>";
        var original = Read(DocumentXml(first + "\r\n" + unchanged + "\r" + deleted + "\n" + blank + section));
        var originalModel = original.Document;
        var edited = originalModel with
        {
            Paragraphs =
            [
                originalModel.Paragraphs[0] with { Runs = [new("bye", new(Bold: true))], TextId = 0xC },
                originalModel.Paragraphs[1],
                new([new("inserted")]),
                originalModel.Paragraphs[3]
            ]
        };
        var xml = Write(original, edited);
        Assert.Contains(unchanged, xml, StringComparison.Ordinal);
        Assert.Contains(blank, xml, StringComparison.Ordinal);
        Assert.Contains(section, xml, StringComparison.Ordinal);
        Assert.Contains("<w:rPr><w:b /></w:rPr>", xml, StringComparison.Ordinal);
        Assert.Contains("<w:pStyle w:val='Normal'/>", xml, StringComparison.Ordinal);
        Assert.DoesNotContain("deleted", xml, StringComparison.Ordinal);
        Assert.DoesNotContain("0000000A", xml, StringComparison.Ordinal);
        var paragraphs = XDocument.Parse(xml).Descendants(W + "p").ToArray();
        Assert.Equal("00000001", (string?)paragraphs[0].Attribute(XName.Get("paraId", Word14)));
        Assert.Equal("0000000C", (string?)paragraphs[0].Attribute(W14 + "textId"));
        Assert.Equal("00000004", (string?)paragraphs[3].Attribute(XName.Get("paraId", Word14)));
        Assert.Equal("😀 & <there>", Read(xml).Document.Paragraphs[1].Runs[0].Text);

        originalModel.Paragraphs[0].Runs[0] = new("external mutation");
        Assert.Equal("hi", original.Document.Paragraphs[0].Runs[0].Text);
        using var output = new MemoryStream();
        Assert.False(original.Write(original.Document, output, default));
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void AlignsInsertionAndDeletionWithoutReassigningUnchangedIds()
    {
        const string first = "<w:p w14:paraId='00000001'><w:r><w:t>first</w:t></w:r></w:p>";
        const string second = "<w:p w14:paraId='00000002'><w:r><w:t>second</w:t></w:r></w:p>";
        const string third = "<w:p w14:paraId='00000003'><w:r><w:t>third</w:t></w:r></w:p>";
        var original = Read(DocumentXml(first + second + third));
        var model = original.Document;
        var insertion = new OcsWordParagraph([new("inserted")]) { ParagraphId = 9, TextId = 0xA };
        var xml = Write(original, model with { Paragraphs = [insertion, model.Paragraphs[0], model.Paragraphs[2]] });
        Assert.Contains(first, xml, StringComparison.Ordinal);
        Assert.Contains(third, xml, StringComparison.Ordinal);
        Assert.DoesNotContain("00000002", xml, StringComparison.Ordinal);
        Assert.Equal((9u, 0xAu), ReadIds(Read(xml).Document)[0]);
    }

    [Fact]
    public void KeepsTheIdOfAReformattedParagraphBesideAnInsertion()
    {
        var original = Read(DocumentXml("<w:p w14:paraId='00000001'><w:r><w:t>original</w:t></w:r></w:p>"));
        var document = original.Document;
        var reformatted = document.Paragraphs[0] with { Runs = [new("original", new(Italic: true))] };
        var xml = Write(original, document with { Paragraphs = [new([new("inserted")]), reformatted] });
        var paragraphs = XDocument.Parse(xml).Descendants(W + "p").ToArray();
        var id = XName.Get("paraId", Word14);
        Assert.Equal("00000002", (string?)paragraphs[0].Attribute(id));
        Assert.Equal("00000001", (string?)paragraphs[1].Attribute(id));
    }

    [Fact]
    public void UsesSuppliedIdsAcrossEditsWithRepeatedText()
    {
        const string first = "<w:p w14:paraId='0000000A' w14:textId='00000011' w:rsidR='000000AA'><w:r><w:t>same</w:t></w:r></w:p>";
        const string second = "<w:p w14:paraId='0000000B' w14:textId='00000012' w:rsidR='000000BB'><w:r><w:t>same</w:t></w:r></w:p>";
        const string third = "<w:p w14:paraId='0000000C' w14:textId='00000013' w:rsidR='000000CC'><w:r><w:t>same</w:t></w:r></w:p>";
        var original = Read(DocumentXml(first + second + third));
        var document = original.Document;
        Assert.Equal([(0xAu, 0x11u), (0xBu, 0x12u), (0xCu, 0x13u)], ReadIds(document));
        var edited = document with
        {
            Paragraphs =
            [
                new([new("same")]) { ParagraphId = 0xD, TextId = 0x14 },
                document.Paragraphs[2] with { Runs = [new("changed")], TextId = 0x15 },
                document.Paragraphs[0]
            ]
        };
        var xml = Write(original, edited);
        Assert.Contains(first, xml, StringComparison.Ordinal);
        var paragraphs = XDocument.Parse(xml).Descendants(W + "p").ToArray();
        Assert.Null(paragraphs[0].Attribute(W + "rsidR"));
        Assert.Equal("000000CC", (string?)paragraphs[1].Attribute(W + "rsidR"));
        Assert.DoesNotContain("000000BB", xml, StringComparison.Ordinal);
        Assert.Equal([(0xDu, 0x14u), (0xCu, 0x15u), (0xAu, 0x11u)], ReadIds(Read(xml).Document));
    }

    [Fact]
    public void MatchesIdlessDuplicatesByFormattingBeforeTextAndKeepsSourceOrderWithinEachMatch()
    {
        const string bold = "<w:p w14:paraId='00000001'><w:r><w:rPr><w:b/></w:rPr><w:t>same</w:t></w:r></w:p>";
        const string firstPlain = "<w:p w14:paraId='00000002'><w:r><w:t>same</w:t></w:r></w:p>";
        const string secondPlain = "<w:p w14:paraId='00000003'><w:r><w:t>sa</w:t></w:r><w:r><w:t>me</w:t></w:r></w:p>";
        var original = Read(DocumentXml(bold + firstPlain + secondPlain));
        var edited = new OcsWordDocument([
            new([new("inserted")]) { ParagraphId = 4 },
            new([new("sa"), new("me")]),
            new([new("same")]),
            new([new("same", new(Italic: true))])
        ]);

        var xml = Write(original, edited);

        Assert.Contains(firstPlain, xml, StringComparison.Ordinal);
        Assert.Contains(secondPlain, xml, StringComparison.Ordinal);
        var paragraphs = Read(xml).Document.Paragraphs;
        Assert.Equal([4u, 2u, 3u, 1u], paragraphs.Select(p => p.ParagraphId));
        Assert.Equal(new OcsWordStyle(Italic: true), Assert.Single(paragraphs[^1].Runs).Style);
    }

    [Fact]
    public void IgnoresBinaryAssignedIdsForAnUnchangedUnlabeledParagraph()
    {
        var original = Read(DocumentXml("<w:p/><w:p w14:paraId='00000001' w14:textId='00000009'/>"));
        var document = original.Document;
        Assert.Equal([(0u, 0u), (1u, 9u)], ReadIds(document));
        document.Paragraphs[0] = document.Paragraphs[0] with { ParagraphId = 2, TextId = 0x77777777 };
        using var output = new MemoryStream();
        Assert.False(original.Write(document, output, default));
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void EmitsAnImplicitSourceIdWhenDeletionWouldOtherwiseReassignIt()
    {
        const string unlabeled = "<w:p w:rsidR='00000099'><w:r><w:t>keep</w:t></w:r></w:p>";
        var original = Read(DocumentXml("<w:p w14:paraId='00000001'/>" + unlabeled));
        var document = original.Document;
        var keep = document.Paragraphs[1] with { ParagraphId = 2, TextId = 0x77777777 };
        var xml = Write(original, document with { Paragraphs = [keep] });
        Assert.Equal([(2u, 0x77777777u)], ReadIds(Read(xml).Document));
        Assert.Contains("w:rsidR=\"00000099\"", xml, StringComparison.Ordinal);
        Assert.Contains("<w:r><w:t>keep</w:t></w:r>", xml, StringComparison.Ordinal);
    }

    [Fact]
    public void RetainsImplicitIdentitiesWhenUnlabeledParagraphsMove()
    {
        const string first = "<w:p><w:r><w:t>first</w:t></w:r></w:p>";
        const string second = "<w:p><w:r><w:t>second</w:t></w:r></w:p>";
        var original = Read(DocumentXml(first + second));
        var model = original.Document;
        var xml = Write(original, model with
        {
            Paragraphs =
            [
                model.Paragraphs[1] with { ParagraphId = 2 },
                model.Paragraphs[0] with { ParagraphId = 1 }
            ]
        });
        Assert.Contains(second, xml, StringComparison.Ordinal);
        var reordered = Read(xml).Document;
        Assert.Equal([(0u, 0u), (1u, 0x77777777u)], ReadIds(reordered));
        // The next binary write reserves explicit ID 1 and assigns ID 2 to the first paragraph.
        Assert.Equal("second", reordered.Paragraphs[0].Runs[0].Text);
        Assert.Equal("first", reordered.Paragraphs[1].Runs[0].Text);
    }

    [Fact]
    public void AllocatesMissingIdsAndDeclaresAnUnambiguousIgnorableNamespace()
    {
        var original = Read($"<w14:document xmlns:w14='{Word}' xmlns:mc='urn:original'><w14:body><w14:p/></w14:body></w14:document>");
        var document = original.Document with
        {
            Paragraphs = [new([new("first")]), new([new("second")]) { ParagraphId = 1, TextId = 0x7FFFFFFF }, new([new("third")])]
        };
        var xml = Write(original, document);
        Assert.Equal([(2u, 0x77777777u), (1u, 0x7FFFFFFFu), (3u, 0x77777777u)], ReadIds(Read(xml).Document));
        foreach (var paragraph in XDocument.Parse(xml).Descendants(W + "p"))
        {
            var ignorable = (string)paragraph.Attribute(XName.Get("Ignorable", MarkupCompatibility))!;
            Assert.Equal(W14, paragraph.GetNamespaceOfPrefix(ignorable));
            Assert.Equal(W, paragraph.GetNamespaceOfPrefix("w14"));
        }
        Assert.Contains("xmlns:mc='urn:original'", xml, StringComparison.Ordinal);
    }

    [Fact]
    public void KeepsParagraphContentsWhenOnlyTheTextIdChanges()
    {
        const string contents = "<w:r/>  <w:r><w:t>text</w:t></w:r>";
        var original = Read(DocumentXml("<w:p w14:paraId='00000001' w14:textId='00000002'>" + contents + "</w:p>"));
        var document = original.Document;
        document.Paragraphs[0] = document.Paragraphs[0] with { TextId = 3 };
        var xml = Write(original, document);
        Assert.Contains(contents, xml, StringComparison.Ordinal);
        Assert.Equal([(1u, 3u)], ReadIds(Read(xml).Document));
    }

    [Fact]
    public void RejectsInvalidOutputIdsBeforeWriting()
    {
        var original = Read(DocumentXml("<w:p/>"));
        using var output = new MemoryStream();
        Assert.Throws<InvalidDataException>(() =>
            original.Write(new([new([]) { ParagraphId = 0x80000000 }]), output, default));
        Assert.Throws<InvalidDataException>(() =>
            original.Write(new([new([]) { TextId = 0x80000000 }]), output, default));
        Assert.Throws<InvalidDataException>(() =>
            original.Write(new([new([]) { ParagraphId = 1 }, new([]) { ParagraphId = 1 }]), output, default));
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void CopiesUnchangedUnicodeAcrossSourcePages()
    {
        const string begin = "<w:p><w:r><w:t>";
        var text = new string('a', 4095 - DocumentXml(begin).IndexOf("</w:body>", StringComparison.Ordinal)) + "😀";
        var unchanged = begin + text + "</w:t></w:r></w:p>";
        var original = Read(DocumentXml(unchanged + "<w:p/>"));
        var model = original.Document;
        model.Paragraphs[1] = new([new("changed")]);
        var xml = Write(original, model);
        Assert.Contains(unchanged, xml, StringComparison.Ordinal);
        Assert.Equal(text, Read(xml).Document.Paragraphs[0].Runs[0].Text);
    }

    [Fact]
    public void TranscodesUtf16AndPreservesLocalNamespacesOnChangedParagraphs()
    {
        const string source = "<?xml version='1.0' encoding='utf-16' standalone='yes'?>\r\n" +
            "<document xmlns='" + Word + "' xmlns:w='urn:other'><body>" +
            "<p xmlns:z='" + Word + "'><pPr xmlns:q='" + Word + "'><q:rPr><q:b/></q:rPr></pPr>" +
            "<r xmlns:v='" + Word + "'><v:rPr><v:i/></v:rPr><t>before</t></r></p></body></document>";
        using var input = new MemoryStream(Encoding.Unicode.GetPreamble().Concat(Encoding.Unicode.GetBytes(source)).ToArray());
        var original = OcsWordXml.Read(input, default);
        var model = original.Document;
        var paragraph = Assert.Single(model.Paragraphs);
        model.Paragraphs[0] = paragraph with { Alignment = OcsWordAlignment.Justify, Runs = [new("after", new(Italic: true))] };
        var xml = Write(original, model);
        Assert.StartsWith("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>", xml, StringComparison.Ordinal);
        Assert.Contains("xmlns:w='urn:other'", xml, StringComparison.Ordinal);
        var updated = Assert.Single(Read(xml).Document.Paragraphs);
        Assert.Equal(OcsWordAlignment.Justify, updated.Alignment);
        Assert.True(updated.Mark.Bold);
        Assert.Equal(new OcsWordRun("after", new(Italic: true)), Assert.Single(updated.Runs));
    }

    [Fact]
    public void RoundTripsSectionGeometryAndCopiesUnchangedSectionChildren()
    {
        const string size = "<w:pgSz w:w='16838' w:h='11906' w:orient='landscape'/>";
        const string margins = "<w:pgMar w:top='-1440' w:right='1200' w:bottom='1650' w:left='1300' w:header='708' w:footer='709' w:gutter='12'/>";
        const string columns = "<w:cols w:space='708'/>";
        const string grid = "<w:docGrid w:linePitch='380'/>";
        var original = Read(DocumentXml("<w:p w14:paraId='00000001'/><w:sectPr w:rsidR='00000012'>" +
            size + margins + columns + grid + "</w:sectPr>"));
        var model = original.Document;
        Assert.Equal(new(16838, 11906, true, -1440, 1200, 1650, 1300, 708, 709, 12, 708, 380), model.Section);
        var section = model.Section with { Width = 17200, Landscape = false, Left = 900 };
        var xml = Write(original, model with { Section = section });
        Assert.Contains("<w:p w14:paraId='00000001'/>", xml, StringComparison.Ordinal);
        Assert.Contains(columns + grid, xml, StringComparison.Ordinal);
        Assert.Equal(section, Read(xml).Document.Section);
    }

    [Fact]
    public void AddsSectionGeometryToDocumentWithoutExplicitSetup()
    {
        var original = Read(DocumentXml("<w:p/>"));
        var model = original.Document;
        Assert.Equal(new OcsWordSection(), model.Section);
        var changed = model.Section with { LinePitch = 385 };
        Assert.Equal(changed, Read(Write(original, model with { Section = changed })).Document.Section);
    }

    [Theory]
    [InlineData("<w:tbl/>")]
    [InlineData("<w:p><w:ins><w:r><w:t>x</w:t></w:r></w:ins></w:p>")]
    [InlineData("<w:p><w:r><w:fldChar w:fldCharType='begin'/></w:r></w:p>")]
    [InlineData("<w:p><w:commentRangeStart w:id='2'/></w:p>")]
    [InlineData("<w:p><w:r><w:br w:type='page'/></w:r></w:p>")]
    [InlineData("<w:p><w:r><w:rPr><w:color w:val='FF0000' w:themeColor='accent1'/></w:rPr><w:t>x</w:t></w:r></w:p>")]
    [InlineData("<w:p><w:r><w:rPr><w:u w:val='double'/></w:rPr><w:t>x</w:t></w:r></w:p>")]
    [InlineData("<w:p><w:r><w:rPr><w:b/><w:b/></w:rPr><w:t>x</w:t></w:r></w:p>")]
    [InlineData("<w:p><w:r><w:rPr><w:b/><w:bCs w:val='0'/></w:rPr><w:t>x</w:t></w:r></w:p>")]
    [InlineData("<w:p><w:pPr><w:pStyle w:val='Heading1'/></w:pPr></w:p>")]
    [InlineData("<w:p><w:r><w:t>a&#xA;b</w:t></w:r></w:p>")]
    [InlineData("<w:p/><w:sectPr><w:headerReference/></w:sectPr>")]
    [InlineData("<w:p/><w:sectPr><w:pgSz w:w='99' w:h='12000'/></w:sectPr>")]
    [InlineData("<w:p/><w:sectPr><w:cols w:num='2'/></w:sectPr>")]
    [InlineData("<w:p/><w:sectPr><w:docGrid w:type='lines'/></w:sectPr>")]
    [InlineData("<w:p/><w:sectPr/><w:p/>")]
    [InlineData("<w:p w14:paraId='00000001'/><w:p w14:paraId='00000001'/>")]
    [InlineData("<w:p w14:paraId='00000000'/>")]
    [InlineData("<w:p w14:paraId='80000000'/>")]
    [InlineData("<w:p w14:textId='00000000'/>")]
    [InlineData("<w:p w14:textId='80000000'/>")]
    [InlineData("<w:p w14:textId='0001'/>")]
    [InlineData("<w:p>")]
    public void RejectsUnsupportedOrMalformedXml(string body) =>
        Assert.Throws<InvalidDataException>(() => Read(DocumentXml(body)));

    [Fact]
    public void EnforcesByteAndModelLimitsAndCancellation()
    {
        Assert.Throws<InvalidDataException>(() => Read("<!DOCTYPE x [<!ENTITY x 'boom'>]>" + DocumentXml("<w:p/>")));
        Assert.Throws<InvalidDataException>(() => Read(DocumentXml("<w:p/>") + new string(' ', OcsWordDocument.MaxStreamBytes)));
        Assert.Throws<InvalidDataException>(() => Read(DocumentXml("<w:p><w:r><w:t>" +
            new string('a', OcsWordDocument.MaxRunCharacters + 1) + "</w:t></w:r></w:p>")));
        Assert.Throws<InvalidDataException>(() => Read(DocumentXml(string.Concat(Enumerable.Repeat("<w:p/>",
            OcsWordDocument.MaxParagraphs + 1)))));

        var original = Read(DocumentXml("<w:p/>"));
        using var output = new MemoryStream();
        Assert.Throws<InvalidDataException>(() => original.Write(new([new([new("\uD800")])]), output, default));
        var escapableRun = new OcsWordRun(new string('&', OcsWordDocument.MaxRunCharacters));
        var oversized = new OcsWordDocument([new(Enumerable.Repeat(escapableRun, 27).ToArray())]);
        Assert.Throws<InvalidDataException>(() => original.Write(oversized, output, default));
        Assert.Equal(0, output.Length);

        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        using var input = new MemoryStream();
        Assert.Throws<OperationCanceledException>(() => OcsWordXml.Read(input, cancellation.Token));
        Assert.Throws<OperationCanceledException>(() => original.Write(original.Document, output, cancellation.Token));
    }

    [Fact]
    public void BoundedPartMatchesStreamOutputAndSkipsUnchangedDocument()
    {
        var original = Read(DocumentXml("<w:p><w:r><w:t>Untouched</w:t></w:r></w:p><w:p/>"));
        var document = original.Document;
        var budget = new OcsBlobBudget();
        Assert.Null(original.WritePart(document, budget, default));
        Assert.Equal(0, budget.ReservedBytes);

        document.Paragraphs[1] = document.Paragraphs[1] with { Runs = [new(" Changed & 😀\ttext ")] };
        var expected = Write(original, document);
        var part = Assert.IsType<OcsStoredPart>(original.WritePart(document, budget, default));
        using var blob = part.Blob;
        using var input = OcsPartBuffer.Open(part, default);
        using var reader = new StreamReader(input);
        Assert.Equal(expected, reader.ReadToEnd());
    }

    [Fact]
    public void BoundedPartReleasesPagesWhenXmlOrBudgetLimitIsExceeded()
    {
        var original = Read(DocumentXml("<w:p/>"));
        var run = new OcsWordRun(new string('&', OcsWordDocument.MaxRunCharacters));
        var oversized = new OcsWordDocument([new(Enumerable.Repeat(run, 27).ToArray())]);
        var budget = new OcsBlobBudget();
        Assert.Throws<InvalidDataException>(() => original.WritePart(oversized, budget, default));
        Assert.Equal(0, budget.ReservedBytes);

        var smallBudget = new OcsBlobBudget(capacity: 512);
        Assert.Throws<OcsCapacityException>(() => original.WritePart(new([new([run])]), smallBudget, default));
        Assert.Equal(0, smallBudget.ReservedBytes);
    }

    private static string DocumentXml(string content) =>
        $"<w:document xmlns:w='{Word}' xmlns:w14='{Word14}'><w:body>{content}</w:body></w:document>";

    private static (uint ParagraphId, uint TextId)[] ReadIds(OcsWordDocument document) =>
        document.Paragraphs.Select(paragraph => (paragraph.ParagraphId, paragraph.TextId)).ToArray();

    private static OcsWordXml Read(string xml)
    {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        return OcsWordXml.Read(stream, default);
    }

    private static string Write(OcsWordXml original, OcsWordDocument document)
    {
        using var stream = new MemoryStream();
        Assert.True(original.Write(document, stream, default));
        return Encoding.UTF8.GetString(stream.ToArray());
    }

    private sealed class ForwardOnlyStream : Stream
    {
        private readonly MemoryStream stream = new();

        internal void Load(byte[] bytes)
        {
            stream.Write(bytes);
            stream.Position = 0;
        }

        internal string Xml => Encoding.UTF8.GetString(stream.ToArray());
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() => stream.Flush();
        public override int Read(byte[] buffer, int offset, int count) => stream.Read(buffer, offset, Math.Min(11, count));
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => stream.Write(buffer, offset, count);

        protected override void Dispose(bool disposing)
        {
            if (disposing)
                stream.Dispose();
            base.Dispose(disposing);
        }
    }
}
