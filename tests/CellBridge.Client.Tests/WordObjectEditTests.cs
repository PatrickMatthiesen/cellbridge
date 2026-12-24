using System.Buffers.Binary;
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

public sealed class WordObjectEditTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace Pic = "http://schemas.openxmlformats.org/drawingml/2006/picture";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly byte[] Png = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAAAAADRSSBWAAAAC0lEQVR42mOsZwAAAQQAgZPs07IAAAAASUVORK5CYII=");
    private const string Jpeg = "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAgGBgcGBQgHBwcJCQgKDBQNDAsLDBkSEw8UHRofHh0aHBwgJC4nICIsIxwcKDcpLDAxNDQ0Hyc5PTgyPC4zNDL/wAALCAABAAIBAREA/8QAFAABAAAAAAAAAAAAAAAAAAAAAf/EABQQAQAAAAAAAAAAAAAAAAAAAAD/2gAIAQEAAD8AH//Z";
    private const string Plain = "<w:p><w:r><w:t>original</w:t></w:r></w:p>";
    private const string Picture = """
        <w:p><w:r><w:drawing><wp:inline>
          <wp:extent cx="1828800" cy="914400"/>
          <wp:docPr id="1" name="Photo" title="Title" descr="Before"/>
          <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
            <pic:pic>
              <pic:nvPicPr><pic:cNvPr id="0" name="Image"/><pic:cNvPicPr/></pic:nvPicPr>
              <pic:blipFill><a:blip r:embed="rIdImage"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
              <pic:spPr>
                <a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm>
                <a:prstGeom prst="rect"/>
              </pic:spPr>
            </pic:pic>
          </a:graphicData></a:graphic>
        </wp:inline></w:drawing></w:r></w:p>
        """;

    [Fact]
    public void ReplacesPlainTableTextWithSourceFormattingAndStableOrdinals()
    {
        using var input = Package(Plain + """
            <w:tbl>
              <w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr>
                <w:p><w:pPr><w:jc w:val="center"/></w:pPr>
                  <w:r><w:rPr><w:b/></w:rPr><w:t>prefix cat</w:t></w:r>
                  <w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve"> dog suffix</w:t></w:r>
                </w:p>
              </w:tc></w:tr>
              <w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>
                <w:tc><w:p><w:r><w:t>other</w:t></w:r></w:p></w:tc></w:tr>
            </w:tbl>
            """);
        var view = WordEditingPackage.ReadView(input);
        Assert.Equal([0, 2], Paragraphs(view, 1).Select(p => p.TableParagraph!.Value));
        Assert.All(Paragraphs(view, 1), p => Assert.True(p.CanEditText));
        input.Position = 0;
        using var output = WordEditingPackage.EditObject(input, new(1, 0, "prefix 🦊\tfox\r\n suffix"));

        var paragraphs = Paragraphs(WordEditingPackage.ReadView(output), 1);
        Assert.Collection(paragraphs[0].Runs,
            run => { Assert.True(run.Bold); Assert.Equal("prefix 🦊\t", run.Text); },
            run => { Assert.True(run.Italic); Assert.Equal("fox\n suffix", run.Text); });
        Assert.Equal("center", paragraphs[0].Align);
        Assert.Equal("other", Assert.Single(paragraphs[1].Runs).Text);
        Assert.Equal(2, paragraphs[1].TableParagraph);
        Assert.Equal("prefix 🦊\tfox\n suffix".Length + 2, paragraphs[1].Offset);
        AssertOnlyDocumentChanged(input, output);

        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(1, 1, "hidden continuation")));
    }

    [Fact]
    public void CanClearAndRefillTheOnlyParagraphInATable()
    {
        using var input = Package(Table(Plain));
        using var cleared = WordEditingPackage.EditObject(input, new(0, 0, ""));
        var paragraph = Assert.Single(Paragraphs(WordEditingPackage.ReadView(cleared), 0));
        Assert.Empty(paragraph.Runs);
        Assert.True(paragraph.CanEditText);
        cleared.Position = 0;
        using var refilled = WordEditingPackage.EditObject(cleared, new(0, 0, " <text> "));
        Assert.Equal(" <text> ", Assert.Single(Assert.Single(Paragraphs(WordEditingPackage.ReadView(refilled), 0)).Runs).Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EditsOnlyTheSelectedPictureAndPreservesItsMedia(bool inTable)
    {
        var table = Table(Picture.Replace("id=\"1\"", "id=\"2\"", StringComparison.Ordinal));
        using var input = Package(Picture + table, image: true);
        var before = WordEditingPackage.ReadView(input);
        var tableParagraph = Assert.Single(Paragraphs(before, 1));
        Assert.Equal(0, tableParagraph.TableParagraph);
        Assert.False(tableParagraph.CanEditText);
        Assert.True(tableParagraph.Picture!.CanEdit);
        Assert.True(before.Layout.Blocks[0].Picture!.CanEdit);
        input.Position = 0;
        using var output = WordEditingPackage.EditObject(input, new(inTable ? 1 : 0, inTable ? 0 : null,
            Width: 120.5, Height: 90, Alt: "<New> & detailed"));

        var after = WordEditingPackage.ReadView(output);
        var pictures = new[] { after.Layout.Blocks[0].Picture!, Assert.Single(Paragraphs(after, 1)).Picture! };
        var target = inTable ? 1 : 0;
        Assert.Equal(120.5, pictures[target].Width);
        Assert.Equal(90, pictures[target].Height);
        Assert.Equal("<New> & detailed", pictures[target].Alt);
        Assert.Equal("data:image/png;base64," + Convert.ToBase64String(Png), pictures[target].DataUrl);
        Assert.Equal(144, pictures[1 - target].Width);
        Assert.Equal("Before", pictures[1 - target].Alt);
        using var documentStream = new MemoryStream(Parts(output)["word/document.xml"]);
        var document = XDocument.Load(documentStream);
        var extent = document.Descendants(Wp + "extent").ElementAt(target);
        var transform = document.Descendants(A + "ext").ElementAt(target);
        Assert.Equal("1530350", (string?)extent.Attribute("cx"));
        Assert.Equal("1143000", (string?)transform.Attribute("cy"));
        Assert.Equal((string?)extent.Attribute("cx"), (string?)transform.Attribute("cx"));
        Assert.Equal("<New> & detailed", (string?)document.Descendants(Pic + "cNvPr").ElementAt(target).Attribute("descr"));
        Assert.Null(document.Descendants(Pic + "cNvPr").ElementAt(1 - target).Attribute("descr"));
        AssertOnlyDocumentChanged(input, output);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReopensNativePictureNameAlignmentAndAlternativeText(bool inTable)
    {
        var picture = Picture.Replace("name=\"Image\"", "name=\"Photo\" descr=\"Out of date\"", StringComparison.Ordinal)
            .Replace("<w:p>", "<w:p><w:pPr><w:keepNext/><w:rPr><w:b/></w:rPr></w:pPr>", StringComparison.Ordinal);
        using var input = Package(inTable ? "<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc>" + picture +
            "</w:tc></w:tr></w:tbl>" : picture, image: true);
        var before = ReadPicture(input);
        Assert.Equal("Photo", before.Name);
        Assert.Equal("left", before.Alignment);
        Assert.True(before.CanEditName);
        Assert.True(before.CanEditAlignment);
        Assert.Equal(!inTable, before.CanDelete);
        var request = JsonSerializer.Deserialize<WordObjectEdit>(inTable ?
            """{"source":0,"tableParagraph":0,"name":"Depot plan","alignment":"right","alt":"Before"}""" :
            """{"source":0,"name":"Depot plan","alignment":"right","alt":"Before"}""", JsonSerializerOptions.Web)!;
        input.Position = 0;
        using var output = WordEditingPackage.EditObject(input, request);
        AssertOnlyDocumentChanged(input, output);
        AssertValid(output);

        var after = ReadPicture(output);
        Assert.Equal("Depot plan", after.Name);
        Assert.Equal("right", after.Alignment);
        Assert.Equal(before.Alt, after.Alt);
        var json = JsonSerializer.SerializeToElement(after, JsonSerializerOptions.Web);
        Assert.Equal("Depot plan", json.GetProperty("name").GetString());
        Assert.Equal("right", json.GetProperty("alignment").GetString());
        Assert.Equal(!inTable, json.GetProperty("canDelete").GetBoolean());
        var xml = ReadDocument(output);
        Assert.Equal(["keepNext", "jc", "rPr"], xml.Descendants(W + "pPr").Single().Elements().Select(e => e.Name.LocalName));
        foreach (var tag in new[] { Wp + "docPr", Pic + "cNvPr" })
        {
            var properties = Assert.Single(xml.Descendants(tag));
            Assert.Equal("Depot plan", (string?)properties.Attribute("name"));
            Assert.Equal("Before", (string?)properties.Attribute("descr"));
        }

        output.Position = 0;
        using var unchanged = WordEditingPackage.EditObject(output, request);
        Assert.Equal(output.ToArray(), unchanged.ToArray());

        WordPictureLayout ReadPicture(MemoryStream document)
        {
            document.Position = 0;
            var view = WordEditingPackage.ReadView(document);
            return Assert.IsType<WordPictureLayout>(inTable ? Assert.Single(Paragraphs(view, 0)).Picture :
                view.Layout.Blocks[0].Picture);
        }
    }

    [Fact]
    public void DeletesOnlyTheSelectedDrawingAndKeepsSharedMediaUntilUnused()
    {
        var firstPicture = Picture.Replace("<w:p>", "<w:p><w:pPr><w:jc w:val='center'/></w:pPr>", StringComparison.Ordinal);
        var secondPicture = Picture.Replace("id=\"1\"", "id=\"2\"", StringComparison.Ordinal)
            .Replace("id=\"0\"", "id=\"3\"", StringComparison.Ordinal);
        using var input = Package(firstPicture + Plain + secondPicture, image: true);
        using var first = WordEditingPackage.EditObject(input, new(0, Delete: true));
        AssertOnlyDocumentChanged(input, first);
        var view = WordEditingPackage.ReadView(first);
        Assert.Null(view.Layout.Blocks[0].Picture);
        Assert.Equal("original", Assert.Single(view.Paragraphs[1].Runs).Text);
        Assert.True(view.Layout.Blocks[2].Picture!.CanDelete);
        var paragraphs = ReadDocument(first).Descendants(W + "p").ToArray();
        Assert.Equal(3, paragraphs.Length);
        Assert.Equal("center", (string?)paragraphs[0].Descendants(W + "jc").Single().Attribute(W + "val"));
        Assert.Equal("2", (string?)paragraphs[2].Descendants(Wp + "docPr").Single().Attribute("id"));
        AssertValid(first);

        first.Position = 0;
        using var final = WordEditingPackage.EditObject(first, new(2, Delete: true));
        Assert.All(WordEditingPackage.ReadView(final).Layout.Blocks, block => Assert.Null(block.Picture));
        Assert.DoesNotContain(Parts(final).Keys, path => path.EndsWith(".png", StringComparison.Ordinal));
        AssertValid(final);
    }

    [Theory]
    [InlineData("<w:documentProtection w:enforcement='1'/>")]
    [InlineData("<w:trackRevisions/>")]
    public void BlocksEditingWhenProtectedOrTrackingChanges(string settings)
    {
        using var input = Package(Table(Plain + Picture), image: true, settings: settings);
        var paragraphs = Paragraphs(WordEditingPackage.ReadView(input), 0);
        Assert.All(paragraphs, p => Assert.Null(p.TableParagraph));
        Assert.False(paragraphs[0].CanEditText);
        Assert.False(paragraphs[1].Picture!.CanEdit);
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(0, 0, "replace")));
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(0, 1, Alt: "")));
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(0, 1, Data: Jpeg)));
        using var body = Package(Picture, image: true, settings: settings);
        Assert.False(WordEditingPackage.ReadView(body).Layout.Blocks[0].Picture!.CanDelete);
        body.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(body, new(0, Delete: true)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReplacesOnlyTheSelectedDrawingWhenTwoDrawingsUseTheSameRelationship(bool inTable)
    {
        var table = Table(Picture.Replace("id=\"1\"", "id=\"2\"", StringComparison.Ordinal));
        using var input = Package(Plain + Picture + table + Plain, image: true);
        var before = WordEditingPackage.ReadView(input);
        var source = inTable ? 2 : 1;
        input.Position = 0;
        using var output = WordEditingPackage.EditObject(input, new(source, inTable ? 0 : null, Data: Jpeg));
        Assert.Equal(0, output.Position);

        var after = WordEditingPackage.ReadView(output);
        var jpeg = "data:image/jpeg;base64," + Jpeg;
        Assert.Equal(before.Layout.Blocks[1].Picture! with
        {
            DataUrl = inTable ? before.Layout.Blocks[1].Picture!.DataUrl : jpeg
        }, after.Layout.Blocks[1].Picture);
        var beforeTablePicture = Assert.Single(Paragraphs(before, 2)).Picture!;
        Assert.Equal(beforeTablePicture with { DataUrl = inTable ? jpeg : beforeTablePicture.DataUrl },
            Assert.Single(Paragraphs(after, 2)).Picture);

        var parts = Parts(output);
        using var originalXml = new MemoryStream(Parts(input)["word/document.xml"]);
        using var updatedXml = new MemoryStream(parts["word/document.xml"]);
        var originalDocument = XDocument.Load(originalXml);
        var updatedDocument = XDocument.Load(updatedXml);
        var embed = updatedDocument.Descendants(A + "blip").ElementAt(inTable ? 1 : 0).Attribute(R + "embed")!;
        Assert.NotEqual("rIdImage", embed.Value);
        embed.Value = "rIdImage";
        Assert.True(XNode.DeepEquals(originalDocument, updatedDocument));
        Assert.Equal(Png, Assert.Single(parts, pair => pair.Key.EndsWith(".png", StringComparison.Ordinal)).Value);
        Assert.Equal(Convert.FromBase64String(Jpeg),
            Assert.Single(parts, pair => pair.Key.EndsWith(".jpeg", StringComparison.Ordinal)).Value);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PreservesImageMediaSharedThroughAnotherPart(bool delete)
    {
        using var input = Package(Picture, image: true);
        using (var package = WordprocessingDocument.Open(input, true))
        {
            var main = package.MainDocumentPart!;
            var header = main.AddNewPart<HeaderPart>();
            var drawing = Picture.Replace("rIdImage", "rIdHeaderImage", StringComparison.Ordinal)
                .Replace("id=\"1\"", "id=\"2\"", StringComparison.Ordinal);
            using var xml = new MemoryStream(Encoding.UTF8.GetBytes(
                $"<w:hdr xmlns:w='{W}' xmlns:wp='{Wp}' xmlns:a='{A}' xmlns:pic='{Pic}' xmlns:r='{R}'>{drawing}</w:hdr>"));
            header.FeedData(xml);
            header.AddPart(Assert.Single(main.ImageParts), "rIdHeaderImage");
        }
        var before = Parts(input);
        input.Position = 0;
        using var output = WordEditingPackage.EditObject(input, delete ? new(0, Delete: true) : new(0, Data: Jpeg));
        var after = Parts(output);
        foreach (var path in before.Keys.Where(path => path.Contains("header", StringComparison.OrdinalIgnoreCase) ||
            path.EndsWith(".png", StringComparison.Ordinal)))
            Assert.Equal(before[path], after[path]);
        using var saved = WordprocessingDocument.Open(output, false);
        if (delete)
            Assert.Empty(saved.MainDocumentPart!.ImageParts);
        else
            Assert.Equal("image/jpeg", Assert.Single(saved.MainDocumentPart!.ImageParts).ContentType);
        using var shared = Assert.Single(Assert.Single(saved.MainDocumentPart!.HeaderParts).ImageParts).GetStream();
        using var image = new MemoryStream();
        shared.CopyTo(image);
        Assert.Equal(Png, image.ToArray());
    }

    [Fact]
    public void DropsOldMediaAfterReplacingDrawingsThatUsedDifferentRelationshipsToIt()
    {
        var second = Picture.Replace("rIdImage", "rIdSecond", StringComparison.Ordinal)
            .Replace("id=\"1\"", "id=\"2\"", StringComparison.Ordinal);
        using var input = Package(Picture + second, image: true);
        using (var opc = System.IO.Packaging.Package.Open(input, FileMode.Open))
        {
            var main = opc.GetPart(new Uri("/word/document.xml", UriKind.Relative));
            var original = main.GetRelationship("rIdImage");
            main.CreateRelationship(original.TargetUri, TargetMode.Internal, original.RelationshipType, "rIdSecond");
        }
        input.Position = 0;
        using var first = WordEditingPackage.EditObject(input, new(0, Data: Jpeg));
        var oldPath = Assert.Single(Parts(first).Keys, path => path.EndsWith(".png", StringComparison.Ordinal));
        var view = WordEditingPackage.ReadView(first);
        var pngData = Convert.ToBase64String(Png);
        Assert.Equal("data:image/png;base64," + pngData, view.Layout.Blocks[1].Picture!.DataUrl);
        first.Position = 0;
        using var final = WordEditingPackage.EditObject(first, new(1, Data: pngData));
        var parts = Parts(final);
        Assert.DoesNotContain(oldPath, parts.Keys);
        Assert.Equal(Png, Assert.Single(parts, pair => pair.Key.EndsWith(".png", StringComparison.Ordinal)).Value);
        Assert.Equal(Convert.FromBase64String(Jpeg),
            Assert.Single(parts, pair => pair.Key.EndsWith(".jpeg", StringComparison.Ordinal)).Value);
    }

    [Fact]
    public void ReplacesStrictPictureAndDropsUnusedMedia()
    {
        const string strictRelationships = "http://purl.oclc.org/ooxml/officeDocument/relationships";
        const string strictWord = "http://purl.oclc.org/ooxml/wordprocessingml/main";
        using var input = new MemoryStream();
        var mainUri = new Uri("/custom/body.xml", UriKind.Relative);
        using (var opc = System.IO.Packaging.Package.Open(input, FileMode.Create))
        {
            var part = opc.CreatePart(mainUri, "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml");
            opc.CreateRelationship(mainUri, TargetMode.Internal, strictRelationships + "/officeDocument");
            using var xml = part.GetStream(FileMode.Create);
            xml.Write(Encoding.UTF8.GetBytes($"<w:document xmlns:w='{strictWord}'><w:body>{Plain}<w:sectPr/></w:body></w:document>"));
        }
        input.Position = 0;
        using var inserted = WordEditingPackage.InsertPicture(input, new(0, Convert.ToBase64String(Png), "Site plan", 120, 60));
        using var output = WordEditingPackage.EditObject(inserted, new(1, Alt: "", Width: 100, Data: Jpeg, Alignment: "right"));
        var picture = Assert.IsType<WordPictureLayout>(WordEditingPackage.ReadView(output).Layout.Blocks[1].Picture);
        Assert.Equal(new WordPictureLayout("data:image/jpeg;base64," + Jpeg, 100, 60, "", "right", true, "Picture 1", true), picture);
        Assert.Equal("end", (string?)ReadDocument(output, "custom/body.xml").Descendants(XName.Get("jc", strictWord)).Single()
            .Attribute(XName.Get("val", strictWord)));

        output.Position = 0;
        using var saved = System.IO.Packaging.Package.Open(output, FileMode.Open, FileAccess.Read);
        var main = saved.GetPart(mainUri);
        var rel = Assert.Single(main.GetRelationshipsByType(strictRelationships + "/image"));
        var imageUri = PackUriHelper.ResolvePartUri(mainUri, rel.TargetUri);
        Assert.StartsWith("/custom/media/", imageUri.OriginalString);
        Assert.Equal("image/jpeg", saved.GetPart(imageUri).ContentType);
        Assert.DoesNotContain(saved.GetParts(), part => part.ContentType == "image/png");
    }

    [Theory]
    [InlineData(1)]
    [InlineData(3)]
    public void RefusesReplacementThatWouldExceedThePicturePixelBudget(int target)
    {
        var large = Convert.FromBase64String(Jpeg);
        var frame = large.AsSpan().IndexOf(new byte[] { 0xff, 0xc0 });
        Assert.True(frame >= 0);
        BinaryPrimitives.WriteUInt16BigEndian(large.AsSpan(frame + 5), 4096);
        BinaryPrimitives.WriteUInt16BigEndian(large.AsSpan(frame + 7), 4096);
        var largeData = Convert.ToBase64String(large);
        BinaryPrimitives.WriteUInt16BigEndian(large.AsSpan(frame + 5), 2048);
        var mediumData = Convert.ToBase64String(large);

        using var input = Package(Plain);
        using var first = WordEditingPackage.InsertPicture(input, new(-1, largeData, "", 100, 100));
        using var second = WordEditingPackage.InsertPicture(first, new(-1, mediumData, "", 100, 100));
        using var third = WordEditingPackage.InsertPicture(second, new(target - 1, Jpeg, "", 100, 100));
        Assert.All(WordEditingPackage.ReadView(third).Layout.Blocks.Skip(1), block => Assert.True(block.Picture!.CanEdit));
        third.Position = 0;
        var error = Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(third, new(target, Data: largeData)));
        Assert.Contains("picture display limits", error.Message);
    }

    [Fact]
    public void CanClearAltTextAndChangeDimensionsIndependently()
    {
        using var input = Package(Picture, image: true);
        using var cleared = WordEditingPackage.EditObject(input, new(0, Alt: ""));
        var afterClear = Assert.IsType<WordPictureLayout>(WordEditingPackage.ReadView(cleared).Layout.Blocks[0].Picture);
        Assert.Equal("", afterClear.Alt);
        Assert.Equal(144, afterClear.Width);
        Assert.Equal(72, afterClear.Height);

        cleared.Position = 0;
        using var resized = WordEditingPackage.EditObject(cleared, new(0, Height: 100));
        var afterResize = Assert.IsType<WordPictureLayout>(WordEditingPackage.ReadView(resized).Layout.Blocks[0].Picture);
        Assert.Equal(afterClear with { Height = 100 }, afterResize);
    }

    [Theory]
    [InlineData("<w:p><w:hyperlink><w:r><w:t>linked</w:t></w:r></w:hyperlink></w:p>")]
    [InlineData("<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>hidden</w:t></w:r></w:p>")]
    [InlineData("<w:p><w:ins w:id='2'><w:r><w:t>tracked</w:t></w:r></w:ins></w:p>")]
    [InlineData("<w:p><w:fldSimple w:instr='TEST'><w:r><w:t>field</w:t></w:r></w:fldSimple></w:p>")]
    public void RefusesTableParagraphsWithUnsupportedContent(string paragraph)
    {
        using var input = Package(Table(paragraph));
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(0, 0, "replace")));
    }

    [Theory]
    [InlineData("<w:bookmarkStart w:id='1' w:name='Name'/>", "<w:bookmarkEnd w:id='1'/>")]
    [InlineData("<w:commentRangeStart w:id='1'/>", "<w:commentRangeEnd w:id='1'/>")]
    [InlineData("<w:r><w:fldChar w:fldCharType='begin'/></w:r>", "<w:r><w:fldChar w:fldCharType='end'/></w:r>")]
    public void RefusesEditsAcrossBlockRanges(string start, string end)
    {
        using var input = Package($"<w:p>{start}</w:p>" + Table(Plain) + Picture + $"<w:p>{end}</w:p>", image: true);
        var view = WordEditingPackage.ReadView(input);
        Assert.Null(view.Layout.Blocks[1].Table);
        Assert.Null(view.Layout.Blocks[2].Picture);
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(1, 0, "replace")));
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(2, Width: 100)));
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(2, Delete: true)));
    }

    [Theory]
    [InlineData("wp:inline", "wp:anchor")]
    [InlineData("<wp:docPr ", "<wp:docPr hidden=\"1\" ")]
    [InlineData("<a:xfrm>", "<a:xfrm rot=\"5400000\">")]
    [InlineData("<a:ext cx=\"1828800\"", "<a:ext cx=\"1828801\"")]
    [InlineData("<pic:cNvPicPr/>", "<pic:cNvPicPr><a:picLocks noSelect='1'/></pic:cNvPicPr>")]
    public void RefusesUnsupportedOrAmbiguousPictureGeometry(string before, string after)
    {
        using var input = Package(Picture.Replace(before, after, StringComparison.Ordinal), image: true);
        Assert.False(WordEditingPackage.ReadView(input).Layout.Blocks[0].Picture?.CanEdit ?? false);
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(0, Width: 120, Height: 60)));
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(0, Data: Jpeg)));
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(0, Delete: true)));
    }

    [Theory]
    [InlineData("<w:p><w:r><w:t>Caption</w:t></w:r>", "</w:p>")]
    [InlineData("<w:p><w:ins w:id='2'>", "</w:ins></w:p>")]
    [InlineData("<w:p><w:fldSimple w:instr='TEST'>", "</w:fldSimple></w:p>")]
    public void RefusesDeletionFromPictureParagraphsWithOtherContent(string start, string end)
    {
        using var input = Package(start + Picture[5..^6] + end, image: true);
        Assert.False(WordEditingPackage.ReadView(input).Layout.Blocks[0].Picture?.CanDelete ?? false);
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(0, Delete: true)));
    }

    [Fact]
    public void RefusesInvalidPayloadsAndTableGrowth()
    {
        using var input = Package(Table(Plain) + Picture, image: true);
        WordObjectEdit[] invalid =
        [
            new(-1, 0, "wrong source"), new(2, 0, "wrong source"), new(0, int.MaxValue, "wrong ordinal"),
            new(0, Text: "missing ordinal"), new(0, -1, "negative ordinal"), new(1, 0, Alt: ""),
            new(0, 0, "mixed", Width: 72), new(0, 0, "mixed", Data: Jpeg),
            new(1), new(1, Data: ""), new(1, Data: "!!!!"),
            new(1, Width: double.NaN), new(1, Height: double.PositiveInfinity),
            new(1, Height: 1441), new(1, Width: 0.9), new(1, Alt: new string('a', 257)), new(1, Alt: "\0"),
            new(1, Name: " "), new(1, Name: "\0"), new(1, Name: new string('a', 257)), new(1, Alignment: "justify"),
            new(0, Delete: true), new(0, 0, Delete: true), new(1, Delete: true, Alt: ""), new(1, Delete: true, Data: Jpeg),
            new(0, 0, "\0"), new(0, 0, new string('a', 32_769)), new(0, 0, new string('\t', 16_000))
        ];
        var original = input.ToArray();
        foreach (var edit in invalid)
        {
            input.Position = 0;
            Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, edit));
            Assert.Equal(original, input.ToArray());
        }
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<WordObjectEdit>("""{"text":"replacement"}""",
            JsonSerializerOptions.Web));
    }

    [Fact]
    public void RechecksGrowthAgainstTheRemainingTableTextBudgetAfterFailedLayouts()
    {
        var fullTable = Table(TextParagraph(new string('a', 32_768)));
        var failedTable = Table("<w:p><w:fldSimple w:instr='TEST'><w:r><w:t>" + new string('b', 32_758) +
            "</w:t></w:r></w:fldSimple></w:p>");
        using var input = Package(string.Concat(Enumerable.Repeat(fullTable, 7)) + failedTable + Table(Plain));
        var view = WordEditingPackage.ReadView(input);
        Assert.Null(view.Layout.Blocks[7].Table);
        Assert.True(Assert.Single(Paragraphs(view, 8)).CanEditText);
        input.Position = 0;
        using var atLimit = WordEditingPackage.EditObject(input, new(8, 0, "1234567890"));
        Assert.Equal("1234567890", Assert.Single(Assert.Single(Paragraphs(WordEditingPackage.ReadView(atLimit), 8)).Runs).Text);
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(8, 0, "12345678901")));
    }

    [Fact]
    public void RechecksGrowthAgainstTheRemainingTableElementBudget()
    {
        const int tabsPerTable = 14_000;
        var tabs = string.Concat(Enumerable.Repeat("<w:tab/>", tabsPerTable));
        var fullTable = Table($"<w:p><w:r>{tabs}</w:r></w:p>");
        using var input = Package(string.Concat(Enumerable.Repeat(fullTable, 7)) + Table(Plain));
        Assert.True(Assert.Single(Paragraphs(WordEditingPackage.ReadView(input), 7)).CanEditText);
        input.Position = 0;
        // Seven preceding tables use 98,028 elements. The target needs four elements plus one per tab.
        using var atLimit = WordEditingPackage.EditObject(input, new(7, 0, new string('\t', 1_968)));
        Assert.Equal(1_968, Assert.Single(Assert.Single(Paragraphs(WordEditingPackage.ReadView(atLimit), 7)).Runs).Text.Length);
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(7, 0, new string('\t', 1_969))));
    }

    [Fact]
    public void RechecksGrowthAgainstTheDocumentTextBudgetIncludingLaterBlocks()
    {
        using var input = Package(Table(Plain) + TextParagraph(new string('x', 2 * 1024 * 1024 - "original".Length)));
        Assert.True(Assert.Single(Paragraphs(WordEditingPackage.ReadView(input), 0)).CanEditText);
        input.Position = 0;
        var error = Assert.Throws<InvalidDataException>(() => WordEditingPackage.EditObject(input, new(0, 0, "original!")));
        Assert.Equal("The document exceeds the browser's text or formatting limit.", error.Message);
    }

    [Fact]
    public void UnchangedTextReturnsTheOriginalPackage()
    {
        using var input = Package(Table(Plain));
        using var output = WordEditingPackage.EditObject(input, new(0, 0, "original"));
        Assert.Equal(input.ToArray(), output.ToArray());
    }

    private static WordTableParagraph[] Paragraphs(WordEditingView view, int source) =>
        Assert.IsType<WordTableLayout>(view.Layout.Blocks[source].Table).Rows.SelectMany(row => row.Cells)
            .SelectMany(cell => cell.Paragraphs).ToArray();

    private static string Table(string content) => $"<w:tbl><w:tr><w:tc>{content}</w:tc></w:tr></w:tbl>";

    private static string TextParagraph(string text) => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>";

    private static MemoryStream Package(string body, bool image = false, string? settings = null)
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            using var xml = new MemoryStream(Encoding.UTF8.GetBytes($"""
                <w:document xmlns:w="{W}" xmlns:wp="{Wp}" xmlns:a="{A}" xmlns:pic="{Pic}" xmlns:r="{R}">
                  <w:body>{body}</w:body>
                </w:document>
                """));
            main.FeedData(xml);
            if (image)
            {
                using var media = new MemoryStream(Png);
                main.AddImagePart(ImagePartType.Png, "rIdImage").FeedData(media);
            }
            if (settings is not null)
            {
                using var data = new MemoryStream(Encoding.UTF8.GetBytes($"<w:settings xmlns:w=\"{W}\">{settings}</w:settings>"));
                main.AddNewPart<DocumentSettingsPart>().FeedData(data);
            }
        }
        stream.Position = 0;
        return stream;
    }

    private static void AssertOnlyDocumentChanged(MemoryStream input, MemoryStream output)
    {
        var before = Parts(input);
        var after = Parts(output);
        Assert.Equal(before.Keys.Order(), after.Keys.Order());
        Assert.NotEqual(before["word/document.xml"], after["word/document.xml"]);
        foreach (var name in before.Keys.Where(name => name != "word/document.xml"))
            Assert.Equal(before[name], after[name]);
    }

    private static XDocument ReadDocument(MemoryStream package, string path = "word/document.xml")
    {
        using var xml = new MemoryStream(Parts(package)[path]);
        return XDocument.Load(xml);
    }

    private static void AssertValid(MemoryStream stream)
    {
        stream.Position = 0;
        using var document = WordprocessingDocument.Open(stream, false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document).Select(error => error.Description));
    }

    private static Dictionary<string, byte[]> Parts(MemoryStream package)
    {
        using var copy = new MemoryStream(package.ToArray());
        using var zip = new ZipArchive(copy);
        return zip.Entries.ToDictionary(entry => entry.FullName, entry =>
        {
            using var data = entry.Open();
            using var buffer = new MemoryStream();
            data.CopyTo(buffer);
            return buffer.ToArray();
        });
    }
}
