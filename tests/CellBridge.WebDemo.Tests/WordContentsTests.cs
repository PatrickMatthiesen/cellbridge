using System.IO.Compression;
using System.Net;
using System.Net.Http.Json;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.WebDemo.Tests;

public sealed class WordContentsTests
{
    private const string Owner = "word-contents-owner";
    private const string Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace W = Word;
    private static readonly JsonSerializerOptions JsonOptions = new(JsonSerializerDefaults.Web);
    private static readonly CellBridgeActor Actor = new(new(Owner, Owner, Owner), CanCreate: true);

    [Fact]
    public async Task EditsNativeHeadingContentsAndCaptionWithoutReplacingFieldsOrRunProperties()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var original = Package(Row("Intake", "01    ", "First ten working days", 2) +
            Row("Delivery", "02    ", "Company calendar", 7) +
            Heading("Heading1", "First ten working days", "Intake", 1) +
            Heading("Heading2", "Delivery", "Delivery", 2) + Caption);
        var path = await CreateAsync(fixture, original);
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        AssertEntry(initial, 0, "01    First ten working days", 2, 2);
        Assert.Equal("heading", Reference(initial, 2).GetProperty("kind").GetString());
        Assert.Equal(2, Block(initial, 2).GetProperty("bookmark").GetInt32());
        Assert.Equal(1, Block(initial, 2).GetProperty("paragraph").GetProperty("outlineLevel").GetInt32());
        var caption = Reference(initial, 4);
        Assert.Equal("caption", caption.GetProperty("kind").GetString());
        Assert.Equal("Figure ", caption.GetProperty("prefix").GetString());
        Assert.Equal(". Site route", caption.GetProperty("text").GetString());
        Assert.Equal(1, caption.GetProperty("number").GetInt32());

        var renamed = await SaveHeadingAsync(owner, path, initial, 2,
            run => [run with { Text = "First two working weeks", Italic = true }]);
        AssertEntry(renamed, 0, "01    First two working weeks", 2, 2);
        AssertEntry(renamed, 1, "02    Company calendar", 3, 7);
        Assert.Equal("First two working weeks", Reference(renamed, 2).GetProperty("text").GetString());
        var retargeted = await SaveAsync(owner, path, renamed, new
        {
            kind = "editEntry", source = 0, target = 3, text = "01    Delivery", page = 5,
        });
        AssertEntry(retargeted, 0, "01    Delivery", 3, 5);
        var updated = await SaveAsync(owner, path, retargeted, new
        {
            kind = "editCaption", source = 4, prefix = "Map ", text = ". Public entrance",
        });
        Assert.Equal(1, Reference(updated, 4).GetProperty("number").GetInt32());

        var saved = await DownloadAsync(owner, path, updated);
        var before = Blocks(original);
        var after = Blocks(saved);
        var link = after[0].Element(W + "hyperlink")!;
        Assert.Equal("Delivery", (string?)link.Attribute(W + "anchor"));
        Assert.Equal(@" PAGEREF Delivery \h ", after[0].Descendants(W + "instrText").Single().Value);
        Assert.Equal(new[] { "01    ", "Delivery" }, link.Descendants(W + "t").Select(t => t.Value));
        Assert.True(XNode.DeepEquals(before[0].Element(W + "pPr"), after[0].Element(W + "pPr")));
        Assert.True(XNode.DeepEquals(before[0].Descendants(W + "tab").Single(), after[0].Descendants(W + "tab").Single()));
        Assert.True(XNode.DeepEquals(before[0].Descendants(W + "b").Single(), link.Descendants(W + "b").Single()));
        Assert.True(XNode.DeepEquals(before[0].Descendants(W + "i").Single(), link.Descendants(W + "i").Single()));
        Assert.True(XNode.DeepEquals(before[1], after[1]));
        Assert.True(XNode.DeepEquals(before[2].Element(W + "bookmarkStart"), after[2].Element(W + "bookmarkStart")));
        Assert.True(XNode.DeepEquals(before[2].Element(W + "bookmarkEnd"), after[2].Element(W + "bookmarkEnd")));
        Assert.True(XNode.DeepEquals(before[2].Descendants(W + "b").Single(), after[2].Descendants(W + "b").Single()));
        Assert.True(XNode.DeepEquals(before[2].Descendants(W + "lang").Single(), after[2].Descendants(W + "lang").Single()));
        Assert.NotNull(after[2].Descendants(W + "i").SingleOrDefault());
        var oldField = before[4].Elements(W + "r").Skip(1).Take(5);
        var newField = after[4].Elements(W + "r").Skip(1).Take(5);
        Assert.All(oldField.Zip(newField), pair => Assert.True(XNode.DeepEquals(pair.First, pair.Second)));
        Assert.Equal(new[] { "Map ", "1", ". Public entrance" }, after[4].Descendants(W + "t").Select(t => t.Value));
        Assert.NotNull(after[4].Descendants(W + "b").SingleOrDefault());
        Assert.Equal(Part(original, "word/styles.xml").ToString(), Part(saved, "word/styles.xml").ToString());
        AssertValidPackage(saved);
    }

    [Fact]
    public async Task EmptyHeadingRetainsTheBookmarkTypographyAndContentsLabelSlots()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var original = Package(Row("FirstDays", "01    ", "First ten working days", 2, combinedLabel: true) +
            Row("FirstDays", "", "First ten working days", 2) +
            Row("FirstDays", "", "Custom label", 2) + Heading("Heading1", "First ten working days", "FirstDays", 1));
        var path = await CreateAsync(fixture, original);
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);

        var empty = await SaveHeadingAsync(owner, path, initial, 3, _ => []);
        AssertEntry(empty, 0, "01    ", 3, 2);
        AssertEntry(empty, 1, "", 3, 2);
        AssertEntry(empty, 2, "Custom label", 3, 2);
        Assert.Equal("", Reference(empty, 3).GetProperty("text").GetString());
        Assert.Equal(3, Block(empty, 3).GetProperty("bookmark").GetInt32());
        var blankPackage = await DownloadAsync(owner, path, empty);
        AssertValidPackage(blankPackage);
        var blank = Blocks(blankPackage)[3];
        Assert.Empty(blank.Descendants(W + "t"));
        Assert.Equal("en-GB", blank.Descendants(W + "lang").Single().Attribute(W + "val")?.Value);

        var retyped = await SaveHeadingAsync(owner, path, empty, 3, _ => [new("Working arrangements")]);
        AssertEntry(retyped, 0, "01    Working arrangements", 3, 2);
        AssertEntry(retyped, 1, "Working arrangements", 3, 2);
        AssertEntry(retyped, 2, "Custom label", 3, 2);
        var saved = await DownloadAsync(owner, path, retyped);
        AssertValidPackage(saved);
        var final = Blocks(saved)[3];
        Assert.Equal(Blocks(original)[3].Elements().Select(element => element.Name), final.Elements().Select(element => element.Name));
        Assert.True(XNode.DeepEquals(blank.Element(W + "bookmarkStart"), final.Element(W + "bookmarkStart")));
        Assert.True(XNode.DeepEquals(blank.Element(W + "bookmarkEnd"), final.Element(W + "bookmarkEnd")));
        Assert.True(XNode.DeepEquals(blank.Descendants(W + "rPr").Single(), final.Descendants(W + "rPr").Single()));
    }

    [Fact]
    public async Task CreatesContentsAndRepairsRepeatedTargetsWhileKeepingBookmarks()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var original = Package(Heading("Heading1", "Intake") +
            Heading("Normal", "Unrelated bookmark", "CellBridgeContents1", 0) +
            Heading("Heading2", "Delivery"), includeContentsStyle: false);
        var path = await CreateAsync(fixture, original);
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);

        var created = await SaveAsync(owner, path, initial, new
        {
            kind = "setContents", source = -1,
            entries = new[] { new { target = 0, text = "Intake", page = (int?)null }, new { target = 2, text = "Delivery", page = (int?)9 } },
        });
        AssertEntry(created, 0, "Intake", 2, 1);
        AssertEntry(created, 1, "Delivery", 4, 9);
        Assert.Equal(4, Block(created, 1).GetProperty("bookmarkLink").GetInt32());
        Assert.True(Block(created, 0).GetProperty("paragraph").GetProperty("dotLeader").GetDouble() > 0);
        Assert.Equal(12, Block(created, 1).GetProperty("paragraph").GetProperty("left").GetDouble());
        var saved = await DownloadAsync(owner, path, created);
        using (var document = WordprocessingDocument.Open(new MemoryStream(saved), isEditable: false))
            Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document));
        var inserted = Blocks(saved);
        var headings = inserted.Skip(2).Select(block => block.Element(W + "bookmarkStart")!).ToArray();
        Assert.Equal(3, headings.Select(start => (string?)start.Attribute(W + "name")).Distinct().Count());
        Assert.Equal(3, headings.Select(start => (string?)start.Attribute(W + "id")).Distinct().Count());
        Assert.True(XNode.DeepEquals(Blocks(original)[1], inserted[3]));

        var retargeted = await SaveAsync(owner, path, created, new
        {
            kind = "editEntry", source = 0, target = 4, text = "Alternate delivery", page = 7,
        });
        var reordered = await SaveAsync(owner, path, retargeted, new
        {
            kind = "setContents", source = 0,
            entries = new[] { new { target = 4, text = "Delivery" }, new { target = 4, text = "Alternate delivery" } },
        });
        AssertEntry(reordered, 0, "Delivery", 4, 9);
        AssertEntry(reordered, 1, "Alternate delivery", 4, 7);
        var repaired = await SaveAsync(owner, path, reordered, new
        {
            kind = "setContents", source = 0, entries = new[] { new { target = 4, text = "Delivery" } },
        });
        AssertEntry(repaired, 0, "Delivery", 3, 9);
        var expanded = await SaveAsync(owner, path, repaired, new
        {
            kind = "setContents", source = 0,
            entries = new[] { new { target = 3, text = "Delivery" }, new { target = 1, text = "Intake" } },
        });
        AssertEntry(expanded, 0, "Delivery", 4, 9);
        AssertEntry(expanded, 1, "Intake", 2, 1);
        Assert.Equal(0, Block(expanded, 1).GetProperty("paragraph").GetProperty("left").GetDouble());
        var cleared = await SaveAsync(owner, path, expanded, new { kind = "setContents", source = 0, entries = Array.Empty<object>() });
        Assert.Equal("heading", Reference(cleared, 0).GetProperty("kind").GetString());
        Assert.Equal("heading", Reference(cleared, 2).GetProperty("kind").GetString());
        var clearedBlocks = Blocks(await DownloadAsync(owner, path, cleared));
        Assert.Equal(3, clearedBlocks.Length);
        Assert.Equal(inserted.Skip(2).Select(block => block.ToString()), clearedBlocks.Select(block => block.ToString()));
    }

    [Fact]
    public async Task RefreshingLevelsFollowsAnExistingHeadingWhileKeepingItsLabelAndOtherRows()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var original = Package(Row("Overview", "01    ", "Custom label", 2) + Row("Budget", "", "Costs", 3) +
            Heading("Heading2", "Overview", "Overview", 1) + Heading("Heading2", "Budget", "Budget", 2));
        var path = await CreateAsync(fixture, original);
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var updated = await SaveAsync(owner, path, initial, new
        {
            kind = "setContents", source = 0,
            entries = new object[] { new { target = 2, text = "01    Custom label", refreshLevel = true },
                new { target = 3, text = "Costs" } },
        });
        AssertEntry(updated, 0, "01    Custom label", 2, 2);
        Assert.Equal(12, Block(updated, 0).GetProperty("paragraph").GetProperty("left").GetDouble());
        var saved = await DownloadAsync(owner, path, updated);
        AssertValidPackage(saved);
        var rows = Blocks(saved);
        rows[0].Element(W + "pPr")!.Element(W + "ind")!.Remove();
        Assert.Equal(Blocks(original).Select(block => block.ToString()), rows.Select(block => block.ToString()));
    }

    [Fact]
    public async Task IndentsNewContentsRowsWithoutChangingReusedRowsOrMovingTheDotTab()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        const string properties = """
            <w:pPr><w:pStyle w:val="ContentsRow"/>
              <w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9000"/></w:tabs>
              <w:spacing w:after="120"/><w:ind w:left="120" w:leftChars="50" w:right="80"/><w:jc w:val="left"/>
            </w:pPr>
            """;
        var original = Package(Row("Overview", "01    ", "Overview", 2, properties: properties) +
            Heading("Heading1", "Overview", "Overview", 1) + Heading("Heading2", "Detail") + Heading("Heading2", "Follow-up"));
        var path = await CreateAsync(fixture, original);
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);

        var updated = await SaveAsync(owner, path, initial, new
        {
            kind = "setContents", source = 0,
            entries = new[] { new { target = 2, text = "Detail", page = 5 }, new { target = 1, text = "01    Overview", page = 2 } },
        });
        AssertEntry(updated, 0, "Detail", 3, 5);
        AssertEntry(updated, 1, "01    Overview", 2, 2);
        var updatedPackage = await DownloadAsync(owner, path, updated);
        AssertValidPackage(updatedPackage);
        var updatedBlocks = Blocks(updatedPackage);
        var originalRow = Blocks(original)[0];
        Assert.True(XNode.DeepEquals(originalRow, updatedBlocks[1]));

        var expanded = await SaveAsync(owner, path, updated, new
        {
            kind = "setContents", source = 0,
            entries = new[] { new { target = 3, text = "Detail", page = 5 }, new { target = 4, text = "Follow-up", page = 7 },
                new { target = 2, text = "01    Overview", page = 2 } },
        });
        AssertEntry(expanded, 0, "Detail", 4, 5);
        AssertEntry(expanded, 1, "Follow-up", 5, 7);
        AssertEntry(expanded, 2, "01    Overview", 3, 2);
        var saved = await DownloadAsync(owner, path, expanded);
        AssertValidPackage(saved);
        var blocks = Blocks(saved);
        Assert.True(XNode.DeepEquals(updatedBlocks[0], blocks[0]));
        Assert.True(XNode.DeepEquals(originalRow, blocks[2]));
        Assert.True(XNode.DeepEquals(Part(original, "word/styles.xml"), Part(saved, "word/styles.xml")));

        var originalProperties = originalRow.Element(W + "pPr")!;
        for (var source = 0; source < 2; source++)
        {
            var layout = Block(expanded, source).GetProperty("paragraph");
            Assert.Equal(12, layout.GetProperty("left").GetDouble());
            Assert.Equal(450, layout.GetProperty("dotLeader").GetDouble());
            var newProperties = blocks[source].Element(W + "pPr")!;
            var indent = newProperties.Element(W + "ind")!;
            Assert.Equal("240", (string?)indent.Attribute(W + "left"));
            Assert.Null(indent.Attribute(W + "leftChars"));
            Assert.Equal("80", (string?)indent.Attribute(W + "right"));
            Assert.All(originalProperties.Elements().Where(property => property.Name != W + "ind"),
                property => Assert.True(XNode.DeepEquals(property, newProperties.Element(property.Name))));
            var anchor = (string?)blocks[source].Element(W + "hyperlink")!.Attribute(W + "anchor");
            Assert.Equal(anchor, (string?)blocks[source + 4].Element(W + "bookmarkStart")!.Attribute(W + "name"));
            Assert.Equal($" PAGEREF {anchor} \\h ", blocks[source].Descendants(W + "instrText").Single().Value);
        }
    }

    [Fact]
    public async Task CreatesContentsFromNativeHeadingAndOutlineStyles()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        const string direct = """
            <w:p><w:pPr><w:pStyle w:val="Normal"/><w:outlineLvl w:val="7"/></w:pPr>
            <w:r><w:t>Direct outline</w:t></w:r></w:p>
            """;
        var original = Package(Heading("Heading5", "Record locations") + Heading("InheritedOutline", "Transfer record") +
            direct + Heading("Normal", "Ordinary text"));
        var path = await CreateAsync(fixture, original);
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.Equal(5, Block(initial, 0).GetProperty("paragraph").GetProperty("outlineLevel").GetInt32());
        Assert.Equal(6, Block(initial, 1).GetProperty("paragraph").GetProperty("outlineLevel").GetInt32());
        Assert.Equal(8, Block(initial, 2).GetProperty("paragraph").GetProperty("outlineLevel").GetInt32());

        using (var ordinaryText = await PostAsync(owner, path, initial, new
        {
            kind = "setContents", source = -1, entries = new[] { new { target = 3, text = "Ordinary text" } },
        }))
            Assert.Equal(HttpStatusCode.UnprocessableEntity, ordinaryText.StatusCode);

        var updated = await SaveAsync(owner, path, initial, new
        {
            kind = "setContents", source = -1,
            entries = new[] { new { target = 0, text = "Record locations" }, new { target = 1, text = "Transfer record" },
                new { target = 2, text = "Direct outline" } },
        });
        AssertEntry(updated, 0, "Record locations", 3, 1);
        AssertEntry(updated, 1, "Transfer record", 4, 1);
        AssertEntry(updated, 2, "Direct outline", 5, 1);
        Assert.Equal(48, Block(updated, 0).GetProperty("paragraph").GetProperty("left").GetDouble());
        Assert.Equal(60, Block(updated, 1).GetProperty("paragraph").GetProperty("left").GetDouble());
        Assert.Equal(72, Block(updated, 2).GetProperty("paragraph").GetProperty("left").GetDouble());
        Assert.All(updated.GetProperty("paragraphs").EnumerateArray().Skip(3), paragraph =>
            Assert.False(paragraph.GetProperty("readOnly").GetBoolean()));
        var saved = await DownloadAsync(owner, path, updated);
        AssertValidPackage(saved);
        Assert.Equal(Blocks(original).Select(block => block.Element(W + "pPr")!.ToString()),
            Blocks(saved).Skip(3).Select(block => block.Element(W + "pPr")!.ToString()));
    }

    [Fact]
    public async Task RejectsUnsafeRowsAndLeavesAStandaloneCaptionEditable()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var original = Package(Row("Intake", "", "Intake", 2) +
            Row("Delivery", "", "Delivery", 3, locked: true) +
            Heading("Heading1", "Intake", "Intake", 1) +
            Heading("Heading2", "Delivery", "Delivery", 2));
        var path = await CreateAsync(fixture, original);
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        AssertEntry(initial, 0, "Intake", 2, 2);
        Assert.False(Block(initial, 1).TryGetProperty("reference", out var locked) && locked.ValueKind != JsonValueKind.Null);

        object[] invalid =
        [
            new { kind = "setContents", source = 0, entries = Array.Empty<object>() },
            new { kind = "editEntry", source = 1, target = 3, text = "Locked", page = 8 },
            new { kind = "editEntry", source = 0, target = 1, text = "Invalid", page = 8 },
            new { kind = "editEntry", source = 0, target = 2, text = "Invalid", page = 0 },
            new { kind = "editHeading", source = 2, text = "Renamed" },
        ];
        foreach (var command in invalid)
        {
            using var rejected = await PostAsync(owner, path, initial, command);
            Assert.Equal(HttpStatusCode.UnprocessableEntity, rejected.StatusCode);
        }
        Assert.Equal(Version(initial), Version(await owner.GetFromJsonAsync<JsonElement>(path)));

        object[] invalidSchema =
        [
            new { kind = "editEntry", source = "0", target = 2, text = "Invalid" },
            new { kind = "editEntry", source = 0, target = 2, text = "Invalid", unknown = true },
            new { kind = "setContents", source = 0, entries = new[] { new { target = 2, label = "Missing text" } } },
        ];
        foreach (var command in invalidSchema)
        {
            using var rejected = await PostAsync(owner, path, initial, command);
            Assert.Equal(HttpStatusCode.BadRequest, rejected.StatusCode);
        }

        var captionPath = await CreateAsync(fixture, Package(Caption), "Caption.docx");
        var captionView = await owner.GetFromJsonAsync<JsonElement>(captionPath);
        Assert.Equal("caption", Reference(captionView, 0).GetProperty("kind").GetString());
        var changed = await SaveAsync(owner, captionPath, captionView, new { kind = "editCaption", source = 0, prefix = "", text = "" });
        Assert.Equal(1, Reference(changed, 0).GetProperty("number").GetInt32());
        Assert.Equal("", Reference(changed, 0).GetProperty("text").GetString());

        var trackedPath = await CreateAsync(fixture, Package(Caption, trackChanges: true), "Tracked caption.docx");
        var tracked = await owner.GetFromJsonAsync<JsonElement>(trackedPath);
        Assert.False(Block(tracked, 0).TryGetProperty("reference", out var reference) && reference.ValueKind != JsonValueKind.Null);
        using var rejectedCaption = await PostAsync(owner, trackedPath, tracked, new { kind = "editCaption", source = 0, text = "Changed" });
        Assert.Equal(HttpStatusCode.UnprocessableEntity, rejectedCaption.StatusCode);
    }

    private const string Caption = """
        <w:p>
          <w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Figure </w:t></w:r>
          <w:r><w:fldChar w:fldCharType="begin"/></w:r>
          <w:r><w:instrText xml:space="preserve"> SEQ Figure \* ARABIC </w:instrText></w:r>
          <w:r><w:fldChar w:fldCharType="separate"/></w:r>
          <w:r><w:t>1</w:t></w:r>
          <w:r><w:fldChar w:fldCharType="end"/></w:r>
          <w:r><w:t>. Site route</w:t></w:r>
        </w:p>
        """;

    private static string Row(string anchor, string prefix, string label, int page, bool locked = false, bool combinedLabel = false,
        string? properties = null)
    {
        properties ??= """<w:pPr><w:pStyle w:val="ContentsRow"/></w:pPr>""";
        var labelRuns = combinedLabel
            ? $"""<w:r><w:rPr><w:i/></w:rPr><w:t>{prefix}{label}</w:t></w:r>"""
            : $"""
              <w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">{prefix}</w:t></w:r>
              <w:r><w:rPr><w:i/></w:rPr><w:t>{label}</w:t></w:r>
              """;
        return $$"""
        <w:p>
          {{properties}}
          <w:hyperlink w:anchor="{{anchor}}" w:history="1">{{labelRuns}}</w:hyperlink>
          <w:r><w:tab/></w:r>
          <w:r><w:fldChar w:fldCharType="begin" w:fldLock="{{(locked ? "1" : "0")}}"/></w:r>
          <w:r><w:instrText xml:space="preserve"> PAGEREF {{anchor}} \h </w:instrText></w:r>
          <w:r><w:fldChar w:fldCharType="separate"/></w:r>
          <w:r><w:t>{{page}}</w:t></w:r>
          <w:r><w:fldChar w:fldCharType="end"/></w:r>
        </w:p>
        """;
    }

    private static string Heading(string style, string text, string? anchor = null, int id = 0)
    {
        var start = anchor is null ? "" : $"""<w:bookmarkStart w:id="{id}" w:name="{anchor}"/>""";
        var end = anchor is null ? "" : $"""<w:bookmarkEnd w:id="{id}"/>""";
        return $"""
            <w:p><w:pPr><w:pStyle w:val="{style}"/></w:pPr>{start}
            <w:r><w:rPr><w:b/><w:lang w:val="en-GB"/></w:rPr><w:t>{text}</w:t></w:r>{end}</w:p>
            """;
    }

    private static byte[] Package(string body, bool includeContentsStyle = true, bool trackChanges = false)
    {
        const string contentsStyle = """
            <w:style w:type="paragraph" w:styleId="ContentsRow">
              <w:name w:val="Contents entry"/>
              <w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9360"/></w:tabs></w:pPr>
            </w:style>
            """;
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            Feed(main, $"""<w:document xmlns:w="{Word}"><w:body>{body}</w:body></w:document>""");
            Feed(main.AddNewPart<StyleDefinitionsPart>(), $"""
                <w:styles xmlns:w="{Word}">
                  <w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
                  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>
                  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/></w:style>
                  <w:style w:type="paragraph" w:styleId="Heading5"><w:name w:val="heading 5"/></w:style>
                  <w:style w:type="paragraph" w:styleId="OutlineBase"><w:name w:val="Outline base"/>
                    <w:pPr><w:outlineLvl w:val="5"/></w:pPr></w:style>
                  <w:style w:type="paragraph" w:styleId="InheritedOutline"><w:name w:val="Inherited outline"/>
                    <w:basedOn w:val="OutlineBase"/></w:style>
                  {(includeContentsStyle ? contentsStyle : "")}
                </w:styles>
                """);
            if (trackChanges)
                Feed(main.AddNewPart<DocumentSettingsPart>(), $"""<w:settings xmlns:w="{Word}"><w:trackRevisions/></w:settings>""");
        }
        return stream.ToArray();
    }

    private static void Feed(OpenXmlPart part, string text)
    {
        using var data = new MemoryStream(Encoding.UTF8.GetBytes(text));
        part.FeedData(data);
    }

    private static async Task<string> CreateAsync(BrowserEditorFixture fixture, byte[] package, string file = "Contents.docx")
    {
        var document = Assert.IsType<DocumentHead>(await fixture.Service.CreateAsync("/shared/" + file, package, Actor));
        return $"/api/word/{document.ResourceId:D}";
    }

    private static Task<JsonElement> SaveAsync(HttpClient client, string path, JsonElement view, object edit) =>
        SaveChangeAsync(client, path, view, new { version = Version(view), referenceEdit = edit });

    private static Task<JsonElement> SaveHeadingAsync(HttpClient client, string path, JsonElement view, int source,
        Func<BrowserRun, BrowserRun[]> edit)
    {
        var paragraphs = view.GetProperty("paragraphs").Deserialize<BrowserParagraph[]>(JsonOptions)!;
        var paragraph = paragraphs[source];
        Assert.False(paragraph.ReadOnly);
        Assert.Equal(source, paragraph.Source);
        paragraphs[source] = paragraph with { Runs = edit(Assert.Single(paragraph.Runs)) };
        return SaveChangeAsync(client, path, view, new { version = Version(view), paragraphs });
    }

    private static async Task<JsonElement> SaveChangeAsync(HttpClient client, string path, JsonElement view, object change)
    {
        using var response = await PostChangeAsync(client, path, view, change);
        var result = await response.Content.ReadFromJsonAsync<JsonElement>();
        Assert.True(response.StatusCode == HttpStatusCode.OK, result.GetRawText());
        return result;
    }

    private static Task<HttpResponseMessage> PostAsync(HttpClient client, string path, JsonElement view, object edit) =>
        PostChangeAsync(client, path, view, new { version = Version(view), referenceEdit = edit });

    private static async Task<HttpResponseMessage> PostChangeAsync(HttpClient client, string path, JsonElement view, object change)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path)
        {
            Content = JsonContent.Create(change),
        };
        request.Headers.Add(AuthenticationServices.AntiforgeryHeader, view.GetProperty("csrfToken").GetString());
        return await client.SendAsync(request);
    }

    private static string Version(JsonElement view) => view.GetProperty("version").GetString()!;

    private static JsonElement Block(JsonElement view, int source) => view.GetProperty("layout").GetProperty("blocks")[source];

    private static JsonElement Reference(JsonElement view, int source) => Block(view, source).GetProperty("reference");

    private static void AssertEntry(JsonElement view, int source, string text, int target, int page)
    {
        var entry = Reference(view, source);
        Assert.Equal("entry", entry.GetProperty("kind").GetString());
        Assert.Equal(text, entry.GetProperty("text").GetString());
        Assert.Equal(target, entry.GetProperty("target").GetInt32());
        Assert.Equal(page, entry.GetProperty("page").GetInt32());
    }

    private static Task<byte[]> DownloadAsync(HttpClient client, string path, JsonElement view) =>
        client.GetByteArrayAsync($"{path}/download?version={Version(view)}");

    private static void AssertValidPackage(byte[] package)
    {
        using var document = WordprocessingDocument.Open(new MemoryStream(package), isEditable: false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document));
    }

    private static XElement[] Blocks(byte[] package) => Part(package, "word/document.xml").Root!.Element(W + "body")!.Elements().ToArray();

    private static XDocument Part(byte[] package, string name)
    {
        using var archive = new ZipArchive(new MemoryStream(package));
        using var part = archive.GetEntry(name)!.Open();
        return XDocument.Load(part);
    }
}
