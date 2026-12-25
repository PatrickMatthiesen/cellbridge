using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookExternalHyperlinkTests
{
    private const string FirstUrl = "https://example.test/notes?a=1&b=2#summary";
    private const string SecondUrl = "http://example.test:8080/updated";

    [Fact]
    public void AddsUpdatesAndRemovesAnExternalLinkBesideValidatedInput()
    {
        using var source = CreateWorkbook(sheet => sheet.Worksheet!.AddChild(
            new DataValidations(new DataValidation(new Formula1("\"Open,Done\""))
            {
                Type = DataValidationValues.List, AllowBlank = true,
                SequenceOfReferences = new ListValue<StringValue> { InnerText = "D1" }
            }) { Count = 1U }));
        using var added = Edit(source, "setHyperlink", "A1", FirstUrl);
        Assert.Equal(FirstUrl, Assert.Single(Project(added).Links!).Value);
        using var changed = Edit(added, "setHyperlink", "A1", SecondUrl);
        Assert.Equal(SecondUrl, Assert.Single(Project(changed).Links!).Value);
        changed.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(changed, [new("Main", "D1", "Invalid")]));
        changed.Position = 0;
        using var saved = BrowserWorkbook.Apply(changed, [new("Main", "D1", "Done")]);
        using var removed = Edit(saved, "removeHyperlink", "A1");
        var reopened = Project(removed);
        Assert.Null(reopened.Links);
        Assert.Equal("Done", Assert.Single(reopened.Cells, cell => cell.Address == "D1").Value);

        using var original = Open(source);
        using var native = Open(changed);
        using var after = Open(removed);
        Assert.Equal(SecondUrl, NativeTarget(Sheet(native), "A1"));
        Assert.Null(Sheet(after).Worksheet!.GetFirstChild<Hyperlinks>());
        var rule = Sheet(original).Worksheet!.GetFirstChild<DataValidations>()!.OuterXml;
        Assert.Equal(rule, Sheet(native).Worksheet!.GetFirstChild<DataValidations>()!.OuterXml);
        Assert.Equal(rule, Sheet(after).Worksheet!.GetFirstChild<DataValidations>()!.OuterXml);
    }

    [Fact]
    public void AddsAndRemovesNativeHyperlinksWithoutChangingCellMarkupOrFormatting()
    {
        using var source = CreateWorkbook();
        using var added = Edit(source, "setHyperlink", "a1", FirstUrl);
        using var second = Edit(added, "setHyperlink", "B1", SecondUrl);
        var projected = Project(second);
        Assert.Equal(FirstUrl, projected.Links!["A1"]);
        Assert.Equal(SecondUrl, projected.Links["B1"]);
        Assert.Equal("Reference", Assert.Single(projected.Cells, cell => cell.Address == "A1").Value);
        Assert.Equal("=1+2", Assert.Single(projected.Cells, cell => cell.Address == "B1").Formula);
        Assert.Contains(new BrowserReadOnlyRange(1, 1, 1, 1), projected.ReadOnlyRanges);
        second.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(second, [new("Main", "A1", "Changed")]));
        var response = JsonSerializer.SerializeToElement(BrowserWorkbookSheetResponse.Create(projected), JsonSerializerOptions.Web);
        Assert.Equal(FirstUrl, response.GetProperty("links").GetProperty("A1").GetString());
        second.Position = 0;
        var preview = Assert.Single(BrowserWorkbook.Preview(second, []));
        Assert.Null(preview.Links);
        Assert.False(JsonSerializer.SerializeToElement(preview, JsonSerializerOptions.Web).TryGetProperty("links", out _));

        using var removedOne = Edit(second, "removeHyperlink", "A1");
        using var removedBoth = Edit(removedOne, "removeHyperlink", "B1");
        var removedProjection = Project(removedBoth);
        Assert.Null(removedProjection.Links);
        Assert.False(Assert.Single(removedProjection.Cells, cell => cell.Address == "A1").ReadOnly);

        using var original = Open(source);
        using var withLinks = Open(second);
        using var withoutLinks = Open(removedBoth);
        Assert.Empty(new OpenXmlValidator().Validate(withLinks));
        Assert.Empty(new OpenXmlValidator().Validate(withoutLinks));
        Assert.Equal(FirstUrl, NativeTarget(Sheet(withLinks), "A1"));
        Assert.Equal(SecondUrl, NativeTarget(Sheet(withLinks), "B1"));
        Assert.Null(Sheet(withoutLinks).Worksheet!.GetFirstChild<Hyperlinks>());
        Assert.Empty(Sheet(withoutLinks).HyperlinkRelationships);
        foreach (var document in new[] { withLinks, withoutLinks })
        {
            Assert.Equal(Sheet(original).Worksheet!.GetFirstChild<SheetData>()!.OuterXml,
                Sheet(document).Worksheet!.GetFirstChild<SheetData>()!.OuterXml);
            Assert.Equal(original.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.OuterXml,
                document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.OuterXml);
            Assert.Equal(original.WorkbookPart.Workbook!.OuterXml, document.WorkbookPart.Workbook!.OuterXml);
        }
    }

    [Fact]
    public void UpdatingOneCellPreservesASharedRelationshipAndUnrelatedHyperlinks()
    {
        using var source = CreateWorkbook(sheet =>
        {
            var shared = sheet.AddHyperlinkRelationship(new Uri(FirstUrl), true, "shared");
            sheet.AddExternalRelationship("urn:cellbridge:unrelated", new Uri("https://preserved.example/"), "other");
            AddLinks(sheet, Link("A1", shared.Id), Link("B1", shared.Id),
                new Hyperlink { Reference = "C1", Location = "Main!A1" }, Link("D1", "rIdBrowserHyperlink1"));
        });
        using var updated = Edit(source, "setHyperlink", "A1", SecondUrl);
        using var removed = Edit(updated, "removeHyperlink", "A1");
        Assert.Equal(FirstUrl, Assert.Single(Project(removed).Links!).Value);

        using var changed = Open(updated);
        using var remaining = Open(removed);
        Assert.Equal(SecondUrl, NativeTarget(Sheet(changed), "A1"));
        foreach (var document in new[] { changed, remaining })
        {
            var sheet = Sheet(document);
            Assert.Equal(FirstUrl, NativeTarget(sheet, "B1"));
            Assert.Equal("shared", HyperlinkAt(sheet, "B1").Id!.Value);
            Assert.Equal("Main!A1", HyperlinkAt(sheet, "C1").Location!.Value);
            Assert.Equal("rIdBrowserHyperlink1", HyperlinkAt(sheet, "D1").Id!.Value);
            Assert.DoesNotContain(sheet.HyperlinkRelationships, link => link.Id == "rIdBrowserHyperlink1");
            var unrelated = Assert.Single(sheet.ExternalRelationships);
            Assert.Equal("other", unrelated.Id);
            Assert.Equal("https://preserved.example/", unrelated.Uri.OriginalString);
        }
        Assert.Single(Sheet(remaining).HyperlinkRelationships);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("//example.test")]
    [InlineData("example.test")]
    [InlineData("https:///path")]
    [InlineData("https://example.test/%g0")]
    [InlineData("https://example.test/a b")]
    [InlineData(@"https://example.test/\path")]
    [InlineData("https://example.test/a\nb")]
    [InlineData("https://user:secret@example.test/")]
    [InlineData("https://@example.test/")]
    [InlineData("mailto:someone@example.test")]
    [InlineData("javascript:alert(1)")]
    [InlineData("file:///C:/test.xlsx")]
    public void RejectsUnsupportedDestinationsWithoutEchoingTheInput(string? url)
    {
        using var source = CreateWorkbook();
        var error = Assert.Throws<InvalidDataException>(() => Edit(source, "setHyperlink", "A1", url));
        Assert.Equal("Enter an absolute HTTP or HTTPS address up to 4096 characters.", error.Message);
    }

    [Fact]
    public void BoundsTheDestinationLength()
    {
        const string prefix = "https://example.test/";
        var url = prefix + new string('a', 4096 - prefix.Length);
        using var source = CreateWorkbook();
        using var added = Edit(source, "setHyperlink", "A1", url);
        Assert.Equal(url, Assert.Single(Project(added).Links!).Value);
        Assert.Throws<InvalidDataException>(() => Edit(source, "setHyperlink", "A1", url + "a"));
    }

    [Fact]
    public void RejectsAddingALinkWhenTheSheetHasReachedItsProtectedRangeLimit()
    {
        using var source = CreateWorkbook(sheet =>
        {
            var link = sheet.AddHyperlinkRelationship(new Uri(FirstUrl), true, "outsideGrid");
            AddLinks(sheet, Enumerable.Range(10001, 512).Select(row => Link($"A{row}", link.Id)).ToArray());
        });
        Assert.False(Project(source).ReadOnly);
        var error = Assert.Throws<InvalidDataException>(() => Edit(source, "setHyperlink", "A1", FirstUrl));
        Assert.Contains("too many protected cell ranges", error.Message);
    }

    [Theory]
    [InlineData("https://user:secret@example.test/")]
    [InlineData("https://example.test/%g0")]
    [InlineData("https://example.test/a b")]
    [InlineData("javascript:alert(1)")]
    [InlineData("file:///C:/test.xlsx")]
    public void OmitsUnsafeNativeTargetsAndRejectsReplacingOrRemovingThem(string target)
    {
        using var source = CreateWorkbook(sheet =>
        {
            var bad = sheet.AddHyperlinkRelationship(new Uri(FirstUrl), true, "unsafe");
            var good = sheet.AddHyperlinkRelationship(new Uri(SecondUrl), true, "safe");
            AddLinks(sheet, Link("A1", bad.Id), Link("B1", good.Id));
        });
        SetRawRelationshipTarget(source, "unsafe", target);
        var projected = Project(source);
        Assert.Equal(new KeyValuePair<string, string>("B1", SecondUrl), Assert.Single(projected.Links!));
        var response = JsonSerializer.Serialize(BrowserWorkbookSheetResponse.Create(projected), JsonSerializerOptions.Web);
        Assert.DoesNotContain(target, response, StringComparison.Ordinal);
        Assert.Throws<InvalidDataException>(() => Edit(source, "setHyperlink", "A1", FirstUrl));
        Assert.Throws<InvalidDataException>(() => Edit(source, "removeHyperlink", "A1"));
        using var updated = Edit(source, "setHyperlink", "B1", FirstUrl);
        Assert.Equal(target, ReadRawRelationship(updated, "unsafe").Attribute("Target")!.Value);
    }

    [Theory]
    [InlineData("internal")]
    [InlineData("location")]
    [InlineData("rich")]
    [InlineData("range")]
    [InlineData("degenerateRange")]
    [InlineData("duplicate")]
    [InlineData("overlap")]
    [InlineData("missingRelationship")]
    [InlineData("nonExternalRelationship")]
    [InlineData("relationshipOfDifferentType")]
    public void RejectsUnsupportedExistingHyperlinkStructures(string shape)
    {
        using var source = CreateWorkbook(sheet =>
        {
            var relationship = sheet.AddHyperlinkRelationship(new Uri(FirstUrl), true, "link");
            var link = Link("A1", relationship.Id);
            Hyperlink[] links = shape switch
            {
                "internal" => [new Hyperlink { Reference = "A1", Location = "Main!B1" }],
                "location" => [new Hyperlink { Reference = "A1", Id = relationship.Id, Location = "Main!B1" }],
                "rich" => [new Hyperlink { Reference = "A1", Id = relationship.Id, Display = "Custom text" }],
                "range" => [Link("A1:B1", relationship.Id)],
                "degenerateRange" => [Link("A1:A1", relationship.Id)],
                "duplicate" => [link, Link("A1", relationship.Id)],
                "overlap" => [link, Link("A1:B1", relationship.Id)],
                "missingRelationship" => [Link("A1", "absent")],
                _ => [link]
            };
            AddLinks(sheet, links);
        });
        if (shape == "nonExternalRelationship")
            EditRawRelationship(source, "link", relation => relation.Attribute("TargetMode")!.Remove());
        if (shape == "relationshipOfDifferentType")
            EditRawRelationship(source, "link", relation => relation.SetAttributeValue("Type", "urn:cellbridge:unrelated"));

        Assert.Null(Project(source).Links);
        Assert.Throws<InvalidDataException>(() => Edit(source, "setHyperlink", "A1", SecondUrl));
        Assert.Throws<InvalidDataException>(() => Edit(source, "removeHyperlink", "A1"));
    }

    [Theory]
    [InlineData("A1:A1")]
    [InlineData("A1:B1")]
    [InlineData("A1 B1")]
    [InlineData("$A$1")]
    [InlineData("A01")]
    [InlineData("A10001")]
    [InlineData("DY1")]
    [InlineData("C1")]
    [InlineData("D1")]
    [InlineData("E1")]
    public void RequiresAnExistingNonemptyPlainCellAndOneA1Address(string address)
    {
        using var source = CreateWorkbook();
        Assert.Throws<InvalidDataException>(() => Edit(source, "setHyperlink", address, FirstUrl));
    }

    [Theory]
    [InlineData("protected")]
    [InlineData("merged")]
    [InlineData("conditionalFormatting")]
    [InlineData("arrayFormula")]
    public void RejectsEditingAndOmitsLinksOnCellsWithOtherLocks(string cellLock)
    {
        using var source = CreateWorkbook(sheet =>
        {
            var worksheet = sheet.Worksheet!;
            var relationship = sheet.AddHyperlinkRelationship(new Uri(FirstUrl), true, "attached");
            AddLinks(sheet, Link("A1", relationship.Id));
            switch (cellLock)
            {
                case "protected":
                    worksheet.AddChild(new SheetProtection { Sheet = true });
                    break;
                case "merged":
                    worksheet.AddChild(new MergeCells(new MergeCell { Reference = "A1:B1" }));
                    break;
                case "conditionalFormatting":
                    worksheet.AddChild(new ConditionalFormatting(new ConditionalFormattingRule(new Formula("TRUE"))
                    {
                        Type = ConditionalFormatValues.Expression, Priority = 1
                    }) { SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1" } });
                    break;
                case "arrayFormula":
                    var cell = worksheet.Descendants<Cell>().First();
                    cell.RemoveAllChildren();
                    cell.DataType = null;
                    cell.CellFormula = new CellFormula("1+2") { FormulaType = CellFormulaValues.Array, Reference = "A1" };
                    cell.CellValue = new CellValue("3");
                    break;
            }
        });
        Assert.Null(Project(source).Links);
        Assert.Throws<InvalidDataException>(() => Edit(source, "setHyperlink", "A1", SecondUrl));
        Assert.Throws<InvalidDataException>(() => Edit(source, "removeHyperlink", "A1"));
    }

    private static BrowserSheet Project(MemoryStream stream)
    {
        stream.Position = 0;
        return Assert.Single(BrowserWorkbook.Read(stream));
    }

    private static MemoryStream Edit(MemoryStream stream, string kind, string address, string? url = null)
    {
        stream.Position = 0;
        return BrowserWorkbook.Author(stream, new(kind, "Main", address, Name: url));
    }

    private static SpreadsheetDocument Open(MemoryStream stream)
    {
        stream.Position = 0;
        return SpreadsheetDocument.Open(stream, false);
    }

    private static WorksheetPart Sheet(SpreadsheetDocument document) => Assert.Single(document.WorkbookPart!.WorksheetParts);

    private static Hyperlink HyperlinkAt(WorksheetPart sheet, string address) =>
        Assert.Single(sheet.Worksheet!.Descendants<Hyperlink>(), link => link.Reference!.Value == address);

    private static string NativeTarget(WorksheetPart sheet, string address)
    {
        var id = HyperlinkAt(sheet, address).Id!.Value;
        var relationship = Assert.Single(sheet.HyperlinkRelationships, link => link.Id == id);
        Assert.True(relationship.IsExternal);
        return relationship.Uri.OriginalString;
    }

    private static Hyperlink Link(string reference, string id) => new() { Reference = reference, Id = id };

    private static void AddLinks(WorksheetPart sheet, params Hyperlink[] links) =>
        sheet.Worksheet!.AddChild(new Hyperlinks(links));

    private static MemoryStream CreateWorkbook(Action<WorksheetPart>? configure = null)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            workbook.Workbook = new Workbook(new Sheets());
            var styles = workbook.AddNewPart<WorkbookStylesPart>();
            styles.Stylesheet = BrowserWorkbook.CreateDefaultStylesheet();
            styles.Stylesheet.CellFormats!.Append(new CellFormat { NumberFormatId = 2U, ApplyNumberFormat = true, FormatId = 0U });
            styles.Stylesheet.CellFormats.Count = 2U;
            var sheet = workbook.AddNewPart<WorksheetPart>();
            sheet.Worksheet = new Worksheet(new SheetData(new Row(
                new Cell
                {
                    CellReference = "A1", DataType = CellValues.InlineString, StyleIndex = 1U,
                    InlineString = new InlineString(new Text("Reference"))
                },
                new Cell { CellReference = "B1", CellFormula = new CellFormula("1+2"), CellValue = new CellValue("3") },
                new Cell
                {
                    CellReference = "C1", DataType = CellValues.InlineString,
                    InlineString = new InlineString(new Run(new Text("Rich")), new Run(new Text(" cell")))
                },
                new Cell { CellReference = "D1" }) { RowIndex = 1U }),
                new PageMargins { Left = 1, Right = 1, Top = 1, Bottom = 1, Header = 0.5, Footer = 0.5 });
            workbook.Workbook.Sheets!.Append(new Sheet { Name = "Main", SheetId = 1U, Id = workbook.GetIdOfPart(sheet) });
            configure?.Invoke(sheet);
        }
        stream.Position = 0;
        return stream;
    }

    private static void SetRawRelationshipTarget(MemoryStream stream, string id, string target) =>
        EditRawRelationship(stream, id, relation => relation.SetAttributeValue("Target", target));

    private static void EditRawRelationship(MemoryStream stream, string id, Action<XElement> edit)
    {
        stream.Position = 0;
        using var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true);
        var entry = WorksheetRelationships(zip);
        using var part = entry.Open();
        var xml = XDocument.Load(part);
        edit(FindRelationship(xml, id));
        part.Position = 0;
        part.SetLength(0);
        xml.Save(part);
    }

    private static XElement ReadRawRelationship(MemoryStream stream, string id)
    {
        stream.Position = 0;
        using var zip = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        using var part = WorksheetRelationships(zip).Open();
        return FindRelationship(XDocument.Load(part), id);
    }

    private static ZipArchiveEntry WorksheetRelationships(ZipArchive zip) => Assert.Single(zip.Entries,
        entry => entry.FullName.StartsWith("xl/worksheets/_rels/", StringComparison.Ordinal) &&
            entry.FullName.EndsWith(".rels", StringComparison.Ordinal));

    private static XElement FindRelationship(XDocument xml, string id) =>
        Assert.Single(xml.Root!.Elements(), element => (string?)element.Attribute("Id") == id);
}
