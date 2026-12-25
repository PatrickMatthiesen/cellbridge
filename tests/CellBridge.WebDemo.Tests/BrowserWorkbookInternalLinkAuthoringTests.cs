using System.IO.Compression;
using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookInternalLinkAuthoringTests
{
    private const string QuotedSheet = "Product's recipes!";
    private static readonly BrowserLinkTarget Orders = new("Orders", "A1");

    [Fact]
    public void AddsRetargetsAndRemovesLinksOnMergedAnchorsWithoutChangingOtherParts()
    {
        using var source = CreateWorkbook();
        var originalBytes = source.ToArray();
        Assert.Equal(new BrowserInternalLink("A4", "Orders", "A1", Editable: true), Assert.Single(Project(source).Layout.InternalLinks!));

        using var unchanged = Edit(source, "setInternalLink", "A4", new("orders", "a1"));
        Assert.Equal(originalBytes, unchanged.ToArray());
        using var retargeted = Edit(source, "setInternalLink", "A4", new(QuotedSheet, "A1"));
        using var added = Edit(retargeted, "setInternalLink", "C4", Orders);
        using var removed = Edit(added, "removeInternalLink", "A4");

        var projected = Project(added);
        Assert.Equal([
            new BrowserInternalLink("A4", QuotedSheet, "A1", Editable: true),
            new BrowserInternalLink("C4", "Orders", "A1", Editable: true)
        ], projected.Layout.InternalLinks!);
        var json = JsonSerializer.SerializeToElement(projected.Layout, JsonSerializerOptions.Web);
        Assert.All(json.GetProperty("internalLinks").EnumerateArray(), link => Assert.True(link.GetProperty("editable").GetBoolean()));
        Assert.True(Assert.Single(projected.Cells, cell => cell.Address == "A4").ReadOnly);
        Assert.Equal("Orders", Assert.Single(projected.Cells, cell => cell.Address == "A4").Value);
        Assert.Equal("C4", Assert.Single(Project(removed).Layout.InternalLinks!).Address);
        Assert.False(Assert.Single(Project(removed).Cells, cell => cell.Address == "A4").ReadOnly);

        using var before = Open(source);
        using var withLinks = Open(added);
        using var afterRemoval = Open(removed);
        var sourcePart = Sheet(before, "Overview");
        var addedPart = Sheet(withLinks, "Overview");
        var removedPart = Sheet(afterRemoval, "Overview");
        Assert.Empty(new OpenXmlValidator().Validate(withLinks));
        Assert.Empty(new OpenXmlValidator().Validate(afterRemoval));
        var updated = LinkAt(addedPart, "A4");
        Assert.Equal("'Product''s recipes!'!A1", updated.Location!.Value);
        Assert.Equal("Orders", updated.Display!.Value);
        Assert.Equal("Jump to the order sheet", updated.Tooltip!.Value);
        Assert.Null(updated.Id);
        Assert.Equal("'Orders'!A1", LinkAt(addedPart, "C4").Location!.Value);
        Assert.DoesNotContain(removedPart.Worksheet!.Descendants<Hyperlink>(), link => link.Reference!.Value == "A4");
        foreach (var sheet in new[] { addedPart, removedPart })
        {
            Assert.Equal(WithoutLinks(sourcePart), WithoutLinks(sheet));
            Assert.Equal(LinkAt(sourcePart, "F4").OuterXml, LinkAt(sheet, "F4").OuterXml);
            Assert.Equal("https://example.test/", Assert.Single(sheet.HyperlinkRelationships).Uri.OriginalString);
        }
        var worksheetPath = sourcePart.Uri.OriginalString.TrimStart('/');
        AssertUnchangedParts(originalBytes, added.ToArray(), worksheetPath);
        AssertUnchangedParts(originalBytes, removed.ToArray(), worksheetPath);
        Assert.Equal(originalBytes, source.ToArray());
    }

    [Fact]
    public void InsertsAndRemovesTheHyperlinksContainerInSchemaOrder()
    {
        using var source = CreateWorkbook(includeLinks: false);
        using var added = Edit(source, "setInternalLink", "A4", Orders);
        using var removed = Edit(added, "removeInternalLink", "A4");
        Assert.Null(Project(removed).Layout.InternalLinks);

        using var withLink = Open(added);
        using var withoutLink = Open(removed);
        Assert.Empty(new OpenXmlValidator().Validate(withLink));
        Assert.Empty(new OpenXmlValidator().Validate(withoutLink));
        Assert.Empty(Sheet(withLink, "Overview").HyperlinkRelationships);
        Assert.Null(Sheet(withoutLink, "Overview").Worksheet!.GetFirstChild<Hyperlinks>());
    }

    [Theory]
    [InlineData("A4:B4")]
    [InlineData("B4")]
    [InlineData("D4")]
    [InlineData("E4")]
    [InlineData("F4")]
    [InlineData("A5")]
    public void RejectsRangesMergeInteriorsHiddenAndBlankSourcesAndExternalLinks(string sourceAddress)
    {
        using var source = CreateWorkbook();
        Assert.Throws<InvalidDataException>(() => Edit(source, "setInternalLink", sourceAddress, Orders));
        Assert.Throws<InvalidDataException>(() => Edit(source, "removeInternalLink", sourceAddress));
    }

    [Theory]
    [InlineData("Hidden", "A1")]
    [InlineData("Locked", "A1")]
    [InlineData("Missing", "A1")]
    [InlineData("Orders", "B1")]
    [InlineData("Orders", "D1")]
    [InlineData("Orders", "A2")]
    [InlineData("Orders", "A1:B1")]
    [InlineData("Orders", "A10001")]
    [InlineData("Orders", "DY1")]
    public void RejectsUnsupportedDestinations(string targetSheet, string targetAddress)
    {
        using var source = CreateWorkbook();
        Assert.Throws<InvalidDataException>(() => Edit(source, "setInternalLink", "A4", new(targetSheet, targetAddress)));
    }

    [Fact]
    public void RejectsIncorrectPayloadsAndProtectedSources()
    {
        using var source = CreateWorkbook();
        Assert.Throws<InvalidDataException>(() => Edit(source, "setInternalLink", "A4"));
        Assert.Throws<InvalidDataException>(() => Edit(source, "removeInternalLink", "A4", Orders));
        Assert.Throws<InvalidDataException>(() => Edit(source, "removeInternalLink", "C4"));

        using var protectedSource = CreateWorkbook(configure: part => part.Worksheet!.AddChild(new SheetProtection { Sheet = true }));
        Assert.False(Assert.Single(Project(protectedSource).Layout.InternalLinks!).Editable);
        Assert.Throws<InvalidDataException>(() => Edit(protectedSource, "setInternalLink", "A4", Orders));
        Assert.Throws<InvalidDataException>(() => Edit(protectedSource, "removeInternalLink", "A4"));
    }

    [Theory]
    [InlineData("interiorExternalLink", true)]
    [InlineData("overlappingRange", true)]
    [InlineData("degenerateRange", true)]
    [InlineData("externalRelationshipAndLocation", false)]
    [InlineData("namedLocation", false)]
    [InlineData("rangeLocation", false)]
    [InlineData("duplicate", false)]
    public void RejectsUnsupportedExistingLinksWithoutBlockingDisjointAnchors(string shape, bool canFollow)
    {
        using var source = CreateWorkbook(configure: sheet =>
        {
            var link = LinkAt(sheet, "A4");
            var hyperlinks = link.Parent!;
            switch (shape)
            {
                case "interiorExternalLink":
                    hyperlinks.Append(new Hyperlink { Reference = "B4", Id = LinkAt(sheet, "F4").Id!.Value });
                    break;
                case "overlappingRange":
                    hyperlinks.Append(new Hyperlink { Reference = "A4:B4", Location = "Orders!A1" });
                    break;
                case "degenerateRange":
                    link.Reference = "A4:A4";
                    break;
                case "externalRelationshipAndLocation":
                    link.Id = LinkAt(sheet, "F4").Id!.Value;
                    break;
                case "namedLocation":
                    link.Location = "OrdersRange";
                    break;
                case "rangeLocation":
                    link.Location = "Orders!A1:B1";
                    break;
                case "duplicate":
                    hyperlinks.Append(link.CloneNode(true));
                    break;
            }
        });

        var links = Project(source).Layout.InternalLinks;
        if (canFollow)
        {
            Assert.False(Assert.Single(links!).Editable);
            var projection = JsonSerializer.SerializeToElement(links, JsonSerializerOptions.Web);
            Assert.False(projection[0].TryGetProperty("editable", out _));
        }
        else
            Assert.Null(links);
        Assert.Throws<InvalidDataException>(() => Edit(source, "setInternalLink", "A4", Orders));
        Assert.Throws<InvalidDataException>(() => Edit(source, "removeInternalLink", "A4"));
        using var added = Edit(source, "setInternalLink", "C4", Orders);
        Assert.True(Assert.Single(Project(added).Layout.InternalLinks!, link => link.Address == "C4").Editable);
    }

    private static MemoryStream CreateWorkbook(bool includeLinks = true, Action<WorksheetPart>? configure = null)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            book.Workbook = new Workbook(new Sheets());
            var styles = book.AddNewPart<WorkbookStylesPart>();
            styles.Stylesheet = BrowserWorkbook.CreateDefaultStylesheet();
            styles.Stylesheet.CellFormats!.Append(new CellFormat { NumberFormatId = 2U, ApplyNumberFormat = true, FormatId = 0U });
            styles.Stylesheet.CellFormats.Count = 2U;

            var overview = AddSheet(book, 1, "Overview", new Worksheet(
                new Columns(new Column { Min = 5U, Max = 5U, Hidden = true }),
                new SheetData(new Row(TextCell("A4", "Orders"), TextCell("C4", "Find orders"), TextCell("E4", "Hidden"),
                    TextCell("F4", "Website")) { RowIndex = 4U }),
                new MergeCells(new MergeCell { Reference = "A4:B4" }, new MergeCell { Reference = "C4:D4" }),
                new DataValidations(new DataValidation(new Formula1("\"Yes,No\""))
                {
                    Type = DataValidationValues.List, SequenceOfReferences = new ListValue<StringValue> { InnerText = "G4" }
                }) { Count = 1U },
                new PageMargins { Left = 1, Right = 1, Top = 1, Bottom = 1, Header = 0.5, Footer = 0.5 }));
            AddSheet(book, 2, "Orders", new Worksheet(new Columns(new Column { Min = 4U, Max = 4U, Hidden = true }),
                new SheetData(new Row(TextCell("A1", "Orders")) { RowIndex = 1U }, new Row { RowIndex = 2U, Hidden = true }),
                new MergeCells(new MergeCell { Reference = "A1:B1" })));
            AddSheet(book, 3, QuotedSheet, new Worksheet(new SheetData(), new MergeCells(new MergeCell { Reference = "A1:C1" })));
            AddSheet(book, 4, "Hidden", new Worksheet(new SheetData()), SheetStateValues.Hidden);
            AddSheet(book, 5, "Locked", new Worksheet(new SheetData(), new SheetProtection { Sheet = true }));

            if (includeLinks)
            {
                var external = overview.AddHyperlinkRelationship(new Uri("https://example.test/"), true);
                overview.Worksheet!.AddChild(new Hyperlinks(new Hyperlink
                {
                    Reference = "A4", Location = "'Orders'!$A$1", Display = "Orders", Tooltip = "Jump to the order sheet"
                }, new Hyperlink { Reference = "F4", Id = external.Id }));
            }
            configure?.Invoke(overview);
        }
        return stream;
    }

    private static Cell TextCell(string address, string text) => new(new InlineString(new Text(text)))
    {
        CellReference = address, DataType = CellValues.InlineString, StyleIndex = 1U
    };

    private static WorksheetPart AddSheet(WorkbookPart book, uint id, string name, Worksheet worksheet, SheetStateValues? state = null)
    {
        var part = book.AddNewPart<WorksheetPart>();
        part.Worksheet = worksheet;
        var sheet = new Sheet { SheetId = id, Name = name, Id = book.GetIdOfPart(part) };
        if (state.HasValue)
            sheet.State = state.Value;
        book.Workbook!.Sheets!.Append(sheet);
        return part;
    }

    private static BrowserSheet Project(MemoryStream stream)
    {
        stream.Position = 0;
        return BrowserWorkbook.Read(stream)[0];
    }

    private static MemoryStream Edit(MemoryStream stream, string kind, string range, BrowserLinkTarget? target = null)
    {
        stream.Position = 0;
        return BrowserWorkbook.Author(stream, new(kind, "Overview", range, Link: target));
    }

    private static SpreadsheetDocument Open(MemoryStream stream)
    {
        stream.Position = 0;
        return SpreadsheetDocument.Open(stream, false);
    }

    private static WorksheetPart Sheet(SpreadsheetDocument document, string name)
    {
        var book = document.WorkbookPart!;
        var sheet = Assert.Single(book.Workbook!.Sheets!.Elements<Sheet>(), sheet => sheet.Name!.Value == name);
        return (WorksheetPart)book.GetPartById(sheet.Id!.Value!);
    }

    private static Hyperlink LinkAt(WorksheetPart sheet, string address) =>
        Assert.Single(sheet.Worksheet!.Descendants<Hyperlink>(), link => link.Reference!.Value == address);

    private static string[] WithoutLinks(WorksheetPart sheet) =>
        sheet.Worksheet!.ChildElements.Where(element => element is not Hyperlinks).Select(element => element.OuterXml).ToArray();

    private static void AssertUnchangedParts(byte[] beforeBytes, byte[] afterBytes, string worksheetPath)
    {
        using var before = new ZipArchive(new MemoryStream(beforeBytes));
        using var after = new ZipArchive(new MemoryStream(afterBytes));
        Assert.Equal(before.Entries.Select(entry => entry.FullName).Order(), after.Entries.Select(entry => entry.FullName).Order());
        foreach (var entry in before.Entries.Where(entry => entry.FullName != worksheetPath))
        {
            using var original = entry.Open();
            using var updated = after.GetEntry(entry.FullName)!.Open();
            using var originalContent = new MemoryStream();
            using var updatedContent = new MemoryStream();
            original.CopyTo(originalContent);
            updated.CopyTo(updatedContent);
            Assert.Equal(originalContent.ToArray(), updatedContent.ToArray());
        }
    }
}
