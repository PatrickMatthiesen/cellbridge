using System.Text.Json;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed partial class WorkbookFormattingTests
{
    [Fact]
    public void PendingNumberFormatsKeepTheSourceThousandsSeparatorAcrossDestinations()
    {
        using var source = ImportedWorkbook();
        using var result = BrowserWorkbook.Apply(source,
        [
            new("Imported", "A5", "", Format: new(NumberFormat: "number", Decimals: 1, Grouped: true), FormatOnly: true),
            new("Imported", "K1", "", Format: new(NumberFormat: "number", Decimals: 0, Grouped: false), FormatOnly: true),
            new("Imported", "A8", "", Format: new(NumberFormat: "percent", Decimals: 2, Grouped: true), FormatOnly: true)
        ]);
        using var saved = Open(result);
        Assert.Equal("#,##0.0", SavedNumberCode(saved, "A5"));
        Assert.Equal(1U, FormatOf(saved, CellAt(saved, "K1")).NumberFormatId!.Value);
        Assert.Equal("#,##0.00%", SavedNumberCode(saved, "A8"));
        AssertValid(saved);
    }

    [Fact]
    public void AuthorsAndProjectsNativeNumberAndPercentPrecision()
    {
        using var source = Workbook(includeStyles: false);
        using var result = BrowserWorkbook.Apply(source,
        [
            new("Imported", "A1", "", Format: new(NumberFormat: "number", Decimals: 0), FormatOnly: true),
            new("Imported", "A2", "0.375", Format: new(NumberFormat: "percent", Decimals: 0)),
            new("Imported", "A3", "0.375", Format: new(NumberFormat: "percent", Decimals: 15)),
            new("Imported", "A4", "1.25", Format: new(NumberFormat: "number", Decimals: 4))
        ]);
        using (var saved = Open(result))
        {
            Assert.Equal(1U, FormatOf(saved, CellAt(saved, "A1")).NumberFormatId!.Value);
            Assert.Equal(9U, FormatOf(saved, CellAt(saved, "A2")).NumberFormatId!.Value);
            Assert.Equal("8", CellAt(saved, "A1").CellValue!.Text);
            Assert.Equal("0.375", CellAt(saved, "A2").CellValue!.Text);
            Assert.Equal("0." + new string('0', 15) + "%", SavedNumberCode(saved, "A3"));
            Assert.Equal("0.0000", SavedNumberCode(saved, "A4"));
            AssertValid(saved);
        }

        result.Position = 0;
        var sheet = Assert.Single(BrowserWorkbook.Read(result));
        Assert.Equal(0, CellAt(sheet, "A1").Format?.Decimals);
        Assert.Equal(0, CellAt(sheet, "A2").Format?.Decimals);
        Assert.Equal(15, CellAt(sheet, "A3").Format?.Decimals);
        Assert.Equal("number", CellAt(sheet, "A4").Format?.NumberFormat);
        Assert.Equal(4, CellAt(sheet, "A4").Format?.Decimals);
        var json = JsonSerializer.SerializeToElement(CellAt(sheet, "A1").Format, JsonSerializerOptions.Web);
        Assert.Equal(0, json.GetProperty("decimals").GetInt32());
        Assert.Equal(CellAt(sheet, "A1").Format, json.Deserialize<BrowserCellFormat>(JsonSerializerOptions.Web));
    }

    [Fact]
    public void UsesUnambiguousNativeCodesForSupportedCurrencies()
    {
        (string Iso, string Prefix)[] currencies =
        [
            ("USD", "[$$-409]"), ("EUR", "\"€\""), ("GBP", "\"£\""), ("DKK", "\"DKK \""),
            ("SEK", "\"SEK \""), ("NOK", "\"NOK \""), ("JPY", "\"JPY \""), ("CAD", "\"CAD \""),
            ("AUD", "\"AUD \""), ("CHF", "\"CHF \""), ("INR", "\"₹\""), ("CNY", "\"CNY \"")
        ];
        var changes = currencies.Select((currency, index) => new BrowserChange("Imported", $"A{index + 2}", "2.5",
            Format: new(NumberFormat: "currency", Decimals: index == 0 ? null : 0, Currency: currency.Iso))).ToArray();
        using var source = Workbook(includeStyles: false);
        using var result = BrowserWorkbook.Apply(source, changes);
        using (var saved = Open(result))
        {
            for (var index = 0; index < changes.Length; index++)
            {
                var code = currencies[index].Prefix + (index == 0 ? "#,##0.00" : "#,##0");
                Assert.Equal(code, SavedNumberCode(saved, changes[index].Address));
            }
            AssertValid(saved);
        }

        result.Position = 0;
        var sheet = Assert.Single(BrowserWorkbook.Read(result));
        foreach (var change in changes)
        {
            var actual = Assert.IsType<BrowserCellFormat>(CellAt(sheet, change.Address).Format);
            Assert.Equal("currency", actual.NumberFormat);
            Assert.Equal(change.Format!.Currency, actual.Currency);
            Assert.Equal(change.Format.Decimals, actual.Decimals);
        }

        result.Position = 0;
        using var switched = BrowserWorkbook.Apply(result,
        [
            new("Imported", "A3", "", Format: new(NumberFormat: "currency", Currency: "GBP"), FormatOnly: true),
            new("Imported", "A4", "", Format: new(NumberFormat: "currency", Decimals: 3), FormatOnly: true)
        ]);
        using var updated = Open(switched);
        Assert.Equal("\"£\"#,##0", SavedNumberCode(updated, "A3"));
        Assert.Equal("\"£\"#,##0.000", SavedNumberCode(updated, "A4"));
        AssertValid(updated);
    }

    [Fact]
    public void ReusesImportedNumberFormatsAndKeepsExactReferencesForCopyAndUndo()
    {
        using var source = ImportedWorkbook();
        using (var document = SpreadsheetDocument.Open(source, true))
        {
            var formats = document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.NumberingFormats!;
            formats.Append(
                new NumberingFormat { NumberFormatId = 186U, FormatCode = "0.0000" },
                new NumberingFormat { NumberFormatId = 187U, FormatCode = "\"$\"#,##0.000" },
                new NumberingFormat { NumberFormatId = 188U, FormatCode = "\"dkk \"#,##0" });
            formats.Count = 5U;
        }

        source.Position = 0;
        var before = Assert.Single(BrowserWorkbook.Read(source));
        var grouped = Assert.IsType<BrowserCellFormat>(CellAt(before, "K1").Format);
        source.Position = 0;
        BrowserChange[] edits =
        [
            new("Imported", "A5", "", Format: new(NumberFormat: "number", Decimals: 4), FormatOnly: true),
            new("Imported", "I1", "", Format: new(NumberFormat: "currency", Decimals: 3), FormatOnly: true),
            new("Imported", "K1", "", Format: new(NumberFormat: "number", Decimals: 4), FormatOnly: true),
            new("Imported", "A8", "", Format: new(NumberFormat: "currency", Decimals: 0, Currency: "DKK"), FormatOnly: true)
        ];
        using var first = BrowserWorkbook.Apply(source, edits);
        using (var saved = Open(first))
        {
            Assert.Equal(186U, FormatOf(saved, CellAt(saved, "A5")).NumberFormatId!.Value);
            Assert.Equal(187U, FormatOf(saved, CellAt(saved, "I1")).NumberFormatId!.Value);
            Assert.Equal("#,##0.0000", SavedNumberCode(saved, "K1"));
            Assert.Equal("\"DKK \"#,##0", SavedNumberCode(saved, "A8"));
            Assert.Equal("0.0000;[Red](0.0000)", SavedNumberCode(saved, "A1"));
            Assert.Equal(7U, saved.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.NumberingFormats!.Count!.Value);
            AssertValid(saved);
        }

        first.Position = 0;
        var sheet = Assert.Single(BrowserWorkbook.Read(first));
        var copied = Assert.IsType<BrowserCellFormat>(CellAt(sheet, "A5").Format);
        Assert.Equal(4, copied.Decimals);
        var groupedAppearance = Assert.IsType<uint>(CellAt(sheet, "K1").AppearanceId);
        Assert.Equal("#,##0.0000", sheet.Layout.Appearances[groupedAppearance].NumberCode);
        first.Position = 0;
        using var restored = BrowserWorkbook.Apply(first,
        [
            new("Imported", "F1", "", Format: copied, FormatOnly: true),
            new("Imported", "K1", "", Format: grouped, FormatOnly: true)
        ]);
        uint restoredStyles;
        using (var saved = Open(restored))
        {
            Assert.Equal(186U, FormatOf(saved, CellAt(saved, "F1")).NumberFormatId!.Value);
            Assert.Equal(185U, FormatOf(saved, CellAt(saved, "K1")).NumberFormatId!.Value);
            restoredStyles = saved.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellFormats!.Count!.Value;
            AssertValid(saved);
        }

        restored.Position = 0;
        using var reapplied = BrowserWorkbook.Apply(restored, edits);
        using (var saved = Open(reapplied))
        {
            var formats = saved.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            Assert.Equal(7U, formats.NumberingFormats!.Count!.Value);
            Assert.Equal(restoredStyles, formats.CellFormats!.Count!.Value);
            Assert.Equal("#,##0.0000", SavedNumberCode(saved, "K1"));
        }
        reapplied.Position = 0;
        using var repeated = BrowserWorkbook.Apply(reapplied, edits);
        Assert.Equal(reapplied.ToArray(), repeated.ToArray());
    }

    [Theory]
    [InlineData("number", -1, null, null)]
    [InlineData("percent", 16, null, null)]
    [InlineData("general", 0, null, null)]
    [InlineData(null, 0, null, null)]
    [InlineData("number", null, "USD", null)]
    [InlineData("currency", null, "usd", null)]
    [InlineData("currency", null, "NZD", null)]
    [InlineData("currency", null, "USD\";[Red]", null)]
    [InlineData("currency", null, "USD<&", null)]
    [InlineData("number", 0, null, 2U)]
    [InlineData("percent", 0, null, 10U)]
    [InlineData("currency", null, "EUR", 7U)]
    public void RejectsInvalidNumberOptionsAtomically(string? kind, int? decimals, string? currency, uint? id)
    {
        using var source = ImportedWorkbook();
        var before = source.ToArray();
        var invalid = new BrowserCellFormat(NumberFormat: kind, Decimals: decimals, Currency: currency, NumberFormatId: id);
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(source,
        [
            new("Imported", "E1", "", Format: new(NumberFormat: "number", Decimals: 4), FormatOnly: true),
            new("Imported", "I1", "", Format: invalid, FormatOnly: true)
        ]));
        Assert.Equal(before, source.ToArray());
    }

    [Theory]
    [InlineData("\"2\"")]
    [InlineData("2.5")]
    [InlineData("true")]
    public void DecimalsMustBeAJsonInteger(string value)
    {
        var json = $$"""{"numberFormat":"number","decimals":{{value}}}""";
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<BrowserCellFormat>(json, JsonSerializerOptions.Web));
    }

    [Fact]
    public void NumberOptionsHonorCellProtection()
    {
        using var source = ImportedWorkbook(protect: true);
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(source,
            [new("Imported", "E1", "", Format: new(NumberFormat: "number", Decimals: 4), FormatOnly: true)]));
    }

    private static string? SavedNumberCode(SpreadsheetDocument document, string address)
    {
        var style = FormatOf(document, CellAt(document, address));
        var styles = document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
        var numberId = (style.ApplyNumberFormat?.Value != false ? style.NumberFormatId?.Value : null) ??
            styles.CellStyleFormats!.Elements<CellFormat>().ElementAt((int)(style.FormatId?.Value ?? 0)).NumberFormatId!.Value;
        return Assert.Single(styles.NumberingFormats!.Elements<NumberingFormat>(),
            format => format.NumberFormatId?.Value == numberId).FormatCode?.Value;
    }
}
