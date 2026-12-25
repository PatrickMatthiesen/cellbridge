using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using Drawing = DocumentFormat.OpenXml.Drawing;

namespace CellBridge.WebDemo.Tests;

public sealed partial class WorkbookFormattingTests(Xunit.Abstractions.ITestOutputHelper output)
{
    [Fact]
    public void ReadsImportedStylesAndDateSystem()
    {
        using var source = ImportedWorkbook();
        var sheet = Assert.Single(BrowserWorkbook.Read(source));
        Assert.True(sheet.Date1904);
        var custom = CellAt(sheet, "A1");
        Assert.Equal("1.2300", custom.Value);
        Assert.False(custom.ReadOnly);
        Assert.Equal(new BrowserCellFormat(Italic: true, Color: "#008000", Fill: "#A7C0DE", NumberFormat: "custom"), custom.Format);
        Assert.Equal("number", CellAt(sheet, "E1").Format?.NumberFormat);
        Assert.Equal("percent", CellAt(sheet, "F1").Format?.NumberFormat);
        Assert.Equal("currency", CellAt(sheet, "I1").Format?.NumberFormat);
        Assert.Equal("date", CellAt(sheet, "J1").Format?.NumberFormat);
        Assert.Equal(custom.Format, CellAt(sheet, "B2").Format);
        Assert.Equal("date", CellAt(sheet, "J2").Format?.NumberFormat);
        Assert.True(CellAt(sheet, "D1").ReadOnly);

        var json = JsonSerializer.SerializeToElement(sheet, JsonSerializerOptions.Web);
        Assert.True(json.GetProperty("date1904").GetBoolean());
        var format = json.GetProperty("cells")[0].GetProperty("format");
        Assert.Equal("#008000", format.GetProperty("color").GetString());
        Assert.False(format.TryGetProperty("bold", out _));
        Assert.False(format.TryGetProperty("fillFingerprint", out _));
    }

    [Fact]
    public void SharesDenseCellFormatsAndKeepsSparseCellJson()
    {
        using var source = ImportedWorkbook();
        var sheet = Assert.Single(BrowserWorkbook.Read(source));
        var first = CellAt(sheet, "A1");
        var second = CellAt(sheet, "M1");
        var third = CellAt(sheet, "J1");
        var unstyled = CellAt(sheet, "A5");
        var sparse = sheet with { Cells = [first, second, third, unstyled] };
        var options = JsonSerializerOptions.Web;
        var sparseBefore = JsonSerializer.SerializeToUtf8Bytes(sparse, options);
        var sparseAfter = JsonSerializer.SerializeToUtf8Bytes(BrowserWorkbookSheetResponse.Create(sparse), options);
        Assert.Equal(sparseBefore, sparseAfter);

        var styles = new[] { first, second, third };
        var columns = Enumerable.Range('A', 26).Select(code => ((char)code).ToString()).ToArray();
        columns = [.. columns, .. columns.Select(column => "A" + column)];
        var dense = sheet with
        {
            Cells = Enumerable.Range(0, 500 * 52).Select(index => styles[index % styles.Length] with
            {
                Address = columns[index % 52] + (index / 52 + 1)
            }).ToArray()
        };
        var denseBefore = JsonSerializer.SerializeToUtf8Bytes(dense, options);
        var denseAfter = JsonSerializer.SerializeToUtf8Bytes(BrowserWorkbookSheetResponse.Create(dense), options);
        Assert.True(denseAfter.Length < denseBefore.Length * 0.75);
        output.WriteLine($"Dense JSON {denseBefore.Length:N0} -> {denseAfter.Length:N0} bytes");
        output.WriteLine($"Dense gzip {GzipLength(denseBefore):N0} -> {GzipLength(denseAfter):N0} bytes");
        output.WriteLine($"Sparse JSON {sparseBefore.Length:N0} -> {sparseAfter.Length:N0} bytes");

        using var json = JsonDocument.Parse(denseAfter);
        var table = json.RootElement.GetProperty("cellFormats");
        Assert.Equal(styles.Select(cell => cell.Format), table.Deserialize<BrowserCellFormat[]>(options));
        var cells = json.RootElement.GetProperty("cells");
        Assert.Equal(dense.Cells.Length, cells.GetArrayLength());
        var index = 0;
        foreach (var cell in cells.EnumerateArray())
        {
            Assert.Equal(index % styles.Length, cell.GetProperty("format").GetInt32());
            Assert.Equal(dense.Cells[index].AppearanceId,
                cell.TryGetProperty("appearanceId", out var appearance) ? appearance.GetUInt32() : (uint?)null);
            index++;
        }

        static long GzipLength(byte[] bytes)
        {
            using var compressed = new MemoryStream();
            using (var gzip = new GZipStream(compressed, CompressionLevel.Fastest, leaveOpen: true))
                gzip.Write(bytes);
            return compressed.Length;
        }
    }

    [Fact]
    public void ReadsSparseInheritedStylesAndKeepsAbsentCellsOutOfTheWorksheet()
    {
        using var source = ImportedWorkbook();
        var sheet = Assert.Single(BrowserWorkbook.Read(source));
        Assert.DoesNotContain(sheet.Cells, cell => cell.Address is "A2" or "A3" or "A4");
        Assert.Equal(new BrowserCellFormat(NumberFormat: "percent", NumberFormatId: 10), sheet.ColumnFormats[1]);
        Assert.Equal(new BrowserCellFormat(), sheet.RowFormats[3]);
        Assert.Equal(new BrowserCellFormat(NumberFormat: "date", NumberFormatId: 14), sheet.RowFormats[4]);
        Assert.Null(CellAt(sheet, "A5").Format);
        Assert.Equal("custom", CellAt(sheet, "A1").Format?.NumberFormat);

        var json = JsonSerializer.SerializeToElement(sheet, JsonSerializerOptions.Web);
        Assert.Equal("percent", json.GetProperty("columnFormats").GetProperty("1").GetProperty("numberFormat").GetString());
        Assert.Empty(json.GetProperty("rowFormats").GetProperty("3").EnumerateObject());

        source.Position = 0;
        using var result = BrowserWorkbook.Apply(source,
        [
            new("Imported", "A2", "", Format: new(Bold: true), FormatOnly: true),
            new("Imported", "A3", "", Format: new(Bold: true), FormatOnly: true),
            new("Imported", "A4", "", Format: new(Bold: true), FormatOnly: true)
        ]);
        using var original = Open(source);
        using var saved = Open(result);
        var before = original.WorkbookPart!.WorksheetParts.Single().Worksheet!;
        var after = saved.WorkbookPart!.WorksheetParts.Single().Worksheet!;
        Assert.DoesNotContain(before.Descendants<Cell>(), cell => cell.CellReference?.Value == "A2");
        Assert.Equal(before.GetFirstChild<Columns>()!.OuterXml, after.GetFirstChild<Columns>()!.OuterXml);
        Assert.Equal(before.Descendants<Cell>().Count() + 3, after.Descendants<Cell>().Count());
        Assert.Equal(10U, FormatOf(saved, CellAt(saved, "A2")).NumberFormatId!.Value);
        Assert.Equal(0U, FormatOf(saved, CellAt(saved, "A3")).NumberFormatId!.Value);
        Assert.Equal(14U, FormatOf(saved, CellAt(saved, "A4")).NumberFormatId!.Value);
        AssertValid(saved);
    }

    [Fact]
    public void IncludesFormattingFromStyleZeroForUnstyledColumns()
    {
        using var source = ImportedWorkbook();
        using (var document = SpreadsheetDocument.Open(source, true))
            document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellFormats!.Elements<CellFormat>().First().NumberFormatId = 2U;

        source.Position = 0;
        var sheet = Assert.Single(BrowserWorkbook.Read(source));
        Assert.Equal(new BrowserCellFormat(NumberFormat: "number", NumberFormatId: 2), sheet.ColumnFormats[2]);
        Assert.Equal(sheet.ColumnFormats[2], sheet.ColumnFormats[52]);
        Assert.Equal("percent", sheet.ColumnFormats[1].NumberFormat);
    }

    [Fact]
    public void FormattingOnlyPreservesValuesFormulasAndUnrelatedStyles()
    {
        using var source = ImportedWorkbook();
        var change = JsonSerializer.Deserialize<BrowserChange>("""
            {"sheet":"Imported","address":"A1","value":"","formatOnly":true,
             "format":{"bold":true,"italic":null,"color":"#1166ee","fill":null,"numberFormat":null}}
            """, JsonSerializerOptions.Web)!;

        using var result = BrowserWorkbook.Apply(source,
        [
            change,
            change with { Address = "B2" },
            new("Imported", "C1", "", Formula: true, Format: new(Fill: "none"), FormatOnly: true)
        ]);
        using var original = Open(source);
        using var saved = Open(result);
        var styles = saved.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
        var beforeStyles = original.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
        var formatted = CellAt(saved, "A1");
        Assert.Equal("1.2300", formatted.CellValue!.Text);
        Assert.Equal(formatted.StyleIndex!.Value, CellAt(saved, "B2").StyleIndex!.Value);
        Assert.Null(CellAt(saved, "B2").CellValue);
        Assert.Equal(CellAt(original, "B1").OuterXml, CellAt(saved, "B1").OuterXml);
        Assert.Equal(CellAt(original, "D1").OuterXml, CellAt(saved, "D1").OuterXml);

        var changed = FormatOf(saved, formatted);
        var changedFont = styles.Fonts!.Elements<Font>().ElementAt((int)changed.FontId!.Value);
        Assert.NotNull(changedFont.Bold);
        Assert.NotNull(changedFont.Italic);
        Assert.NotNull(changedFont.Underline);
        Assert.Equal("FF1166EE", changedFont.Color!.Rgb!.Value);
        Assert.Equal(1U, changed.BorderId!.Value);
        Assert.True(changed.Alignment!.WrapText!.Value);
        Assert.Equal(1U, changed.FormatId!.Value);
        Assert.False(changed.ApplyNumberFormat!.Value);
        Assert.False(changed.ApplyFill!.Value);
        Assert.Equal(beforeStyles.CellStyleFormats!.OuterXml, styles.CellStyleFormats!.OuterXml);
        Assert.Equal(beforeStyles.NumberingFormats!.OuterXml, styles.NumberingFormats!.OuterXml);
        Assert.Equal(beforeStyles.Fonts!.Elements<Font>().ElementAt(1).OuterXml, styles.Fonts.Elements<Font>().ElementAt(1).OuterXml);
        Assert.Equal(beforeStyles.Fills!.OuterXml, styles.Fills!.OuterXml);
        Assert.Equal(beforeStyles.CellFormats!.Elements<CellFormat>().ElementAt(1).OuterXml,
            styles.CellFormats!.Elements<CellFormat>().ElementAt(1).OuterXml);

        var formula = CellAt(saved, "C1");
        Assert.Equal("SUM(A1:B1)", formula.CellFormula!.Text);
        Assert.Equal("3.4800", formula.CellValue!.Text);
        Assert.Equal(0U, FormatOf(saved, formula).FillId!.Value);
        Assert.Equal(original.WorkbookPart.Workbook!.CalculationProperties!.OuterXml,
            saved.WorkbookPart.Workbook!.CalculationProperties!.OuterXml);
        Assert.Equal(original.WorkbookPart.CalculationChainPart!.CalculationChain!.OuterXml,
            saved.WorkbookPart.CalculationChainPart!.CalculationChain!.OuterXml);
        AssertValid(saved);

        result.Position = 0;
        var view = Assert.Single(BrowserWorkbook.Read(result));
        Assert.Equal(new BrowserCellFormat(true, true, "#1166EE", "#A7C0DE", "custom"), CellAt(view, "B2").Format);
        Assert.Null(CellAt(view, "C1").Format?.Fill);
    }

    [Fact]
    public void CreatesStylesForBlankCellsAndReusesRecordsAcrossSaves()
    {
        using var source = Workbook(includeStyles: false);
        var format = new BrowserCellFormat(Bold: true, Fill: "#dab619", NumberFormat: "date");
        using var first = BrowserWorkbook.Apply(source, [new("Imported", "A3", "", Format: format, FormatOnly: true)]);
        using var second = BrowserWorkbook.Apply(first, [new("Imported", "A4", "12", Format: format)]);
        using var saved = Open(second);
        var a3 = CellAt(saved, "A3");
        var a4 = CellAt(saved, "A4");
        Assert.Null(a3.CellValue);
        Assert.Equal("12", a4.CellValue!.Text);
        Assert.Equal(a3.StyleIndex!.Value, a4.StyleIndex!.Value);

        var styles = saved.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
        Assert.Equal(2U, styles.Fonts!.Count!.Value);
        Assert.Equal(3U, styles.Fills!.Count!.Value);
        Assert.Equal(2U, styles.CellFormats!.Count!.Value);
        Assert.Equal("yyyy-mm-dd", Assert.Single(styles.NumberingFormats!.Elements<NumberingFormat>()).FormatCode?.Value);
        var xf = FormatOf(saved, a3);
        Assert.Equal("FFDAB619", styles.Fills.Elements<Fill>().ElementAt((int)xf.FillId!.Value).PatternFill!.ForegroundColor!.Rgb!.Value);
        AssertValid(saved);

        second.Position = 0;
        var sheet = Assert.Single(BrowserWorkbook.Read(second));
        Assert.False(sheet.Date1904);
        Assert.Equal(format with { Fill = "#DAB619", NumberFormatId = 164 }, CellAt(sheet, "A3").Format);
        Assert.False(CellAt(sheet, "A3").ReadOnly);
        second.Position = 0;
        using var repeated = BrowserWorkbook.Apply(second, [new("Imported", "A3", "", Format: format, FormatOnly: true)]);
        Assert.Equal(second.ToArray(), repeated.ToArray());
    }

    [Fact]
    public void SavesAllNumberFormatsAndContinuesToAllowValueEdits()
    {
        using var source = ImportedWorkbook();
        using var first = BrowserWorkbook.Apply(source,
        [
            new("Imported", "A1", "5", Format: new(NumberFormat: "currency")),
            new("Imported", "B1", "", Format: new(NumberFormat: "general"), FormatOnly: true),
            new("Imported", "E1", "", Format: new(NumberFormat: "percent"), FormatOnly: true),
            new("Imported", "J2", "42", Format: new(NumberFormat: "number"))
        ]);
        using var second = BrowserWorkbook.Apply(first, [new("Imported", "A1", "150.5")]);
        using var saved = Open(second);
        var styles = saved.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
        Assert.Equal("150.5", CellAt(saved, "A1").CellValue!.Text);
        Assert.Equal(165U, FormatOf(saved, CellAt(saved, "A1")).NumberFormatId!.Value);
        Assert.Equal("[$$-409]#,##0.00", styles.NumberingFormats!.Elements<NumberingFormat>().Last().FormatCode!.Value);
        Assert.Equal(0U, FormatOf(saved, CellAt(saved, "B1")).NumberFormatId!.Value);
        Assert.Equal(10U, FormatOf(saved, CellAt(saved, "E1")).NumberFormatId!.Value);
        Assert.Equal(2U, FormatOf(saved, CellAt(saved, "J2")).NumberFormatId!.Value);
        Assert.Null(CellAt(saved, "C1").CellValue);
        Assert.True(saved.WorkbookPart.Workbook!.CalculationProperties!.FullCalculationOnLoad!.Value);
        AssertValid(saved);
    }

    [Theory]
    [InlineData("J1", "date", 14U)]
    [InlineData("K1", "number", 185U)]
    public void RestoresExactImportedNumberFormat(string address, string preset, uint id)
    {
        using var source = ImportedWorkbook();
        var format = CellAt(Assert.Single(BrowserWorkbook.Read(source)), address).Format;
        Assert.Equal(preset, format?.NumberFormat);
        Assert.Equal(id, format?.NumberFormatId);
        Assert.Equal(id, JsonSerializer.SerializeToElement(format, JsonSerializerOptions.Web)
            .GetProperty("numberFormatId").GetUInt32());

        source.Position = 0;
        using var percent = BrowserWorkbook.Apply(source,
            [new("Imported", address, "", Format: new(NumberFormat: "percent"), FormatOnly: true)]);
        using (var saved = Open(percent))
            Assert.Equal(10U, FormatOf(saved, CellAt(saved, address)).NumberFormatId!.Value);

        percent.Position = 0;
        using var restored = BrowserWorkbook.Apply(percent,
            [new("Imported", address, "", Format: format, FormatOnly: true)]);
        using var document = Open(restored);
        Assert.Equal(id, FormatOf(document, CellAt(document, address)).NumberFormatId!.Value);
        using var original = Open(source);
        Assert.Equal(original.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.NumberingFormats!.OuterXml,
            document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.NumberingFormats!.OuterXml);
        AssertValid(document);
    }

    [Theory]
    [InlineData("L1", 1U)]
    [InlineData("M1", 3U)]
    [InlineData("N1", 4U)]
    public void ClearsAndRestoresUnsupportedFillsWithoutRewritingTheirDefinitions(string address, uint id)
    {
        using var source = ImportedWorkbook();
        var format = Assert.IsType<BrowserCellFormat>(CellAt(Assert.Single(BrowserWorkbook.Read(source)), address).Format);
        Assert.Equal("unsupported", format.Fill);
        Assert.Equal(id, format.FillId);
        Assert.Matches("^[0-9a-f]{64}$", Assert.IsType<string>(format.FillFingerprint));
        var json = JsonSerializer.SerializeToElement(format, JsonSerializerOptions.Web);
        Assert.Equal("unsupported", json.GetProperty("fill").GetString());
        Assert.Equal(id, json.GetProperty("fillId").GetUInt32());
        Assert.Equal(format.FillFingerprint, json.GetProperty("fillFingerprint").GetString());
        var roundTripped = json.Deserialize<BrowserCellFormat>(JsonSerializerOptions.Web);
        Assert.Equal(format, roundTripped);

        source.Position = 0;
        using var cleared = BrowserWorkbook.Apply(source,
            [new("Imported", address, "", Format: new(Fill: "none"), FormatOnly: true)]);
        using (var saved = Open(cleared))
            Assert.Equal(0U, FormatOf(saved, CellAt(saved, address)).FillId!.Value);

        cleared.Position = 0;
        using var restored = BrowserWorkbook.Apply(cleared,
            [new("Imported", address, "", Format: roundTripped, FormatOnly: true)]);
        Assert.Equal(format, CellAt(Assert.Single(BrowserWorkbook.Read(restored)), address).Format);
        using var document = Open(restored);
        Assert.Equal(id, FormatOf(document, CellAt(document, address)).FillId!.Value);
        using var original = Open(source);
        Assert.Equal(original.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Fills!.OuterXml,
            document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Fills!.OuterXml);
        AssertValid(document);
    }

    [Theory]
    [InlineData("L1", 1U)]
    [InlineData("M1", 3U)]
    public void RejectsRestoringAnUnsupportedFillChangedByAPeerAtTheSameId(string address, uint id)
    {
        using var source = ImportedWorkbook();
        var original = Assert.IsType<BrowserCellFormat>(CellAt(Assert.Single(BrowserWorkbook.Read(source)), address).Format);

        using var peer = new MemoryStream();
        source.WriteTo(peer);
        peer.Position = 0;
        using (var document = SpreadsheetDocument.Open(peer, true))
        {
            var styles = document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            var fill = styles.Fills!.Elements<Fill>().ElementAt((int)id);
            if (fill.PatternFill is { } pattern)
                pattern.PatternType = PatternValues.DarkGrid;
            else
                fill.GradientFill!.Elements<GradientStop>().First().GetFirstChild<Color>()!.Rgb = "FF336699";
            styles.Save();
        }

        peer.Position = 0;
        var current = Assert.IsType<BrowserCellFormat>(CellAt(Assert.Single(BrowserWorkbook.Read(peer)), address).Format);
        Assert.Equal(id, current.FillId);
        Assert.Equal("unsupported", current.Fill);
        Assert.NotEqual(original.FillFingerprint, current.FillFingerprint);

        peer.Position = 0;
        using var cleared = BrowserWorkbook.Apply(peer,
            [new("Imported", address, "", Format: new(Fill: "none"), FormatOnly: true)]);
        var before = cleared.ToArray();
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(cleared,
        [
            new("Imported", "A1", "3", Format: new(Bold: true)),
            new("Imported", address, "", Format: original, FormatOnly: true)
        ]));
        Assert.Equal(before, cleared.ToArray());
        using var saved = Open(cleared);
        Assert.Equal("1.2300", CellAt(saved, "A1").CellValue!.Text);
        Assert.Equal(0U, FormatOf(saved, CellAt(saved, address)).FillId!.Value);
        AssertValid(saved);
    }

    [Theory]
    [InlineData("M1", 3U, true, "4")]
    [InlineData("M1", 3U, true, " 4 ")]
    [InlineData("N1", 4U, false, "1")]
    [InlineData("N1", 4U, false, " 1 ")]
    public void UnsupportedFillFingerprintTracksOnlyReferencedColorSlots(string address, uint id, bool themeGradient, string colorSlot)
    {
        using var source = ImportedWorkbook();
        using (var document = SpreadsheetDocument.Open(source, true))
        {
            var styles = document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            var fill = styles.Fills!.Elements<Fill>().ElementAt((int)id);
            if (themeGradient)
            {
                var color = fill.GradientFill!.Elements<GradientStop>().Last().GetFirstChild<Color>()!;
                color.Rgb = null;
                color.Theme = new UInt32Value { InnerText = colorSlot };
            }
            else
            {
                fill.PatternFill = new PatternFill(new ForegroundColor { Rgb = "FF000000" },
                    new BackgroundColor { Indexed = new UInt32Value { InnerText = colorSlot } }) { PatternType = PatternValues.DarkGrid };
                styles.Colors = new Colors(new IndexedColors(
                    new RgbColor { Rgb = "FF000000" }, new RgbColor { Rgb = "FFFFFFFF" }));
            }
            styles.Save();
        }

        using var peer = new MemoryStream();
        source.WriteTo(peer);
        var originalXml = ReadFillXml(source);
        var attribute = themeGradient ? "theme" : "indexed";
        Assert.Contains($"{attribute}=\"{colorSlot}\"", originalXml, StringComparison.Ordinal);
        source.Position = 0;
        var original = Assert.IsType<BrowserCellFormat>(CellAt(Assert.Single(BrowserWorkbook.Read(source)), address).Format);
        Assert.Equal("unsupported", original.Fill);
        Assert.Equal(id, original.FillId);
        Assert.NotNull(original.FillFingerprint);

        var unrelated = ChangePeerColor(referenced: false);
        Assert.Equal(original, unrelated);
        var current = ChangePeerColor(referenced: true);
        Assert.Equal("unsupported", current.Fill);
        Assert.Equal(id, current.FillId);
        Assert.NotNull(current.FillFingerprint);

        peer.Position = 0;
        using var cleared = BrowserWorkbook.Apply(peer,
            [new("Imported", address, "", Format: new(Fill: "none"), FormatOnly: true)]);
        using (var saved = Open(cleared))
            Assert.Equal(0U, FormatOf(saved, CellAt(saved, address)).FillId!.Value);

        cleared.Position = 0;
        Assert.Multiple(
            () => Assert.NotEqual(original.FillFingerprint, current.FillFingerprint),
            () => Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(cleared,
                [new("Imported", address, "", Format: original, FormatOnly: true)])));

        string ReadFillXml(MemoryStream stream)
        {
            using var document = Open(stream);
            using var stylesXml = document.WorkbookPart!.WorkbookStylesPart!.GetStream();
            var styles = XDocument.Load(stylesXml).Root!;
            return styles.Element(styles.Name.Namespace + "fills")!.Elements().ElementAt((int)id)
                .ToString(SaveOptions.DisableFormatting);
        }

        BrowserCellFormat ChangePeerColor(bool referenced)
        {
            peer.Position = 0;
            using (var document = SpreadsheetDocument.Open(peer, true))
            {
                var workbook = document.WorkbookPart!;
                if (themeGradient)
                {
                    var theme = workbook.ThemePart!.Theme!;
                    var scheme = theme.ThemeElements!.ColorScheme!;
                    OpenXmlElement accent = referenced ? scheme.GetFirstChild<Drawing.Accent1Color>()! :
                        scheme.GetFirstChild<Drawing.Accent2Color>()!;
                    accent.GetFirstChild<Drawing.RgbColorModelHex>()!.Val = "336699";
                    theme.Save();
                }
                else
                {
                    var styles = workbook.WorkbookStylesPart!.Stylesheet!;
                    styles.Colors!.IndexedColors!.Elements<RgbColor>().ElementAt(referenced ? 1 : 0).Rgb = "FF336699";
                    styles.Save();
                }
            }

            Assert.Equal(originalXml, ReadFillXml(peer));
            peer.Position = 0;
            return Assert.IsType<BrowserCellFormat>(CellAt(Assert.Single(BrowserWorkbook.Read(peer)), address).Format);
        }
    }

    [Fact]
    public void DistinguishesCalculatedResultTypesAndPreservesTextFormulaCacheDuringFormatting()
    {
        using var source = ImportedWorkbook();
        var sheet = Assert.Single(BrowserWorkbook.Read(source));
        var text = CellAt(sheet, "O1");
        Assert.Equal("1", text.Value);
        Assert.Equal("text", text.ResultType);
        Assert.True(text.Calculated);
        Assert.Equal("number", CellAt(sheet, "C1").ResultType);
        Assert.Equal("boolean", CellAt(sheet, "P1").ResultType);
        Assert.Equal("error", CellAt(sheet, "Q1").ResultType);
        Assert.Null(CellAt(sheet, "A1").ResultType);
        Assert.Equal("text", JsonSerializer.SerializeToElement(text, JsonSerializerOptions.Web).GetProperty("resultType").GetString());

        source.Position = 0;
        using var result = BrowserWorkbook.Apply(source,
            [new("Imported", "O1", "", Format: new(NumberFormat: "date", NumberFormatId: 14), FormatOnly: true)]);
        using var saved = Open(result);
        var formula = CellAt(saved, "O1");
        Assert.Equal("\"1\"", formula.CellFormula!.Text);
        Assert.Equal(CellValues.String, formula.DataType!.Value);
        Assert.Equal("cached text", formula.CellValue!.Text);
        AssertValid(saved);
    }

    [Theory]
    [InlineData(null, 14U, null, null)]
    [InlineData("general", 0U, null, null)]
    [InlineData("percent", 14U, null, null)]
    [InlineData("date", 999U, null, null)]
    [InlineData("number", 164U, null, null)]
    [InlineData(null, null, null, 1U)]
    [InlineData(null, null, "none", 1U)]
    [InlineData(null, null, "#ABCDEF", 1U)]
    [InlineData(null, null, "unsupported", null)]
    [InlineData(null, null, "unsupported", 0U)]
    [InlineData(null, null, "unsupported", 1U)]
    [InlineData(null, null, "unsupported", 2U)]
    [InlineData(null, null, "unsupported", 999U)]
    public void RejectsMismatchedOrMissingStyleReferences(string? numberFormat, uint? numberId, string? fill, uint? fillId)
    {
        using var source = ImportedWorkbook();
        var format = new BrowserCellFormat(NumberFormat: numberFormat, NumberFormatId: numberId, Fill: fill, FillId: fillId);
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(source,
            [new("Imported", "A1", "", Format: format, FormatOnly: true)]));
    }

    [Theory]
    [InlineData(null, null)]
    [InlineData("none", null)]
    [InlineData("#ABCDEF", null)]
    [InlineData("unsupported", null)]
    [InlineData("unsupported", 1U)]
    public void RejectsUnrelatedFillFingerprints(string? fill, uint? fillId)
    {
        using var source = ImportedWorkbook();
        var gradient = CellAt(Assert.Single(BrowserWorkbook.Read(source)), "M1").Format!;
        Assert.NotNull(gradient.FillFingerprint);

        source.Position = 0;
        var format = new BrowserCellFormat(Fill: fill, FillId: fillId, FillFingerprint: gradient.FillFingerprint);
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(source,
            [new("Imported", "A1", "", Format: format, FormatOnly: true)]));
    }

    [Theory]
    [InlineData("#123", null, null)]
    [InlineData("#ＡＢＣＤＥＦ", null, null)]
    [InlineData(null, "#12345678", null)]
    [InlineData(null, "url(x)", null)]
    [InlineData(null, null, "custom")]
    [InlineData(null, null, "0.000")]
    public void RejectsInvalidStylesAtomically(string? color, string? fill, string? numberFormat)
    {
        using var source = ImportedWorkbook();
        var before = source.ToArray();
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(source,
        [
            new("Imported", "A1", "3", Format: new(Bold: true)),
            new("Imported", "B1", "", Format: new(Color: color, Fill: fill, NumberFormat: numberFormat), FormatOnly: true)
        ]));
        Assert.Equal(before, source.ToArray());
    }

    [Fact]
    public void FormattingTheAnchorRetainsTheMergedRange()
    {
        using var source = ImportedWorkbook();
        using var saved = BrowserWorkbook.Apply(source,
            [new("Imported", "G1", "", Format: new(Bold: true), FormatOnly: true)]);
        Assert.True(CellAt(BrowserWorkbook.Read(saved)[0], "G1").Format?.Bold);
        saved.Position = 0;
        using var document = SpreadsheetDocument.Open(saved, false);
        var merged = document.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<MergeCell>().Single();
        Assert.Equal("G1:H1", merged.Reference?.Value);
    }

    [Theory]
    [InlineData("D1", false)]
    [InlineData("H1", false)]
    [InlineData("A1", true)]
    public void FormattingOnlyHonorsReadOnlyCells(string address, bool protect)
    {
        using var source = ImportedWorkbook(protect);
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(source,
            [new("Imported", address, "", Format: new(Bold: true), FormatOnly: true)]));
    }

    private static BrowserCell CellAt(BrowserSheet sheet, string address) =>
        Assert.Single(sheet.Cells, cell => cell.Address == address);

    private static Cell CellAt(SpreadsheetDocument document, string address) =>
        Assert.Single(document.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>(),
            cell => cell.CellReference?.Value == address);

    private static CellFormat FormatOf(SpreadsheetDocument document, Cell cell) =>
        document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellFormats!.Elements<CellFormat>()
            .ElementAt((int)cell.StyleIndex!.Value);

    private static SpreadsheetDocument Open(MemoryStream stream)
    {
        stream.Position = 0;
        return SpreadsheetDocument.Open(stream, false);
    }

    private static void AssertValid(SpreadsheetDocument document)
    {
        var errors = new OpenXmlValidator(FileFormatVersions.Office2019).Validate(document).ToArray();
        Assert.True(errors.Length == 0, string.Join("\n", errors.Select(error => $"{error.Path?.XPath}: {error.Description}")));
    }

    private static MemoryStream ImportedWorkbook(bool protect = false) => Workbook(includeStyles: true, protect);

    private static MemoryStream Workbook(bool includeStyles, bool protect = false)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            var worksheet = workbook.AddNewPart<WorksheetPart>();
            workbook.Workbook = new Workbook(new WorkbookProperties { Date1904 = includeStyles },
                new Sheets(new Sheet { Name = "Imported", SheetId = 1U, Id = workbook.GetIdOfPart(worksheet) }),
                new CalculationProperties { CalculationId = 191029U, CalculationMode = CalculateModeValues.Manual, CalculationCompleted = true });
            if (includeStyles)
            {
                AddImportedStyles(workbook);
                var formula = Numeric("C1", "3.4800", 1);
                formula.CellFormula = new CellFormula("SUM(A1:B1)");
                workbook.AddNewPart<CalculationChainPart>().CalculationChain =
                    new CalculationChain(new CalculationCell { CellReference = "C1", SheetId = 1 });
                var rich = new Cell(new InlineString(new Run(new Text("Keep rich")), new Run(new Text(" text"))))
                    { CellReference = "D1", DataType = CellValues.InlineString, StyleIndex = 1U };
                worksheet.Worksheet = new Worksheet(
                    new Columns(new Column { Min = 1, Max = 1, Style = 3U },
                        new Column { Min = 10, Max = 10, Style = 5U }),
                    new SheetData(
                        new Row(Numeric("A1", "1.2300", 1), Numeric("B1", "2.2500", 1), formula, rich,
                            Numeric("E1", "100.25", 2), Numeric("F1", "0.15", 3), Numeric("I1", "50", 4),
                            Numeric("J1", "1", 5), Numeric("K1", "1000", 6), Numeric("L1", "1", 7),
                            Numeric("M1", "1", 8), Numeric("N1", "1", 9),
                            CachedFormula("O1", "\"1\"", "cached text", CellValues.String),
                            CachedFormula("P1", "1=1", "1", CellValues.Boolean),
                            CachedFormula("Q1", "1/0", "#DIV/0!", CellValues.Error)) { RowIndex = 1U },
                        new Row(new Cell { CellReference = "B2", StyleIndex = 1U }, Numeric("J2", "15")) { RowIndex = 2U },
                        new Row { RowIndex = 3U, CustomFormat = true },
                        new Row { RowIndex = 4U, StyleIndex = 5U, CustomFormat = true },
                        new Row(Numeric("A5", "1", 0)) { RowIndex = 5U }),
                    new MergeCells(new MergeCell { Reference = "G1:H1" }));
                if (protect)
                    worksheet.Worksheet.InsertAfter(new SheetProtection { Sheet = true }, worksheet.Worksheet.GetFirstChild<SheetData>());
            }
            else
            {
                worksheet.Worksheet = new Worksheet(new SheetData(new Row(Numeric("A1", "8")) { RowIndex = 1U }));
            }
        }
        stream.Position = 0;
        return stream;
    }

    private static Cell Numeric(string address, string value, uint? style = null) =>
        new() { CellReference = address, CellValue = new CellValue(value), StyleIndex = style };

    private static Cell CachedFormula(string address, string formula, string cache, CellValues type) =>
        new(new CellFormula(formula), new CellValue(cache)) { CellReference = address, DataType = type, StyleIndex = 3U };

    private static void AddImportedStyles(WorkbookPart workbook)
    {
        using var themeSource = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());
        using var presentation = PresentationDocument.Open(themeSource, false);
        using var theme = presentation.PresentationPart!.SlideMasterParts.Single().ThemePart!.GetStream();
        workbook.AddNewPart<ThemePart>().FeedData(theme);

        var customStyle = new CellFormat(new Alignment { WrapText = true })
        {
            NumberFormatId = 0U, FontId = 0U, FillId = 0U, BorderId = 1U, FormatId = 1U,
            ApplyNumberFormat = false, ApplyFont = false, ApplyFill = false, ApplyBorder = true, ApplyAlignment = true
        };
        workbook.AddNewPart<WorkbookStylesPart>().Stylesheet = new Stylesheet(
            new NumberingFormats(new NumberingFormat { NumberFormatId = 164U, FormatCode = "0.0000;[Red](0.0000)" },
                new NumberingFormat { NumberFormatId = 185U, FormatCode = "#,##0.00" }) { Count = 2U },
            new Fonts(new Font(new FontName { Val = "Calibri" }),
                new Font(new Bold { Val = false }, new Italic(), new Underline { Val = UnderlineValues.Double },
                    new Color { Indexed = 17U }, new FontName { Val = "Arial" })) { Count = 2U },
            new Fills(new Fill(new PatternFill { PatternType = PatternValues.None }),
                new Fill(new PatternFill { PatternType = PatternValues.Gray125 }),
                new Fill(new PatternFill(new ForegroundColor { Theme = 4U, Tint = 0.5 }) { PatternType = PatternValues.Solid }),
                new Fill(new GradientFill(
                    new GradientStop(new Color { Rgb = "FF000000" }) { Position = 0 },
                    new GradientStop(new Color { Rgb = "FFFFFFFF" }) { Position = 1 })),
                new Fill(new PatternFill(new ForegroundColor { Auto = true }) { PatternType = PatternValues.Solid }))
                { Count = 5U },
            new Borders(new Border(), new Border(new BottomBorder { Style = BorderStyleValues.Thin })) { Count = 2U },
            new CellStyleFormats(Xf(0U), new CellFormat { NumberFormatId = 164U, FontId = 1U, FillId = 2U, BorderId = 0U })
                { Count = 2U },
            new CellFormats(Xf(0U, 0U), customStyle, Xf(2U, 0U), Xf(10U, 0U), Xf(7U, 0U), Xf(14U, 0U),
                Xf(185U, 0U), Xf(0U, 0U, 1U), Xf(0U, 0U, 3U), Xf(0U, 0U, 4U)) { Count = 10U },
            new CellStyles(new CellStyle { Name = "Normal", FormatId = 0U, BuiltinId = 0U },
                new CellStyle { Name = "Imported", FormatId = 1U }) { Count = 2U });

        static CellFormat Xf(uint number, uint? baseId = null, uint fillId = 0) =>
            new() { NumberFormatId = number, FontId = 0U, FillId = fillId, BorderId = 0U, FormatId = baseId };
    }
}
