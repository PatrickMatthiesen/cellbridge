using System.Text.Json;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.WebDemo.Tests;

public sealed partial class WorkbookFormattingTests
{
    [Theory]
    [InlineData("#,##0.00;[Red](#,##0.00);0.00")]
    [InlineData("0.0%;[Red](0.0%);0.0%")]
    [InlineData("#,##0;[Red](#,##0);0")]
    [InlineData("#,##0.0;[Red](#,##0.0);0.0")]
    [InlineData("0.00000000\" crates; each\"")]
    [InlineData("dd mmm yyyy")]
    public void AuthorsAndProjectsSupportedCustomNumberCodes(string code)
    {
        using var source = Workbook(includeStyles: false);
        var format = new BrowserCellFormat(NumberFormat: "custom", NumberCode: code);
        using var saved = BrowserWorkbook.Apply(source, [NativeEdit("A1", format), NativeEdit("A2", format)]);
        using (var document = Open(saved))
        {
            var styles = document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            var nativeCode = Assert.Single(styles.NumberingFormats!.Elements<NumberingFormat>());
            Assert.Equal(code, nativeCode.FormatCode!.Value);
            Assert.Equal(nativeCode.NumberFormatId!.Value, FormatOf(document, CellAt(document, "A1")).NumberFormatId!.Value);
            Assert.Equal(CellAt(document, "A1").StyleIndex!.Value, CellAt(document, "A2").StyleIndex!.Value);
            Assert.Equal("8", CellAt(document, "A1").CellValue!.Text);
            Assert.Null(CellAt(document, "A2").CellValue);
            AssertValid(document);
        }

        saved.Position = 0;
        var sheet = Assert.Single(BrowserWorkbook.Read(saved));
        var cell = CellAt(sheet, "A1");
        var appearance = CellAppearance(sheet, "A1");
        Assert.Equal("custom", cell.Format?.NumberFormat);
        Assert.True(appearance.NumberCodeEditable);
        Assert.Equal(164U, appearance.NumberFormatId);
        Assert.Equal(code, appearance.NumberCode);
        var json = JsonSerializer.SerializeToElement(appearance, JsonSerializerOptions.Web);
        Assert.True(json.GetProperty("numberCodeEditable").GetBoolean());
        Assert.Equal(code, json.GetProperty("numberCode").GetString());
        Assert.Equal(164U, json.GetProperty("numberFormatId").GetUInt32());

        saved.Position = 0;
        using var repeated = BrowserWorkbook.Apply(saved, [NativeEdit("A1", format)]);
        Assert.Equal(saved.ToArray(), repeated.ToArray());
    }

    [Fact]
    public void RestoresExactImportedCustomIdWhenTheSameCodeExistsAtAnotherId()
    {
        using var source = ImportedWorkbook();
        using (var document = SpreadsheetDocument.Open(source, true))
        {
            var styles = document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            var formats = styles.NumberingFormats!;
            formats.AppendChild(new NumberingFormat { NumberFormatId = 188U, FormatCode = "0.0000;[Red](0.0000)" });
            formats.Count = 3U;
            styles.CellStyleFormats!.Elements<CellFormat>().ElementAt(1).NumberFormatId = 188U;
        }

        source.Position = 0;
        var appearance = CellAppearance(Assert.Single(BrowserWorkbook.Read(source)), "A1");
        Assert.True(appearance.NumberCodeEditable);
        Assert.Equal(188U, appearance.NumberFormatId);
        var restore = new BrowserCellFormat(NumberFormat: "custom", NumberCode: appearance.NumberCode,
            NumberFormatId: appearance.NumberFormatId);
        source.Position = 0;
        using var changed = BrowserWorkbook.Apply(source, [NativeEdit("A1", new(NumberFormat: "percent"))]);
        using var restored = BrowserWorkbook.Apply(changed,
            [NativeEdit("A1", restore), NativeEdit("A5", restore with { NumberFormatId = null })]);
        using var saved = Open(restored);
        Assert.Equal(188U, FormatOf(saved, CellAt(saved, "A1")).NumberFormatId!.Value);
        Assert.Equal(164U, FormatOf(saved, CellAt(saved, "A5")).NumberFormatId!.Value);
        using var original = Open(source);
        Assert.Equal(original.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.NumberingFormats!.OuterXml,
            saved.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.NumberingFormats!.OuterXml);
        AssertValid(saved);
    }

    [Fact]
    public void RetainsUnsupportedNativeNumberCodesDuringUnrelatedEdits()
    {
        const string unsupported = "0.00E+00";
        using var source = ImportedWorkbook();
        using (var document = SpreadsheetDocument.Open(source, true))
            document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.NumberingFormats!
                .Elements<NumberingFormat>().First().FormatCode = unsupported;

        source.Position = 0;
        using var saved = BrowserWorkbook.Apply(source, [NativeEdit("A1", new(Indent: 2))]);
        var appearance = CellAppearance(Assert.Single(BrowserWorkbook.Read(saved)), "A1");
        Assert.Equal(unsupported, appearance.NumberCode);
        Assert.False(appearance.NumberCodeEditable);
        Assert.Null(appearance.NumberFormatId);
        using var original = Open(source);
        using var documentAfter = Open(saved);
        Assert.False(FormatOf(documentAfter, CellAt(documentAfter, "A1")).ApplyNumberFormat!.Value);
        Assert.Equal(original.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.NumberingFormats!.OuterXml,
            documentAfter.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.NumberingFormats!.OuterXml);
        AssertValid(documentAfter);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("[Red]0")]
    [InlineData("0;[Blue](0)")]
    [InlineData("0.00E+00")]
    [InlineData("0;;0")]
    [InlineData("0;0;0;@")]
    [InlineData("0.000000000")]
    [InlineData("0\"123456789012345678901234567890123\"")]
    [InlineData("0\"01234567890123456789012345678901\";0\"01234567890123456789012345678901\"")]
    [InlineData("0\"bad\u0001\"")]
    public void RejectsUnsupportedNumberCodesAtomically(string? code) =>
        AssertNativeFormatRejected(new(NumberFormat: "custom", NumberCode: code));

    [Fact]
    public void RejectsNumberCodesWithWrongKindsOrRestoreIds()
    {
        AssertNativeFormatRejected(new(NumberFormat: "number", NumberCode: "0"));
        AssertNativeFormatRejected(new(NumberFormat: "custom", NumberCode: "0.00;[Red](0.00)", NumberFormatId: 164));
        AssertNativeFormatRejected(new(NumberFormat: "custom", NumberCode: "0.0000;[Red](0.0000)", NumberFormatId: 999));
        AssertNativeFormatRejected(new(NumberFormat: "custom", NumberCode: "0", NumberFormatId: 1));
        AssertNativeFormatRejected(new(NumberFormat: "custom", NumberCode: "0", Decimals: 3));
    }

    [Fact]
    public void AppliesAndClearsIndentAndNativeBorderSidesWhilePreservingNeighboringProperties()
    {
        using var source = ImportedWorkbook();
        using (var document = SpreadsheetDocument.Open(source, true))
        {
            var styles = document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            var border = styles.Borders!.Elements<Border>().ElementAt(1);
            border.DiagonalUp = true;
            border.DiagonalBorder = new DiagonalBorder(new Color { Rgb = "FF654321" }) { Style = BorderStyleValues.Thin };
            styles.CellFormats!.Elements<CellFormat>().ElementAt(1).Alignment!.TextRotation = 15U;
        }

        var format = JsonSerializer.Deserialize<BrowserCellFormat>("""
            {"indent":250,"borderTop":{"style":"mediumDashDot","color":"#12ab34"},
             "borderRight":{"style":"dotted"},"borderBottom":{"style":"none"},
             "borderLeft":{"style":"double","color":"#789abc"}}
            """, JsonSerializerOptions.Web)!;
        source.Position = 0;
        using var changed = BrowserWorkbook.Apply(source, [NativeEdit("A1", format), NativeEdit("B1", format)]);
        using (var saved = Open(changed))
        {
            var xf = FormatOf(saved, CellAt(saved, "A1"));
            Assert.Equal("1.2300", CellAt(saved, "A1").CellValue!.Text);
            Assert.Equal(CellAt(saved, "A1").StyleIndex!.Value, CellAt(saved, "B1").StyleIndex!.Value);
            Assert.Equal(250U, xf.Alignment!.Indent!.Value);
            Assert.Equal(HorizontalAlignmentValues.Left, xf.Alignment.Horizontal!.Value);
            Assert.Equal(15U, xf.Alignment.TextRotation!.Value);
            Assert.True(xf.Alignment.WrapText!.Value);
            Assert.True(xf.ApplyBorder!.Value);
            var border = BorderAt(saved, xf);
            Assert.Equal(BorderStyleValues.MediumDashDot, border.TopBorder!.Style!.Value);
            Assert.Equal("FF12AB34", border.TopBorder.Color!.Rgb!.Value);
            Assert.Equal(BorderStyleValues.Dotted, border.RightBorder!.Style!.Value);
            Assert.Null(border.RightBorder.Color);
            Assert.Equal(BorderStyleValues.Double, border.LeftBorder!.Style!.Value);
            Assert.Null(border.BottomBorder!.Style);
            Assert.True(border.DiagonalUp!.Value);
            Assert.Equal("FF654321", border.DiagonalBorder!.Color!.Rgb!.Value);
            AssertValid(saved);
        }

        changed.Position = 0;
        var appearance = CellAppearance(Assert.Single(BrowserWorkbook.Read(changed)), "A1");
        Assert.Equal(250, appearance.Indent);
        Assert.Equal("2px dashed #12AB34", appearance.Top);
        Assert.Equal(new BrowserBorderSide("mediumDashDot", "#12AB34"), appearance.BorderTop);
        Assert.Equal(new BrowserBorderSide("dotted"), appearance.BorderRight);
        Assert.Null(appearance.BorderBottom);
        Assert.Equal(new BrowserBorderSide("double", "#789ABC"), appearance.BorderLeft);
        changed.Position = 0;
        using var copiedAndCleared = BrowserWorkbook.Apply(changed,
        [
            NativeEdit("A1", new(Indent: 0, Horizontal: "general", BorderTop: new("none"), BorderBottom: new("thin"))),
            NativeEdit("A5", new(Indent: 250, BorderRight: appearance.BorderRight, BorderLeft: appearance.BorderLeft))
        ]);
        using var documentAfter = Open(copiedAndCleared);
        var cleared = FormatOf(documentAfter, CellAt(documentAfter, "A1"));
        Assert.Null(cleared.Alignment!.Indent);
        Assert.Null(cleared.Alignment.Horizontal);
        Assert.Equal(15U, cleared.Alignment.TextRotation!.Value);
        var clearedBorder = BorderAt(documentAfter, cleared);
        Assert.Null(clearedBorder.TopBorder!.Style);
        Assert.Equal(BorderStyleValues.Thin, clearedBorder.BottomBorder!.Style!.Value);
        Assert.Equal(BorderStyleValues.Double, clearedBorder.LeftBorder!.Style!.Value);
        var copied = FormatOf(documentAfter, CellAt(documentAfter, "A5"));
        Assert.Equal(250U, copied.Alignment!.Indent!.Value);
        Assert.Equal(clearedBorder.LeftBorder.OuterXml, BorderAt(documentAfter, copied).LeftBorder!.OuterXml);
        AssertValid(documentAfter);
    }

    [Fact]
    public void RestoresAThemedBorderSideWithoutFlatteningColorOrTouchingOtherSides()
    {
        using var source = ImportedWorkbook();
        using (var document = SpreadsheetDocument.Open(source, true))
        {
            var styles = document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            var border = styles.Borders!.Elements<Border>().ElementAt(1);
            border.BottomBorder!.Color = new Color { Theme = 4U, Tint = 0.5 };
            styles.CellStyleFormats!.Elements<CellFormat>().ElementAt(1).BorderId = 1U;
            styles.CellFormats!.Elements<CellFormat>().ElementAt(1).ApplyBorder = false;
        }

        source.Position = 0;
        var appearance = CellAppearance(Assert.Single(BrowserWorkbook.Read(source)), "A1");
        var side = Assert.IsType<BrowserBorderSide>(appearance.BorderBottom);
        Assert.Equal("thin", side.Style);
        Assert.Matches("^#[0-9A-F]{6}$", Assert.IsType<string>(side.Color));
        Assert.Equal(1U, side.SourceId);
        Assert.Matches("^[0-9a-f]{64}$", Assert.IsType<string>(side.SourceFingerprint));
        var wirePatch = JsonSerializer.SerializeToElement(new BrowserCellFormat(BorderBottom: side), JsonSerializerOptions.Web);
        var restore = wirePatch.Deserialize<BrowserCellFormat>(JsonSerializerOptions.Web);
        source.Position = 0;
        using var changed = BrowserWorkbook.Apply(source,
            [NativeEdit("A1", new(BorderBottom: new("none"), BorderRight: new("thick", "#ABCDEF")))]);
        using var restored = BrowserWorkbook.Apply(changed, [NativeEdit("A1", restore!)]);
        using var saved = Open(restored);
        var borderAfter = BorderAt(saved, FormatOf(saved, CellAt(saved, "A1")));
        Assert.Equal(4U, borderAfter.BottomBorder!.Color!.Theme!.Value);
        Assert.Equal(0.5, borderAfter.BottomBorder.Color.Tint!.Value);
        Assert.Null(borderAfter.BottomBorder.Color.Rgb);
        Assert.Equal("FFABCDEF", borderAfter.RightBorder!.Color!.Rgb!.Value);
        AssertValid(saved);

        using var peer = new MemoryStream(source.ToArray().Length);
        source.WriteTo(peer);
        peer.Position = 0;
        using (var document = SpreadsheetDocument.Open(peer, true))
            document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Borders!.Elements<Border>()
                .ElementAt(1).BottomBorder!.Color!.Tint = -0.5;
        peer.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserWorkbook.Apply(peer, [NativeEdit("A1", restore!)]));
    }

    [Fact]
    public void RejectsEditsToLogicalBorderSidesAndPreservesThemOnOtherSideEdits()
    {
        using var source = ImportedWorkbook();
        using (var document = SpreadsheetDocument.Open(source, true))
            document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Borders!.Elements<Border>().ElementAt(1).StartBorder =
                new StartBorder(new Color { Rgb = "FFABABAB" }) { Style = BorderStyleValues.Thin };

        source.Position = 0;
        var appearance = CellAppearance(Assert.Single(BrowserWorkbook.Read(source)), "A1");
        Assert.Equal("unsupported", appearance.BorderLeft?.Style);
        Assert.Equal("unsupported", appearance.BorderRight?.Style);
        source.Position = 0;
        Assert.Throws<InvalidDataException>(() =>
            BrowserWorkbook.Apply(source, [NativeEdit("A1", new(BorderLeft: new("none")))]));
        source.Position = 0;
        using var changed = BrowserWorkbook.Apply(source, [NativeEdit("A1", new(BorderTop: new("dashed")))]);
        using var saved = Open(changed);
        var border = BorderAt(saved, FormatOf(saved, CellAt(saved, "A1")));
        Assert.Equal("FFABABAB", border.StartBorder!.Color!.Rgb!.Value);
        Assert.Equal(BorderStyleValues.Dashed, border.TopBorder!.Style!.Value);
        AssertValid(saved);
    }

    [Fact]
    public void RejectsInvalidIndentAndBorderValues()
    {
        AssertNativeFormatRejected(new(Indent: -1));
        AssertNativeFormatRejected(new(Indent: 251));
        AssertNativeFormatRejected(new(Indent: 1, Horizontal: "center"));
        AssertNativeFormatRejected(new(BorderTop: new("unsupported")));
        AssertNativeFormatRejected(new(BorderTop: new("1px solid")));
        AssertNativeFormatRejected(new(BorderTop: new("thin", "blue")));
        AssertNativeFormatRejected(new(BorderTop: new("none", "#123456")));
        AssertNativeFormatRejected(new(BorderTop: new("thin", SourceId: 1)));
        AssertNativeFormatRejected(new(BorderTop: new("thin", SourceId: 999, SourceFingerprint: new string('a', 64))));
    }

    [Theory]
    [InlineData("""{"indent":"2"}""")]
    [InlineData("""{"indent":1.5}""")]
    [InlineData("""{"numberCode":42}""")]
    [InlineData("""{"borderTop":"thin"}""")]
    [InlineData("""{"borderTop":{"style":"thin","sourceId":"1"}}""")]
    public void RejectsInvalidNativeFormatJson(string json) =>
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<BrowserCellFormat>(json, JsonSerializerOptions.Web));

    private static BrowserChange NativeEdit(string address, BrowserCellFormat format) =>
        new("Imported", address, "", Format: format, FormatOnly: true);

    private static BrowserCellAppearance CellAppearance(BrowserSheet sheet, string address) =>
        sheet.Layout.Appearances[CellAt(sheet, address).AppearanceId!.Value];

    private static Border BorderAt(SpreadsheetDocument document, CellFormat xf) =>
        document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Borders!.Elements<Border>()
            .ElementAt((int)xf.BorderId!.Value);

    private static void AssertNativeFormatRejected(BrowserCellFormat format)
    {
        using var source = ImportedWorkbook();
        var original = source.ToArray();
        Assert.Throws<InvalidDataException>(() =>
            BrowserWorkbook.Apply(source, [NativeEdit("A1", new(Bold: true)), NativeEdit("B1", format)]));
        Assert.Equal(original, source.ToArray());
    }
}
