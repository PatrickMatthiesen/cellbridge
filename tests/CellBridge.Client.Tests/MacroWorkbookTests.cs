using System.Xml.Linq;
using CellBridge.Client.Excel;
using CellBridge.TestFixtures;

namespace CellBridge.Client.Tests;

public sealed class MacroWorkbookTests
{
    [Fact]
    public void CellMergePreservesAllOtherPartsOfAnExistingMacroWorkbook()
    {
        var source = InertMacroOfficePackage.Create();
        var result = ExcelWorkbook.MergeCells(source, source, 1, [new("A1", ExcelCellValue.Number(42))]);
        Assert.Equal(ExcelWriteStatus.Success, result.Status);
        var before = InertMacroOfficePackage.ReadParts(source);
        var after = InertMacroOfficePackage.ReadParts(Assert.IsType<byte[]>(result.Package));
        Assert.Equal(before.Keys.Order(), after.Keys.Order());
        foreach (var (path, content) in before.Where(part => part.Key is not (InertMacroOfficePackage.Worksheet or "xl/workbook.xml")))
            Assert.Equal(content, after[path]);
        using var worksheetBytes = new MemoryStream(after[InertMacroOfficePackage.Worksheet]);
        var worksheet = XDocument.Load(worksheetBytes);
        var value = Assert.Single(worksheet.Descendants(), element => element.Name.LocalName == "v");
        Assert.Equal("42", value.Value);
        using var workbookBytes = new MemoryStream(after["xl/workbook.xml"]);
        var workbook = XDocument.Load(workbookBytes);
        var recalculate = Assert.Single(workbook.Descendants(), element => element.Name.LocalName == "calcPr");
        Assert.Equal("true", (string?)recalculate.Attribute("fullCalcOnLoad"));
    }

    [Fact]
    public void RejectsSheetCreationAndEditingSignedMacroWorkbooks()
    {
        var unsigned = InertMacroOfficePackage.Create();
        Assert.Throws<NotSupportedException>(() => ExcelWorkbook.AddSheet(unsigned, "New sheet"));
        var signed = InertMacroOfficePackage.Create(signed: true);
        Assert.Single(ExcelWorkbook.ListSheets(signed));
        Assert.Throws<NotSupportedException>(() =>
            ExcelWorkbook.MergeCells(signed, signed, 1, [new("A1", ExcelCellValue.Number(42))]));
    }
}
