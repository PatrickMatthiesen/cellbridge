using System.IO.Compression;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.Storage.Tests;

public sealed class OfficePackageValidationTests
{
    private const string WorkbookUrl = "/workbook.xlsx";
    private const string WorkbookPart = "parts/main.xml";
    private const string WorkbookContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
    private const string SpreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string OfficeRelationshipsNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const long ExpandedLimit = 64 * 1024;
    private const string WorkbookXml = $"""
        <workbook xmlns="{SpreadsheetNamespace}" xmlns:r="{OfficeRelationshipsNamespace}">
          <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
        </workbook>
        """;

    [Theory]
    [InlineData(false, WorkbookPart)]
    [InlineData(true, WorkbookPart)]
    [InlineData(true, "/" + WorkbookPart)]
    public async Task AcceptsRelocatedWorkbookWithMatchingContentType(bool useDefault, string target)
    {
        using var package = CreateWorkbook(useDefault: useDefault, rootRelationships: OfficeDocumentRelationship(target));
        await OfficePackageValidation.ValidateDocumentAsync(package, WorkbookUrl, ExpandedLimit, CancellationToken.None);
    }

    [Fact]
    public async Task AcceptsRelocatedWorkbookWithEscapedPartName()
    {
        using var package = CreateWorkbook(workbookPart: "parts/main%201.xml");
        await OfficePackageValidation.ValidateDocumentAsync(package, WorkbookUrl, ExpandedLimit, CancellationToken.None);
    }

    [Theory]
    [InlineData("xl/workbook.xml", "worksheets/Sheet%201.xml", "xl/worksheets/Sheet%201.xml")]
    [InlineData("xl/Book%201/workbook.xml", "worksheets/Plan été.xml", "xl/Book%201/worksheets/Plan été.xml")]
    [InlineData("xl/Book%201/workbook.xml", "../worksheets/Sheet%25.xml", "xl/worksheets/Sheet%25.xml")]
    [InlineData("xl/workbook.xml", "/parts/%c3%a9.xml", "parts/%c3%a9.xml")]
    public void ResolvesInternalPartWithOriginalSpelling(string source, string target, string expected)
    {
        Assert.Equal(expected, ExcelWorkbookPart.ResolvePart(source, target, "Internal", requirePackageTarget: true));
    }

    [Theory]
    [InlineData("worksheets/Sheet%")]
    [InlineData("worksheets/Sheet%2.xml")]
    [InlineData("worksheets/Sheet%GG.xml")]
    [InlineData("worksheets%2fSheet.xml")]
    [InlineData("worksheets%5CSheet.xml")]
    [InlineData("%2e%2E/sheet.xml")]
    [InlineData("worksheets/Sheet%2exml")]
    [InlineData("worksheets/%53heet.xml")]
    [InlineData("worksheets/Sheet%00.xml")]
    [InlineData("worksheets/Sheet%7f.xml")]
    [InlineData("worksheets/Sheet%C2%85.xml")]
    [InlineData("worksheets/Sheet\t1.xml")]
    [InlineData("../../Sheet%201.xml")]
    [InlineData("worksheets//Sheet%201.xml")]
    [InlineData("worksheets/%20/..")]
    [InlineData("//package.invalid/Sheet%201.xml")]
    [InlineData("https://package.invalid/Sheet%201.xml")]
    [InlineData("worksheets/Sheet%201.xml?query")]
    [InlineData("worksheets/Sheet%201.xml#fragment")]
    public void RejectsInvalidInternalPartTarget(string target)
    {
        Assert.Throws<InvalidDataException>(() =>
            ExcelWorkbookPart.ResolvePart("xl/workbook.xml", target, null, requirePackageTarget: true));
    }

    [Fact]
    public void PreservesLegacyPartResolution()
    {
        Assert.Equal("xl/worksheets/Sheet%201.xml", ExcelWorkbookPart.ResolvePart(
            "xl/workbook.xml", "worksheets/%53heet 1.xml", null, requirePackageTarget: false));
    }

    [Fact]
    public async Task AcceptsConventionalOfficeFixtures()
    {
        foreach (var (url, bytes) in new[]
        {
            ("/document.docx", MinimalDocx.Create()),
            (WorkbookUrl, MinimalXlsx.Create()),
            ("/presentation.pptx", MinimalPptx.Create()),
        })
        {
            using var package = new MemoryStream(bytes);
            await OfficePackageValidation.ValidateDocumentAsync(package, url, ExpandedLimit, CancellationToken.None);
        }
    }

    [Theory]
    [InlineData("parts/missing.xml", null)]
    [InlineData(WorkbookPart + "#fragment", null)]
    [InlineData(WorkbookPart, "External")]
    public async Task RejectsMissingMalformedOrExternalWorkbookTarget(string target, string? targetMode)
    {
        using var package = CreateWorkbook(useDefault: true,
            rootRelationships: OfficeDocumentRelationship(target, targetMode: targetMode));
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            OfficePackageValidation.ValidateDocumentAsync(package, WorkbookUrl, ExpandedLimit, CancellationToken.None).AsTask());
    }

    [Fact]
    public async Task RejectsTwoOfficeDocumentRelationshipsToSameWorkbook()
    {
        using var package = CreateWorkbook(rootRelationships:
            OfficeDocumentRelationship(WorkbookPart) + OfficeDocumentRelationship(WorkbookPart, id: "rId2"));
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            OfficePackageValidation.ValidateDocumentAsync(package, WorkbookUrl, ExpandedLimit, CancellationToken.None).AsTask());
    }

    [Theory]
    [InlineData($"""<worksheet xmlns="{SpreadsheetNamespace}"/>""")]
    [InlineData("""<workbook xmlns="urn:other"/>""")]
    public async Task RejectsTargetWithoutSpreadsheetWorkbookRoot(string workbookXml)
    {
        using var package = CreateWorkbook(workbookXml: workbookXml);
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            OfficePackageValidation.ValidateDocumentAsync(package, WorkbookUrl, ExpandedLimit, CancellationToken.None).AsTask());
    }

    [Fact]
    public async Task RejectsWrongWorkbookContentTypeEvenWithMatchingDefault()
    {
        using var package = CreateWorkbook(useDefault: true, overrideContentType: "application/xml");
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            OfficePackageValidation.ValidateDocumentAsync(package, WorkbookUrl, ExpandedLimit, CancellationToken.None).AsTask());
    }

    [Fact]
    public async Task EnforcesExpandedQuotaAcrossRelocatedWorkbookPackage()
    {
        using var package = CreateWorkbook(sheetPadding: 8192);
        package.Position = 0;
        long expandedBytes;
        using (var zip = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true))
            expandedBytes = zip.Entries.Sum(entry => entry.Length);
        Assert.True(package.Length < expandedBytes - 1);

        await OfficePackageValidation.ValidateDocumentAsync(package, WorkbookUrl, expandedBytes, CancellationToken.None);
        var exception = await Assert.ThrowsAsync<StorageQuotaExceededException>(() =>
            OfficePackageValidation.ValidateDocumentAsync(package, WorkbookUrl, expandedBytes - 1, CancellationToken.None).AsTask());
        Assert.Equal("expanded package bytes", exception.Budget);
        Assert.Equal(expandedBytes, exception.Used);
        Assert.Equal(expandedBytes - 1, exception.Limit);
    }

    private static string OfficeDocumentRelationship(string target, string id = "rId1", string? targetMode = null)
    {
        var mode = targetMode is null ? "" : $" TargetMode=\"{targetMode}\"";
        return $"""<Relationship Id="{id}" Type="{OfficeRelationshipsNamespace}/officeDocument" Target="{target}"{mode}/>""";
    }

    private static MemoryStream CreateWorkbook(bool useDefault = false, string? rootRelationships = null,
        string workbookXml = WorkbookXml, string? overrideContentType = null, int sheetPadding = 0,
        string workbookPart = WorkbookPart)
    {
        const string relationshipsNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
        var defaultContentType = useDefault ? WorkbookContentType : "application/xml";
        var workbookOverride = useDefault && overrideContentType is null
            ? ""
            : $"""<Override PartName="/{workbookPart}" ContentType="{overrideContentType ?? WorkbookContentType}"/>""";
        var package = new MemoryStream();
        using (var zip = new ZipArchive(package, ZipArchiveMode.Create, leaveOpen: true))
        {
            WritePart(zip, "[Content_Types].xml", $"""
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="{defaultContentType}"/>
                  {workbookOverride}
                  <Override PartName="/parts/sheet.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                </Types>
                """);
            WritePart(zip, "_rels/.rels", $"""
                <Relationships xmlns="{relationshipsNamespace}">
                  {rootRelationships ?? OfficeDocumentRelationship(workbookPart)}
                </Relationships>
                """);
            WritePart(zip, workbookPart, workbookXml);
            WritePart(zip, $"parts/_rels/{Path.GetFileName(workbookPart)}.rels", $"""
                <Relationships xmlns="{relationshipsNamespace}">
                  <Relationship Id="rId1" Type="{OfficeRelationshipsNamespace}/worksheet" Target="sheet.xml"/>
                </Relationships>
                """);
            WritePart(zip, "parts/sheet.xml", $"""
                <worksheet xmlns="{SpreadsheetNamespace}"><sheetData/>{new string(' ', sheetPadding)}</worksheet>
                """);
        }
        return package;
    }

    private static void WritePart(ZipArchive zip, string path, string xml)
    {
        using var writer = new StreamWriter(zip.CreateEntry(path).Open());
        writer.Write(xml);
    }
}
