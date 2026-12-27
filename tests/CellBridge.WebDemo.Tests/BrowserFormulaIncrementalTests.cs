using System.Security.Cryptography;
using CellBridge.AspNetCore;
using CellBridge.Client;
using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserFormulaIncrementalTests : IDisposable
{
    private readonly BrowserFormula.CalculationCache _cache = new();

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReadPrimesTransitivePreviewAndTheSameSaveReusesItsResults(bool saveDimensions)
    {
        using var workbook = CreateWorkbook();
        using var evaluations = new Evaluations();
        Assert.Equal(7, Results(BrowserWorkbook.Read(workbook, cache: _cache)).Length);
        Assert.Equal(7, evaluations.Take().Length);
        Read(workbook);
        Assert.Empty(evaluations.Take());

        BrowserChange[] changes = [new("Inputs", "A1", "3")];
        var preview = Preview(workbook, changes);
        Assert.Equal(["2:A1", "2:B1", "2:C1"], evaluations.Take());
        Assert.Contains(("Results", "A1", "3", "number"), preview);
        Assert.Contains(("Results", "B1", "6", "number"), preview);
        Assert.Contains(("Results", "C1", "10", "number"), preview);
        Assert.Contains(("Results", "D1", "7", "number"), preview);
        Assert.Contains(("Results", "E1", "label11", "text"), preview);
        Assert.Contains(("Results", "F1", "TRUE", "boolean"), preview);
        Assert.Contains(("Results", "G1", "#DIV/0!", "error"), preview);
        Assert.Equal(preview, Preview(workbook, changes));
        Assert.Empty(evaluations.Take());

        workbook.Position = 0;
        using var saved = saveDimensions
            ? BrowserWorkbook.Apply(workbook, changes, [new("Results", true, 1, 22)], _cache)
            : BrowserWorkbook.Apply(workbook, changes, _cache);
        Assert.Equal(preview, Read(saved));
        Assert.Empty(evaluations.Take());

        workbook.Position = 0;
        Assert.Equal(preview, Results(BrowserWorkbook.Preview(workbook, changes, calculatedOnly: true)));
        Assert.Equal(7, evaluations.Take().Length);
    }

    [Fact]
    public void UpdatesConditionalAndIndexedDependenciesAfterChangingTheActiveInputs()
    {
        using var workbook = CreateWorkbook();
        using var evaluations = new Evaluations();
        Read(workbook);
        evaluations.Take();

        BrowserChange[] changeBranch = [new("Inputs", "B1", "0"), new("Inputs", "D2", "3"), new("Inputs", "A3", "13")];
        var changed = Preview(workbook, changeBranch);
        Assert.Equal(["2:A1", "2:B1", "2:C1", "2:D1"], evaluations.Take());
        Assert.Contains(("Results", "A1", "7", "number"), changed);
        Assert.Contains(("Results", "C1", "22", "number"), changed);
        Assert.Contains(("Results", "D1", "13", "number"), changed);

        workbook.Position = 0;
        using var saved = BrowserWorkbook.Apply(workbook, changeBranch, _cache);
        var unchangedBranches = Preview(saved, [new("Inputs", "A1", "4")]);
        Assert.Equal(["2:C1"], evaluations.Take());
        Assert.Contains(("Results", "C1", "24", "number"), unchangedBranches);
        Assert.Contains(("Results", "A1", "7", "number"), unchangedBranches);

        BrowserChange[] changeFormula = [new("Results", "A1", "=Inputs!D1", Formula: true)];
        Assert.Contains(("Results", "B1", "22", "number"), Preview(saved, changeFormula));
        Assert.Equal(["2:A1", "2:B1"], evaluations.Take());
        saved.Position = 0;
        using var replaced = BrowserWorkbook.Apply(saved, changeFormula, _cache);
        var newDependency = Preview(replaced, [new("Inputs", "D1", "8")]);
        Assert.Equal(["2:A1", "2:B1", "2:E1", "2:F1"], evaluations.Take());
        Assert.Contains(("Results", "B1", "16", "number"), newDependency);
        Assert.Contains(("Results", "F1", "FALSE", "boolean"), newDependency);
    }

    [Fact]
    public async Task IsolatesDifferentPackagesConcurrentPreviewsAndInvalidFormulas()
    {
        using var workbook = CreateWorkbook();
        using var unrelated = CreateWorkbook(input: "97");
        using var evaluations = new Evaluations();
        var original = Read(workbook);
        Assert.Contains(("Results", "B1", "194", "number"), Read(unrelated));
        Assert.Equal(14, evaluations.Take().Length);
        var bytes = workbook.ToArray();

        var preview = await Task.WhenAll(RunPreview("4"), RunPreview("9"));
        Assert.Contains(("Results", "B1", "8", "number"), preview[0]);
        Assert.Contains(("Results", "B1", "18", "number"), preview[1]);
        Assert.Equal(["2:A1", "2:A1", "2:B1", "2:B1", "2:C1", "2:C1"], evaluations.Take());

        workbook.Position = 0;
        var invalid = BrowserWorkbook.Preview(workbook, [new("Results", "A1", "=SUM(", Formula: true)],
            calculatedOnly: true, isolateInvalidFormulas: true, cache: _cache);
        Assert.Equal(["A1"], invalid.Single(sheet => sheet.Name == "Results").InvalidFormulas ?? []);
        Assert.Contains(("Results", "B1", "#VALUE!", "error"), Results(invalid));
        evaluations.Take();
        Assert.Equal(original, Read(workbook));
        Assert.Empty(evaluations.Take());

        Task<(string Sheet, string Address, string Value, string? Type)[]> RunPreview(string value) =>
            Task.Run(() =>
            {
                using var input = new MemoryStream(bytes, writable: false);
                return Preview(input, [new("Inputs", "A1", value)]);
            });
    }

    [Fact]
    public void VolatileAndCircularFormulasUseTheEvaluatorAgain()
    {
        using var workbook = CreateWorkbook(includeFallbacks: true);
        using var evaluations = new Evaluations();
        var original = Read(workbook);
        Assert.Equal(10, evaluations.Take().Length);

        Assert.Equal(original, Read(workbook));
        Assert.Equal(["2:H1", "2:I1", "2:J1"], evaluations.Take());
    }

    [Fact]
    public void RechecksDepthWhenAnEditAddsACachedDependency()
    {
        using var workbook = CreateWorkbook(chainLength: 35);
        using var evaluations = new Evaluations();
        Assert.Equal(42, Read(workbook).Length);
        Assert.Equal(42, evaluations.Take().Length);
        Read(workbook);
        Assert.Empty(evaluations.Take());

        var formula = "=" + string.Concat(Enumerable.Repeat("ABS(", 30)) + "A2" + new string(')', 30);
        BrowserChange[] changes = [new("Results", "A1", formula, Formula: true)];
        var warm = Preview(workbook, changes);
        workbook.Position = 0;
        Assert.Equal(Results(BrowserWorkbook.Preview(workbook, changes, calculatedOnly: true)), warm);
        Assert.DoesNotContain(warm, cell => cell.Address == "A1");
    }

    [Fact]
    public async Task ChunkedSaveCachesTheProjectedCalculationsUnderThePublishedTreeDigest()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        var actor = new CellBridgeActor(new("owner", "owner", "owner"), CanCreate: true);
        using var workbook = CreateWorkbook();
        var head = Assert.IsType<DocumentHead>(await fixture.Service.CreateAsync("/shared/Formula.xlsx", workbook.ToArray(), actor));
        await using var input = await fixture.Service.Provider.Packages.OpenReadAsync(head.Package);
        using var evaluations = new Evaluations();
        Read(input);
        Assert.Equal(7, evaluations.Take().Length);
        BrowserChange[] changes = [new("Inputs", "A1", "3")];
        Preview(input, changes);
        Assert.Equal(["2:A1", "2:B1", "2:C1"], evaluations.Take());
        input.Position = 0;
        using var output = BrowserWorkbook.Apply(input, changes, _cache);
        var edit = Assert.IsType<CompositePackageStream>(output);
        Assert.Equal(7, _cache.Find(DocumentSessionGraph.ComputeEditDigest(edit))?.Entries.Count);
        Assert.Contains(("Results", "B1", "6", "number"), Read(output));
        Assert.Empty(evaluations.Take());
    }

    [Fact]
    public async Task HostedProjectionPrimesOnlyItsOwnCacheAndDisposalClearsIt()
    {
        var first = await BrowserEditorFixture.StartAsync();
        await using var second = await BrowserEditorFixture.StartAsync();
        var secondCache = second.Services.GetRequiredService<BrowserFormula.CalculationCache>();
        using var workbook = CreateWorkbook();
        var bytes = workbook.ToArray();
        var key = Convert.ToHexString(SHA256.HashData(bytes));
        BrowserFormula.CalculationCache firstCache;
        string hostedKey;
        await using (first)
        {
            firstCache = first.Services.GetRequiredService<BrowserFormula.CalculationCache>();
            var actor = new CellBridgeActor(new("owner", "owner", "owner"), CanCreate: true);
            var head = Assert.IsType<DocumentHead>(await first.Service.CreateAsync("/shared/Formula.xlsx", bytes, actor));
            using var client = await first.SignInAsync("owner");
            using var response = await client.GetAsync($"/api/workbooks/{head.ResourceId:D}");
            response.EnsureSuccessStatusCode();

            hostedKey = head.Package.PackageDigest;
            Assert.Equal(7, firstCache.Find(hostedKey)?.Entries.Count);
            Assert.Null(secondCache.Find(hostedKey));
        }
        Assert.Null(firstCache.Find(hostedKey));

        using var evaluations = new Evaluations();
        workbook.Position = 0;
        Assert.Equal(7, Results(BrowserWorkbook.Read(workbook, cache: secondCache)).Length);
        Assert.Equal(7, evaluations.Take().Length);
        Assert.Equal(7, secondCache.Find(key)?.Entries.Count);
    }

    public void Dispose() => _cache.Dispose();

    private (string Sheet, string Address, string Value, string? Type)[] Read(Stream workbook)
    {
        workbook.Position = 0;
        return Results(BrowserWorkbook.Read(workbook, cache: _cache));
    }

    private (string Sheet, string Address, string Value, string? Type)[] Preview(Stream workbook, BrowserChange[] edits)
    {
        workbook.Position = 0;
        return Results(BrowserWorkbook.Preview(workbook, edits, calculatedOnly: true, cache: _cache));
    }

    private static (string Sheet, string Address, string Value, string? Type)[] Results(BrowserSheet[] sheets) =>
        sheets.SelectMany(sheet => sheet.Cells.Where(cell => cell.Calculated)
            .Select(cell => (sheet.Name, cell.Address, cell.Value, cell.ResultType))).ToArray();

    private static MemoryStream CreateWorkbook(string input = "2", bool includeFallbacks = false, int chainLength = 0)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var book = document.AddWorkbookPart();
            var inputs = book.AddNewPart<WorksheetPart>();
            inputs.Worksheet = new Worksheet(new SheetData(
                new Row(Number("A1", input), Number("B1", "5"), Number("D1", "11")) { RowIndex = 1U },
                new Row(Number("A2", "7"), Number("D2", "2")) { RowIndex = 2U }));
            var results = book.AddNewPart<WorksheetPart>();
            var row = new Row(Formula("A1", "IF(Inputs!B1>0,Inputs!A1,Inputs!A2)"), Formula("B1", "A1*2"),
                Formula("C1", "SUM(Measured)"), Formula("D1", "INDEX(Inputs!A1:A3,Inputs!D2)"),
                Formula("E1", "\"label\"&Inputs!D1"), Formula("F1", "E1=\"label11\""), Formula("G1", "1/0")) { RowIndex = 1U };
            if (includeFallbacks)
            {
                var volatileFormula = Formula("H1", "Inputs!A1+1");
                volatileFormula.CellFormula!.CalculateCell = true;
                row.Append(volatileFormula, Formula("I1", "H1*2"), Formula("J1", "J1+1"), Formula("K1", "NOW()"));
            }
            var data = new SheetData(row);
            for (var index = 2; index < chainLength + 2; index++)
                data.Append(new Row(Formula($"A{index}", index == chainLength + 1 ? "1" : $"A{index + 1}+1"))
                    { RowIndex = (uint)index });
            results.Worksheet = new Worksheet(data);
            book.Workbook = new Workbook(new WorkbookProperties { CodeName = "W" + Guid.NewGuid().ToString("N")[..16] }, new Sheets(
                new Sheet { Id = book.GetIdOfPart(inputs), SheetId = 1U, Name = "Inputs" },
                new Sheet { Id = book.GetIdOfPart(results), SheetId = 2U, Name = "Results" }),
                new DefinedNames(new DefinedName("Inputs!$A$1:$A$3") { Name = "Measured" }));
        }
        stream.Position = 0;
        return stream;
    }

    private static Cell Number(string address, string value) =>
        new() { CellReference = address, CellValue = new CellValue(value) };

    private static Cell Formula(string address, string formula) =>
        new() { CellReference = address, CellFormula = new CellFormula(formula) };

    private sealed class Evaluations : IDisposable
    {
        private readonly System.Collections.Concurrent.ConcurrentQueue<string> _cells = new();

        internal Evaluations() => BrowserFormula.FormulaEvaluated.Value = (sheet, address) => _cells.Enqueue($"{sheet}:{address}");

        internal string[] Take()
        {
            var ordered = _cells.Order(StringComparer.Ordinal).ToArray();
            _cells.Clear();
            return ordered;
        }

        public void Dispose() => BrowserFormula.FormulaEvaluated.Value = null;
    }
}
