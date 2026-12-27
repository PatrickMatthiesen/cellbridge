using System.IO.Compression;
using System.Text;
using System.Text.Json;
using CellBridge.Client;
using CellBridge.Client.Excel;
using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.Mcp.AspNetCore.Tests;

public sealed class McpWorkbookTests
{
    [Fact]
    public async Task OversizedRangeAndSyncAllowRecoveryAtTheReportedRevision()
    {
        await using var host = await McpTestHost.StartAsync();
        var workbook = await host.CreateWorkbookAsync();
        using var http = host.CreateHttp("owner");
        var mcp = new McpHttpSession(http);
        await mcp.InitializeAsync();
        var opened = await OpenAsync(mcp, new { resourceId = workbook.ResourceId });
        var workbookHandle = Handle(opened);
        const uint sheetId = 1;
        var rawValue = new string('x', 32767);
        var edits = Enumerable.Range(1, 8).Select(row =>
            new { address = $"A{row}", value = new { type = "String", rawValue } }).ToArray();
        var write = await SuccessAsync(mcp, "set_cells", new { workbookHandle, sheetId, edits, baseRevision = Revision(opened) });
        AssertWriteStatus(write, "Success");
        var error = await ErrorAsync(mcp, "read_range", new { workbookHandle, sheetId, a1Range = "A1:A8" });
        Assert.Contains("response is too large", error);

        var sync = await SuccessAsync(mcp, "sync_workbook", new { workbookHandle });
        Assert.True(sync.GetProperty("truncated").GetBoolean());
        Assert.InRange(Encoding.UTF8.GetByteCount(sync.GetRawText()), 1, 256 * 1024);
        Assert.Equal(Revision(write), Revision(sync));
        Assert.Equal(7, sync.GetProperty("changes").GetArrayLength());
        var omitted = Assert.Single(sync.GetProperty("omittedChanges").EnumerateArray());
        Assert.Equal(sheetId, omitted.GetProperty("sheetId").GetUInt32());
        Assert.Equal("A8", omitted.GetProperty("address").GetString());
        var read = await ReadAsync(mcp, workbookHandle, sheetId, "A8");
        Assert.Equal(Revision(sync), Revision(read));
        Assert.Equal(rawValue, CellValue(read, "A8"));

        var next = await SetNumberAsync(mcp, workbookHandle, sheetId, "A8", "17", Revision(sync));
        AssertWriteStatus(next, "Success");
        var followUp = await SuccessAsync(mcp, "sync_workbook", new { workbookHandle });
        Assert.False(followUp.GetProperty("truncated").GetBoolean());
        var change = Assert.Single(followUp.GetProperty("changes").EnumerateArray());
        Assert.Equal(rawValue, change.GetProperty("before").GetProperty("rawValue").GetString());
        Assert.Equal("17", change.GetProperty("after").GetProperty("rawValue").GetString());
    }

    [Fact]
    public async Task SingleOversizedChangeAndConflictsPreserveRevisionAndOutcome()
    {
        await using var host = await McpTestHost.StartAsync();
        var workbook = await host.CreateWorkbookAsync();
        using var http = host.CreateHttp("owner");
        var mcp = new McpHttpSession(http);
        await mcp.InitializeAsync();
        var opened = await OpenAsync(mcp, new { resourceId = workbook.ResourceId });
        var workbookHandle = Handle(opened);
        const uint sheetId = 1;
        // Each line separator needs six bytes in escaped JSON. Either value fits alone.
        var first = await SetStringAsync(new string('\u2028', 32767), Revision(opened));
        AssertWriteStatus(first, "Success");
        var baseline = await SuccessAsync(mcp, "sync_workbook", new { workbookHandle });
        Assert.False(baseline.GetProperty("truncated").GetBoolean());
        var current = new string('\u2029', 32767);
        var second = await SetStringAsync(current, Revision(first));
        AssertWriteStatus(second, "Success");
        var sync = await SuccessAsync(mcp, "sync_workbook", new { workbookHandle });
        Assert.True(sync.GetProperty("truncated").GetBoolean());
        Assert.Empty(sync.GetProperty("changes").EnumerateArray());
        Assert.Equal("A1", Assert.Single(sync.GetProperty("omittedChanges").EnumerateArray()).GetProperty("address").GetString());
        Assert.Equal(Revision(second), Revision(sync));

        var stale = Revision(first);
        var set = await SetStringAsync("proposal", stale);
        var clear = await SuccessAsync(mcp, "clear_range", new { workbookHandle, sheetId, a1Range = "A1", baseRevision = stale });
        foreach (var conflict in new[] { set, clear })
        {
            AssertWriteStatus(conflict, "CellConflict");
            Assert.Equal(Revision(second), Revision(conflict));
            Assert.True(conflict.GetProperty("truncated").GetBoolean());
            Assert.Empty(conflict.GetProperty("conflicts").EnumerateArray());
            Assert.Contains("read_range", conflict.GetProperty("detail").GetString());
            Assert.InRange(Encoding.UTF8.GetByteCount(conflict.GetRawText()), 1, 256 * 1024);
        }
        var read = await ReadAsync(mcp, workbookHandle, sheetId, "A1");
        Assert.Equal(current, CellValue(read, "A1"));
        Assert.Equal(Revision(second), Revision(read));

        Task<JsonElement> SetStringAsync(string rawValue, string baseRevision) =>
            SuccessAsync(mcp, "set_cells", new
            {
                workbookHandle, sheetId, baseRevision,
                edits = new[] { new { address = "A1", value = new { type = "String", rawValue } } },
            });
    }

    [Fact]
    public async Task TypedCommandsRejectOversizedJsonBeforeExecutingAndKeepTheHandle()
    {
        await using var host = await McpTestHost.StartAsync();
        var workbook = await host.CreateWorkbookAsync();
        using var http = host.CreateHttp("owner");
        var mcp = new McpHttpSession(http);
        await mcp.InitializeAsync();
        var workbookHandle = Handle(await OpenAsync(mcp, new { resourceId = workbook.ResourceId }));
        const string tool = "execute_excel_command";
        var listed = await SuccessAsync(mcp, tool, new { workbookHandle, command = new { operation = "listSheets" } });
        var version = Version(listed);
        var oversized = new string('x', 256 * 1024);
        Assert.Contains("command is too large", await ErrorAsync(mcp, tool, new
        {
            workbookHandle, command = new { operation = "readRange", sheetId = 1, range = oversized },
        }));
        Assert.Contains("command is too large", await ErrorAsync(mcp, tool, new
        {
            workbookHandle, operationId = "add", command = new { operation = "addSheet", version, sheetName = oversized },
        }));
        var result = await SuccessAsync(mcp, tool, new
        {
            workbookHandle, operationId = "add", command = new { operation = "addSheet", version, sheetName = "Valid" },
        });
        AssertWriteStatus(result, "success");
    }

    [Fact]
    public async Task TypedExcelCommandsOpenAndEditARelocatedWorkbook()
    {
        const string tool = "execute_excel_command";
        const string partDirectory = "office/spreadsheet/";
        await using var host = await McpTestHost.StartAsync();
        var workbook = await host.CreateOfficeDocumentAsync(McpTestHost.WorkbookPath, RelocatedWorkbook(partDirectory));
        using var http = host.CreateHttp("owner");
        var mcp = new McpHttpSession(http);
        await mcp.InitializeAsync();

        var opened = await OpenAsync(mcp, new { resourceId = workbook.ResourceId });
        var workbookHandle = Handle(opened);
        var listed = await SuccessAsync(mcp, tool, new { workbookHandle, command = new { operation = "listSheets" } });
        AssertWriteStatus(listed, "success");
        var sheet = Assert.Single(listed.GetProperty("sheets").EnumerateArray());
        Assert.Equal("Sheet1", sheet.GetProperty("name").GetString());
        var sheetId = sheet.GetProperty("sheetId").GetUInt32();
        var edits = new[] { new { address = "B2", value = new { type = "number", rawValue = "42" } } };

        var written = await SuccessAsync(mcp, tool, new
        {
            workbookHandle, operationId = "edit-relocated",
            command = new
            {
                operation = "setCells", version = Version(listed),
                sheets = new[] { new { sheetId, edits } },
            },
        });
        AssertWriteStatus(written, "success");
        var reopened = await OpenAsync(mcp, new { path = McpTestHost.WorkbookPath });
        Assert.Equal(workbookHandle, Handle(reopened));
        Assert.NotEqual(Revision(opened), Revision(reopened));

        var saved = await http.GetByteArrayAsync(McpTestHost.WorkbookPath);
        using var package = SpreadsheetDocument.Open(new MemoryStream(saved), false);
        Assert.Empty(new OpenXmlValidator().Validate(package));
        var workbookPart = Assert.IsType<WorkbookPart>(package.WorkbookPart);
        Assert.Equal($"/{partDirectory}workbook.xml", workbookPart.Uri.OriginalString);
        var savedWorkbook = Assert.IsType<Workbook>(workbookPart.Workbook);
        var savedSheet = Assert.Single(savedWorkbook.Sheets!.Elements<Sheet>());
        var worksheetPart = Assert.IsType<WorksheetPart>(workbookPart.GetPartById(savedSheet.Id!.Value!));
        var savedWorksheet = Assert.IsType<Worksheet>(worksheetPart.Worksheet);
        var savedCell = Assert.Single(savedWorksheet.Descendants<Cell>());
        Assert.Equal("B2", savedCell.CellReference!.Value);
        Assert.Equal("42", savedCell.CellValue!.Text);
    }

    [Fact]
    public async Task LegacyAndTypedReadsResolveAnEscapedWorksheetTarget()
    {
        const uint sheetId = 1;
        const string address = "A1";
        await using var host = await McpTestHost.StartAsync();
        var workbook = await host.CreateOfficeDocumentAsync(McpTestHost.WorkbookPath, WorkbookWithEscapedWorksheetTarget());
        using var http = host.CreateHttp("owner");
        var mcp = new McpHttpSession(http);
        await mcp.InitializeAsync();

        var workbookHandle = Handle(await OpenAsync(mcp, new { resourceId = workbook.ResourceId }));
        Assert.Equal("42", CellValue(await ReadAsync(mcp, workbookHandle, sheetId, address), address));

        var typed = await SuccessAsync(mcp, "execute_excel_command", new
        {
            workbookHandle, command = new { operation = "readRange", sheetId, range = address },
        });
        AssertWriteStatus(typed, "success");
        Assert.Equal("42", CellValue(typed, address));
    }

    [Fact]
    public async Task OpenWorkbookRejectsAWordPackageWithAnExcelPathAndReclaimsBudget()
    {
        await using var host = await McpTestHost.StartAsync(configure: options =>
            options.MaxTotalSessionBytes = 13 * options.MaxWorkbookBytes);
        var document = await host.CreateOfficeDocumentAsync("/shared/planning.docx", OfficeDocumentTemplates.CreateWordDocument());
        await host.RenameAsync(document.ResourceId, Path.GetFileName(McpTestHost.WorkbookPath));
        using var http = host.CreateHttp("owner");
        var mcp = new McpHttpSession(http);
        await mcp.InitializeAsync();

        await ErrorAsync(mcp, "open_workbook", new { resourceId = document.ResourceId });
        await AssertReleasedAsync(host, document.ResourceId);
        var valid = await host.CreateWorkbookAsync("/shared/valid.xlsx");
        await OpenAsync(mcp, new { resourceId = valid.ResourceId });
    }

    [Fact]
    public async Task TypedExcelCommandsApplyMultiSheetBatchesAtAnExactHandleVersion()
    {
        const string tool = "execute_excel_command";
        await using var host = await McpTestHost.StartAsync(configure: options => options.MaxReadCells = 2);
        var workbook = await host.CreateWorkbookAsync();
        await host.SetPeerAccessAsync(workbook.ResourceId, DocumentAccess.Read);
        using var ownerHttp = host.CreateHttp("owner");
        using var peerHttp = host.CreateHttp("peer");
        var owner = new McpHttpSession(ownerHttp);
        var peer = new McpHttpSession(peerHttp);
        await owner.InitializeAsync();
        await peer.InitializeAsync();
        var opened = await OpenAsync(owner, new { resourceId = workbook.ResourceId });
        var workbookHandle = Handle(opened);
        var peerHandle = Handle(await OpenAsync(peer, new { resourceId = workbook.ResourceId }));
        var listed = await Execute(new { operation = "listSheets" });
        var firstSheet = Assert.Single(listed.GetProperty("sheets").EnumerateArray()).GetProperty("sheetId").GetUInt32();
        var initial = Version(listed);
        Assert.NotEqual(Revision(opened), initial);
        Assert.True(listed.GetProperty("canEdit").GetBoolean());
        var peerList = await SuccessAsync(peer, tool,
            new { workbookHandle = peerHandle, command = new { operation = "listSheets" } });
        Assert.False(peerList.GetProperty("canEdit").GetBoolean());
        Assert.NotEqual(initial, Version(peerList));
        await ErrorAsync(peer, tool, new { workbookHandle, command = new { operation = "listSheets" } });
        await ErrorAsync(peer, tool, new
        {
            workbookHandle = peerHandle, operationId = "denied",
            command = new { operation = "addSheet", version = Version(peerList), sheetName = "Denied" },
        });

        foreach (var (version, operationId) in new[] { (Version(peerList), "foreign"), (Revision(opened), "legacy") })
        {
            AssertWriteStatus(await Execute(new { operation = "addSheet", version, sheetName = "Rejected" }, operationId),
                "baseRevisionUnavailable");
        }

        var added = await Execute(new { operation = "addSheet", version = initial, sheetName = "Forecast" }, "add");
        AssertWriteStatus(added, "success");
        var secondSheet = added.GetProperty("addedSheetId").GetUInt32();
        var baseVersion = Version(added);
        var contentVersion = (await host.ReadControlAsync(workbook.ResourceId)).Head.ContentVersion;
        var rejected = await Execute(new
        {
            operation = "setCells", version = baseVersion, sheets = new[] { Sheet(firstSheet, "A1", "10"), Sheet(secondSheet, "A0", "20") },
        }, "invalid");
        AssertWriteStatus(rejected, "invalidCommand");
        Assert.Equal(contentVersion, (await host.ReadControlAsync(workbook.ResourceId)).Head.ContentVersion);
        Assert.Equal("blank", (await Execute(new { operation = "readRange", sheetId = firstSheet, range = "A1" }))
            .GetProperty("cells")[0].GetProperty("value").GetProperty("type").GetString());

        var batch = new
        {
            operation = "setCells", version = baseVersion, sheets = new[] { Sheet(firstSheet, "A1", "10"), Sheet(secondSheet, "A1", "20") },
        };
        var written = await Execute(batch, "batch");
        AssertWriteStatus(written, "success");
        Assert.Equal(contentVersion + 1, (await host.ReadControlAsync(workbook.ResourceId)).Head.ContentVersion);
        Assert.Equal("10", CellValue(await Execute(new { operation = "readRange", sheetId = firstSheet, range = "A1" }), "A1"));
        Assert.Equal("20", CellValue(await Execute(new { operation = "readRange", sheetId = secondSheet, range = "A1" }), "A1"));

        foreach (var value in new object[] { new { }, new { rawValue = (string?)null } })
        {
            await ErrorAsync(owner, tool, new
            {
                workbookHandle, operationId = "missing-cell-type",
                command = new
                {
                    operation = "setCells", version = Version(written),
                    sheets = new[] { new { sheetId = secondSheet, edits = new[] { new { address = "A1", value } } } },
                },
            });
        }
        using var duplicate = JsonDocument.Parse("""{"operation":"listSheets","operation":"listSheets"}""");
        await ErrorAsync(owner, tool, new { workbookHandle, command = duplicate.RootElement });
        Assert.Equal("20", CellValue(await Execute(new { operation = "readRange", sheetId = secondSheet, range = "A1" }), "A1"));
        Assert.Equal(contentVersion + 1, (await host.ReadControlAsync(workbook.ResourceId)).Head.ContentVersion);

        AssertWriteStatus(await Execute(new { operation = "readRange", sheetId = firstSheet, range = "A1:C1" }),
            "invalidCommand");
        var stale = await Execute(new { operation = "clearRange", version = baseVersion, sheetId = secondSheet, range = "A1" }, "stale");
        AssertWriteStatus(stale, "conflict");
        var cleared = await Execute(new { operation = "clearRange", version = Version(written), sheetId = secondSheet, range = "A1" }, "clear");
        AssertWriteStatus(cleared, "success");
        Assert.True(JsonElement.DeepEquals(written, await Execute(batch, "batch")));
        Assert.Equal(contentVersion + 2, (await host.ReadControlAsync(workbook.ResourceId)).Head.ContentVersion);
        Assert.Equal("blank", (await Execute(new { operation = "readRange", sheetId = secondSheet, range = "A1" }))
            .GetProperty("cells")[0].GetProperty("value").GetProperty("type").GetString());

        await host.SetPeerAccessAsync(workbook.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        var peerRevision = Revision(await SuccessAsync(peer, "sync_workbook", new { workbookHandle = peerHandle }));
        AssertWriteStatus(await SetNumberAsync(peer, peerHandle, firstSheet, "A2", "30", peerRevision), "Success");
        var externallyStale = await Execute(new
        {
            operation = "setCells", version = Version(cleared), sheets = new[] { Sheet(secondSheet, "A1", "40") },
        }, "external-change");
        AssertWriteStatus(externallyStale, "conflict");
        Assert.Equal(contentVersion + 3, (await host.ReadControlAsync(workbook.ResourceId)).Head.ContentVersion);

        Task<JsonElement> Execute(object command, string? operationId = null) =>
            SuccessAsync(owner, tool, new { workbookHandle, command, operationId });

        static object Sheet(uint sheetId, string address, string rawValue) =>
            new { sheetId, edits = new[] { new { address, value = new { type = "number", rawValue } } } };
    }

    [Fact]
    public async Task RecentBaseRevisionSurvivesRevisionTokenEviction()
    {
        await using var host = await McpTestHost.StartAsync();
        var document = await host.CreateWorkbookAsync();
        using var http = host.CreateHttp("owner");
        var mcp = new McpHttpSession(http);
        await mcp.InitializeAsync();
        var opened = await OpenAsync(mcp, new { resourceId = document.ResourceId });
        var workbookHandle = Handle(opened);
        var sheets = await SuccessAsync(mcp, "list_sheets", new { workbookHandle });
        var sheetId = Assert.Single(sheets.GetProperty("sheets").EnumerateArray()).GetProperty("sheetId").GetUInt32();
        var revision = Revision(opened);
        var previous = revision;
        for (int row = 1; row <= 34; row++)
        {
            var written = await SetNumberAsync(mcp, workbookHandle, sheetId, $"A{row}", "1", revision);
            AssertWriteStatus(written, "Success");
            previous = revision;
            revision = Revision(written);
        }

        var result = await SetNumberAsync(mcp, workbookHandle, sheetId, "B1", "2", previous);
        AssertWriteStatus(result, "Success");
    }

    [Fact]
    public async Task StreamableHttpCanEditAndCloseAWorkbook()
    {
        await using var host = await McpTestHost.StartAsync(configure: options => options.MaxReadCells = 2);
        var document = await host.CreateWorkbookAsync();
        using var http = host.CreateHttp("owner");
        var mcp = new McpHttpSession(http);
        await mcp.InitializeAsync();

        using var listing = await mcp.SendAsync("tools/list");
        var tools = McpHttpSession.AssertResult(await McpHttpSession.ReadMessageAsync(listing))
            .GetProperty("tools").EnumerateArray().ToDictionary(tool => tool.GetProperty("name").GetString()!);
        Assert.All(new[] { "open_workbook", "list_sheets", "read_range", "set_cells", "clear_range",
            "add_sheet", "sync_workbook", "get_editors", "close_workbook" }, name => Assert.Contains(name, tools));
        Assert.True(tools["read_range"].GetProperty("annotations").GetProperty("readOnlyHint").GetBoolean());
        Assert.True(tools["clear_range"].GetProperty("annotations").GetProperty("destructiveHint").GetBoolean());

        var workbook = await OpenAsync(mcp, new { resourceId = document.ResourceId });
        Assert.Equal(document.ResourceId, workbook.GetProperty("resourceId").GetGuid());
        var workbookHandle = Handle(workbook);
        Assert.Equal(workbookHandle, Handle(await OpenAsync(mcp, new { path = McpTestHost.WorkbookPath })));
        var sheets = await SuccessAsync(mcp, "list_sheets", new { workbookHandle });
        var sheetId = Assert.Single(sheets.GetProperty("sheets").EnumerateArray()).GetProperty("sheetId").GetUInt32();
        var initial = await ReadAsync(mcp, workbookHandle, sheetId, "A1:B1");
        Assert.Equal(Revision(workbook), Revision(initial));
        AssertBlank(initial, "A1");
        await ErrorAsync(mcp, "read_range", new { workbookHandle, sheetId, a1Range = "A1:C1" });

        var editors = await SuccessAsync(mcp, "get_editors", new { workbookHandle });
        Assert.Equal(McpTestHost.Owner.Identity.Login,
            Assert.Single(editors.GetProperty("editors").EnumerateArray()).GetProperty("loginName").GetString());
        var control = await host.ReadControlAsync(document.ResourceId);
        Assert.False(Assert.Single(control.Editors).AsEditor);
        Assert.Empty(control.Coordination.SchemaOwners);

        var write = await SetNumberAsync(mcp, workbookHandle, sheetId, "A1", "12", Revision(initial));
        AssertWriteStatus(write, "Success");
        Assert.Equal("12", CellValue(await ReadAsync(mcp, workbookHandle, sheetId, "A1"), "A1"));
        Assert.Equal(McpTestHost.Owner.Identity.Subject,
            Assert.Single((await host.ReadControlAsync(document.ResourceId)).Coordination.SchemaOwners).OwnerSubject);
        var failedPrecondition = await SuccessAsync(mcp, "set_cells", new
        {
            workbookHandle, sheetId, baseRevision = Revision(write),
            edits = new[] { new { address = "A1", value = new { type = "Number", rawValue = "34" } } },
            expected = new { A1 = new { type = "Number", rawValue = "56" } },
        });
        AssertWriteStatus(failedPrecondition, "CellConflict");
        Assert.Equal(Revision(write), Revision(failedPrecondition));

        var clear = await SuccessAsync(mcp, "clear_range", new
        {
            workbookHandle, sheetId, a1Range = "A1", baseRevision = Revision(write),
        });
        AssertWriteStatus(clear, "Success");
        AssertBlank(await ReadAsync(mcp, workbookHandle, sheetId, "A1"), "A1");

        var addArguments = new { workbookHandle, sheetName = "Forecast", operationId = "forecast-2027" };
        var added = await SuccessAsync(mcp, "add_sheet", addArguments);
        AssertWriteStatus(added, "Success");
        var addedAgain = await SuccessAsync(mcp, "add_sheet", addArguments);
        Assert.Equal(Revision(added), Revision(addedAgain));
        await ErrorAsync(mcp, "add_sheet", new { workbookHandle, sheetName = "Other", addArguments.operationId });
        var latest = await SuccessAsync(mcp, "sync_workbook", new { workbookHandle });
        Assert.Equal(Revision(added), Revision(latest));

        var latestSheets = await SuccessAsync(mcp, "list_sheets", new { workbookHandle });
        var forecast = Assert.Single(latestSheets.GetProperty("sheets").EnumerateArray(),
            sheet => sheet.GetProperty("name").GetString() == "Forecast");
        Assert.Equal(added.GetProperty("addedSheetId").GetUInt32(), forecast.GetProperty("sheetId").GetUInt32());

        Assert.True((await SuccessAsync(mcp, "close_workbook", new { workbookHandle })).GetProperty("closed").GetBoolean());
        await ErrorAsync(mcp, "list_sheets", new { workbookHandle });
        await AssertReleasedAsync(host, document.ResourceId);
        await mcp.EndAsync();
    }

    [Fact]
    public async Task HttpPeerMergesDisjointEditsAndMcpReportsOverlappingCells()
    {
        await using var host = await McpTestHost.StartAsync();
        var document = await host.CreateWorkbookAsync();
        await host.SetPeerAccessAsync(document.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        using var ownerHttp = host.CreateHttp("owner");
        using var peerHttp = host.CreateHttp("peer");
        var mcp = new McpHttpSession(ownerHttp);
        await mcp.InitializeAsync();
        var opened = await OpenAsync(mcp, new { path = McpTestHost.WorkbookPath });
        Assert.Equal(document.ResourceId, opened.GetProperty("resourceId").GetGuid());
        var workbookHandle = Handle(opened);
        var baseRevision = Revision(opened);

        await using var peer = await CellBridgeDocumentSession.OpenAsync(host.CreateTransport(peerHttp), host.WorkbookUrl,
            new CellBridgeDocumentSessionOptions { Mode = CellBridgeDocumentSessionMode.EagerWriter, EnableRealTime = false });
        var workbook = new ExcelWorkbookSession(peer);
        var sheetId = Assert.Single(workbook.ListSheets()).SheetId;
        var peerBaseRevision = peer.GetSnapshot().Revision;

        var agentEdit = SetNumberAsync(mcp, workbookHandle, sheetId, "A1", "10", baseRevision);
        var peerEdit = workbook.SetCellsAsync(sheetId, [new("B1", ExcelCellValue.Number(20))], peerBaseRevision);
        await Task.WhenAll(agentEdit, peerEdit);
        AssertWriteStatus(await agentEdit, "Success");
        Assert.Equal(ExcelWriteStatus.Success, (await peerEdit).Status);
        var presence = await host.ReadControlAsync(document.ResourceId);
        Assert.Equal(new[] { McpTestHost.Owner.Identity.Subject, McpTestHost.Peer.Identity.Subject },
            presence.Coordination.SchemaOwners.Select(lease => lease.OwnerSubject).Order(StringComparer.Ordinal));

        var sync = await SuccessAsync(mcp, "sync_workbook", new { workbookHandle });
        var sharedRevision = Revision(sync);
        var change = Assert.Single(sync.GetProperty("changes").EnumerateArray(),
            entry => entry.GetProperty("address").GetString() == "B1");
        Assert.Equal("20", change.GetProperty("after").GetProperty("rawValue").GetString());
        var peerSharedRevision = await workbook.SyncAsync();
        var merged = await ReadAsync(mcp, workbookHandle, sheetId, "A1:B1");
        Assert.Equal("10", CellValue(merged, "A1"));
        Assert.Equal("20", CellValue(merged, "B1"));

        var first = await workbook.SetCellsAsync(sheetId, [new("A1", ExcelCellValue.Number(30))], peerSharedRevision);
        Assert.Equal(ExcelWriteStatus.Success, first.Status);
        var conflict = await SetNumberAsync(mcp, workbookHandle, sheetId, "A1", "40", sharedRevision);
        AssertWriteStatus(conflict, "CellConflict");
        Assert.NotEqual(sharedRevision, Revision(conflict));
        var cell = Assert.Single(conflict.GetProperty("conflicts").EnumerateArray());
        Assert.Equal("A1", cell.GetProperty("address").GetString());
        Assert.Equal("10", cell.GetProperty("base").GetProperty("rawValue").GetString());
        Assert.Equal("30", cell.GetProperty("remote").GetProperty("rawValue").GetString());
        Assert.Equal("40", cell.GetProperty("local").GetProperty("rawValue").GetString());

        var saved = await ownerHttp.GetByteArrayAsync(McpTestHost.WorkbookPath);
        using var package = SpreadsheetDocument.Open(new MemoryStream(saved), false);
        Assert.Empty(new OpenXmlValidator().Validate(package));
        Assert.Equal(new[] { "30", "20" }, ExcelWorkbook.ReadRange(saved, sheetId, "A1:B1")
            .Select(entry => entry.Value.RawValue));
    }

    private static byte[] RelocatedWorkbook(string partDirectory)
    {
        using var original = new ZipArchive(new MemoryStream(OfficeDocumentTemplates.CreateExcelWorkbook()));
        using var output = new MemoryStream();
        using (var relocated = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var entry in original.Entries)
            {
                var name = entry.FullName.Replace("xl/", partDirectory, StringComparison.Ordinal);
                using var input = entry.Open();
                using var target = relocated.CreateEntry(name).Open();
                if (name is "_rels/.rels" or "[Content_Types].xml")
                {
                    using var reader = new StreamReader(input);
                    using var writer = new StreamWriter(target);
                    writer.Write(reader.ReadToEnd().Replace("xl/", partDirectory, StringComparison.Ordinal));
                }
                else
                {
                    input.CopyTo(target);
                }
            }
        }
        return output.ToArray();
    }

    private static byte[] WorkbookWithEscapedWorksheetTarget()
    {
        const string originalTarget = "worksheets/sheet1.xml";
        const string escapedTarget = "worksheets/Sheet%201.xml";
        const string worksheet = "xl/" + originalTarget;
        using var original = new ZipArchive(new MemoryStream(OfficeDocumentTemplates.CreateExcelWorkbook()));
        using var output = new MemoryStream();
        using (var workbook = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var entry in original.Entries)
            {
                var name = entry.FullName;
                using var input = entry.Open();
                using var target = workbook.CreateEntry(name == worksheet ? "xl/" + escapedTarget : name).Open();
                if (name is worksheet or "[Content_Types].xml" or "xl/_rels/workbook.xml.rels")
                {
                    using var reader = new StreamReader(input);
                    using var writer = new StreamWriter(target);
                    var xml = reader.ReadToEnd();
                    writer.Write(name == worksheet
                        ? xml.Replace("<sheetData/>", """<sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData>""", StringComparison.Ordinal)
                        : xml.Replace(originalTarget, escapedTarget, StringComparison.Ordinal));
                }
                else
                {
                    input.CopyTo(target);
                }
            }
        }
        return output.ToArray();
    }

    internal static Task<JsonElement> OpenAsync(McpHttpSession mcp, object arguments) =>
        SuccessAsync(mcp, "open_workbook", arguments);

    internal static string Handle(JsonElement opened) =>
        Assert.IsType<string>(opened.GetProperty("workbookHandle").GetString());

    internal static string Revision(JsonElement result) =>
        Assert.IsType<string>(result.GetProperty("revision").GetString());

    internal static string Version(JsonElement result) =>
        Assert.IsType<string>(result.GetProperty("version").GetString());

    internal static Task<JsonElement> ReadAsync(McpHttpSession mcp, string workbookHandle, uint sheetId, string a1Range) =>
        SuccessAsync(mcp, "read_range", new { workbookHandle, sheetId, a1Range });

    internal static object SetNumberArguments(string workbookHandle, uint sheetId, string address, string value, string baseRevision) =>
        new { workbookHandle, sheetId, baseRevision, edits = new[] { new { address, value = new { type = "Number", rawValue = value } } } };

    internal static Task<JsonElement> SetNumberAsync(McpHttpSession mcp, string workbookHandle, uint sheetId,
        string address, string value, string baseRevision) =>
        SuccessAsync(mcp, "set_cells", SetNumberArguments(workbookHandle, sheetId, address, value, baseRevision));

    internal static void AssertWriteStatus(JsonElement result, string status) =>
        Assert.Equal(status, result.GetProperty("status").GetString(), ignoreCase: true);

    internal static string? CellValue(JsonElement result, string address) =>
        FindValue(result, address).GetProperty("rawValue").GetString();

    private static void AssertBlank(JsonElement result, string address)
    {
        var value = FindValue(result, address);
        Assert.Equal("Blank", value.GetProperty("type").GetString());
        Assert.True(!value.TryGetProperty("rawValue", out var raw) || raw.ValueKind == JsonValueKind.Null);
    }

    private static JsonElement FindValue(JsonElement result, string address) =>
        Assert.Single(result.GetProperty("cells").EnumerateArray(), cell => cell.GetProperty("address").GetString() == address)
            .GetProperty("value");

    internal static async Task<JsonElement> SuccessAsync(McpHttpSession mcp, string tool, object arguments)
    {
        var result = await mcp.CallAsync(tool, arguments);
        Assert.False(result.TryGetProperty("isError", out var isError) && isError.GetBoolean(), result.ToString());
        return result.GetProperty("structuredContent");
    }

    internal static async Task<string> ErrorAsync(McpHttpSession mcp, string tool, object arguments)
    {
        var result = await mcp.CallAsync(tool, arguments);
        Assert.True(result.TryGetProperty("isError", out var isError) && isError.GetBoolean(), result.ToString());
        return Assert.IsType<string>(Assert.Single(result.GetProperty("content").EnumerateArray()).GetProperty("text").GetString());
    }

    internal static async Task AssertReleasedAsync(McpTestHost host, Guid resourceId)
    {
        var control = await host.ReadControlAsync(resourceId);
        Assert.Empty(control.Editors);
        Assert.Empty(control.Coordination.SchemaOwners);
    }
}
