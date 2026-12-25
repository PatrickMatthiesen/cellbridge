using System.Globalization;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Microsoft.Playwright;
using S = DocumentFormat.OpenXml.Spreadsheet;
using static Microsoft.Playwright.Assertions;

namespace CellBridge.Editor.BrowserTests;

internal static partial class Scenarios
{
    private const string ExcelFarValue = "Beyond AZ500";
    private const string ExcelTableName = "BrowserRevenue";
    private const string ExcelTableRange = "B2:C4";
    private const string ExcelTableStyle = "TableStyleMedium4";
    private const string ExcelChartTitle = "Revenue by region";
    private const string ExcelChartRange = "F3:H7";
    private const string ExcelRuleRange = "C3:C4";

    internal static async Task ExcelAsync(IPage page)
    {
        var address = page.Locator("#address");
        var valueBar = page.Locator("#value");
        var save = page.Locator("#save");
        var dialog = page.Locator("#structure-dialog");
        var tableCreated = false;

        await SetCellAsync("BA501", ExcelFarValue);
        await Expect(page.Locator("#cell-BA501")).ToHaveTextAsync(ExcelFarValue);
        await SelectAsync("A1");
        var rowColumnPanel = await OpenToolPanelAsync(page, page.Locator("#structure"));
        await SaveAsync(page, () => rowColumnPanel.Locator("button[data-structure-command='insertRow']").ClickAsync());
        await Expect(dialog).ToBeHiddenAsync();
        await Expect(rowColumnPanel).ToBeHiddenAsync();
        await Expect(page.Locator("#grid")).ToBeFocusedAsync();
        await CheckFarCellAsync("BA502", "BA501");
        await SaveStructureHistoryAsync(page, "#undo");
        await CheckFarCellAsync("BA501", "BA502");
        await SaveStructureHistoryAsync(page, "#redo");
        await CheckFarCellAsync("BA502", "BA501");

        await SelectAsync("A1");
        var columnA = page.GetByRole(AriaRole.Button, new() { Name = "Column A actions", Exact = true });
        await SaveAsync(page, () => ChooseMenuActionAsync(page, columnA, "Insert column"));
        await Expect(dialog).ToBeHiddenAsync();

        rowColumnPanel = await OpenToolPanelAsync(page, page.Locator("#structure"));
        await SaveAsync(page, () => rowColumnPanel.Locator("button[data-structure-command='deleteRow']").ClickAsync());
        await Expect(dialog).ToBeHiddenAsync();
        await Expect(page.Locator("#grid")).ToBeFocusedAsync();
        await CheckFarCellAsync("BB501", "BB502");
        await SaveStructureHistoryAsync(page, "#undo");
        await CheckFarCellAsync("BB502", "BB501");

        await ApplyAsync("B2", "rowHeight", fields => fields.Locator("#structure-size").FillAsync("36"));
        await ApplyAsync("B2", "columnWidth", fields => fields.Locator("#structure-size").FillAsync("28"));

        await SelectAsync("F2:G2");
        await SaveAsync(page, () => Toolstrip(page).Locator("button[data-structure-command='merge']").ClickAsync());
        await Expect(dialog).ToBeHiddenAsync();
        var mergedCell = page.Locator("#cell-F2");
        await Expect(mergedCell).ToHaveAttributeAsync("aria-colspan", "2");
        await mergedCell.ClickAsync(new() { Button = MouseButton.Right });
        var unmerge = page.GetByRole(AriaRole.Menuitem, new() { Name = "Unmerge cells", Exact = true });
        await SaveAsync(page, () => unmerge.ClickAsync());
        await Expect(dialog).ToBeHiddenAsync();
        await Expect(page.Locator("#cell-G2")).ToBeVisibleAsync();

        await SetCellAsync("B2", "Region");
        await SetCellAsync("C2", "Amount");
        await SetCellAsync("B3", "South");
        await SetCellAsync("C3", "42");
        await SetCellAsync("B4", "North");
        await SetCellAsync("C4", "12");

        await SelectAsync("B3:B4");
        var rangeMenu = page.GetByRole(AriaRole.Menu, new() { Name = "Worksheet actions for B3:B4", Exact = true });
        await page.Locator("#cell-B4").ClickAsync(new() { Button = MouseButton.Right });
        await Expect(rangeMenu.GetByRole(AriaRole.Menuitem, new() { Name = "Clear contents", Exact = true })).ToBeEnabledAsync();
        await page.Keyboard.PressAsync("Escape");
        await Expect(rangeMenu).ToBeHiddenAsync();
        await Expect(page.Locator("#grid")).ToBeFocusedAsync();
        await Expect(address).ToHaveValueAsync("B3:B4");

        await CheckToolstripFocusAsync(page);
        await Expect(address).ToHaveValueAsync("B3:B4");
        var sort = page.Locator("#sort-ascending");
        var sortDialog = page.GetByRole(AriaRole.Dialog, new() { Name = "Sort ascending", Exact = true });
        await sort.ClickAsync();
        await Expect(sortDialog.GetByRole(AriaRole.Radio, new() { Name = "Expand selection to B3:C4" })).ToBeCheckedAsync();
        await sortDialog.GetByRole(AriaRole.Radio, new() { Name = "Sort only B3:B4" }).CheckAsync();
        await sortDialog.GetByRole(AriaRole.Button, new() { Name = "Cancel", Exact = true }).ClickAsync();
        await Expect(sortDialog).ToBeHiddenAsync();
        await ExpectPairsAsync("South", "42", "North", "12");

        await Expect(address).ToHaveValueAsync("B3:B4");
        await sort.ClickAsync();
        var expand = sortDialog.GetByRole(AriaRole.Radio, new() { Name = "Expand selection to B3:C4" });
        await Expect(expand).ToBeCheckedAsync();
        await SaveAsync(page, async () =>
        {
            await sortDialog.GetByRole(AriaRole.Button, new() { Name = "Sort", Exact = true }).ClickAsync();
            await save.ClickAsync();
        });
        await Expect(sortDialog).ToBeHiddenAsync();
        await ExpectPairsAsync("North", "12", "South", "42");

        await ApplySortHistoryAsync("Undo");
        await ExpectPairsAsync("South", "42", "North", "12");
        await ApplySortHistoryAsync("Redo");
        await ExpectPairsAsync("North", "12", "South", "42");

        await CheckClipboardFormattingAsync();
        await ApplyAsync("E5", "createTable", async fields =>
        {
            var range = fields.Locator("#structureTableRange");
            var name = fields.Locator("#structureTableName");
            var nameError = fields.Locator("#structureTableNameError");
            var apply = dialog.Locator("#structure-apply");
            await Expect(range).ToBeFocusedAsync();
            await Expect(range).ToHaveValueAsync("E5:F6");
            await Expect(fields.Locator("#structureTableHeaders")).ToBeCheckedAsync();
            await name.FillAsync("my table");
            await Expect(name).ToHaveAttributeAsync("aria-invalid", "true");
            await Expect(nameError).ToBeVisibleAsync();
            await Expect(nameError).ToHaveTextAsync("Table names cannot contain spaces. Try an underscore instead.");
            await Expect(apply).ToBeDisabledAsync();
            await range.FillAsync(ExcelTableRange);
            await name.FillAsync(ExcelTableName);
            await Expect(nameError).ToBeHiddenAsync();
            await Expect(apply).ToBeEnabledAsync();
        });
        tableCreated = true;
        await CheckResizeTableFocusAsync();
        await valueBar.FillAsync("Area");
        await SaveAsync(page, () => valueBar.PressAsync("Enter"));
        await Expect(dialog).ToBeHiddenAsync();
        await Expect(page.Locator("#cell-B2")).ToHaveTextAsync("Area");
        await SaveStructureHistoryAsync(page, "#undo");
        await Expect(page.Locator("#cell-B2")).ToHaveTextAsync("Region");
        await ApplyAsync("B2", "styleTable", fields => fields.Locator("select[name=type]").SelectOptionAsync(ExcelTableStyle));
        await ApplyAsync(ExcelTableRange, "addChart", async fields =>
        {
            var title = fields.Locator("input[name=name]");
            var originalTitle = await title.InputValueAsync();
            await ExpectUnloadWarningAsync(page, expected: false);
            await fields.Locator("#structure-chart-type").SelectOptionAsync("column");
            await title.FillAsync(ExcelChartTitle);
            await ExpectUnloadWarningAsync(page, expected: true);
            await title.FillAsync(originalTitle);
            await ExpectUnloadWarningAsync(page, expected: false);
            await title.FillAsync(ExcelChartTitle);
            await ExpectUnloadWarningAsync(page, expected: true);
        });
        await ExpectUnloadWarningAsync(page, expected: false);
        await ApplyAsync(ExcelRuleRange, "addRule", async fields =>
        {
            await fields.Locator("#structure-rule-type").SelectOptionAsync("comparison");
            await fields.Locator("select[name=operator]").SelectOptionAsync("greaterThan");
            await fields.Locator("input[name=value]").FillAsync("20");
            await fields.Locator("input[name=color]").FillAsync("#ffd966");
        });

        await SelectAsync("B6");
        await valueBar.PressSequentiallyAsync("=SU");
        await Expect(page.GetByRole(AriaRole.Option, new() { Name = "SUM(", Exact = false })).ToBeVisibleAsync();
        await valueBar.PressAsync("Tab");
        await Expect(valueBar).ToHaveValueAsync("=SUM(");
        await valueBar.PressSequentiallyAsync("C2:C3)");
        var formulaReference = page.Locator("#formula-references .formula-reference");
        await Expect(formulaReference).ToBeVisibleAsync();
        await SaveAsync(page, () => save.ClickAsync());
        await Expect(formulaReference).ToHaveCountAsync(0);
        await Expect(page.Locator("#cell-B6")).ToHaveTextAsync("12");

        await SelectAsync("B6");
        var (handleX, handleY) = await CenterAsync(page.Locator("#fill-handle"));
        var (targetX, targetY) = await CenterAsync(page.Locator("#cell-B7"));
        await SaveAsync(page, async () =>
        {
            await page.Mouse.MoveAsync(handleX, handleY);
            await page.Mouse.DownAsync();
            await page.Mouse.MoveAsync(targetX, targetY, new() { Steps = 8 });
            await Expect(page.Locator("#fill-preview")).ToBeVisibleAsync();
            await page.Mouse.UpAsync();
            await save.ClickAsync();
        });
        await SelectAsync("B7");
        await Expect(valueBar).ToHaveValueAsync("=SUM(C3:C4)");
        await Expect(page.Locator("#cell-B7")).ToHaveTextAsync("54");

        await ReloadAsync(page);
        await SelectAsync("BB502");
        var movedCell = page.Locator("#cell-BB502");
        await Expect(movedCell).ToHaveTextAsync(ExcelFarValue);
        await Expect(movedCell).ToBeInViewportAsync();

        await CheckChartPositionAsync();

        await SelectAsync("B2");
        var tableHeader = page.Locator("#cell-B2");
        await Expect(tableHeader).ToHaveTextAsync("Region");
        await Expect(tableHeader).ToHaveCSSAsync("background-color", "rgb(25, 107, 36)");
        await Expect(tableHeader).ToHaveCSSAsync("color", "rgb(255, 255, 255)");
        await Expect(tableHeader).ToHaveCSSAsync("font-weight", "700");
        await Expect(tableHeader).ToHaveCSSAsync("height", "48px");
        await Expect(tableHeader).ToHaveCSSAsync("width", "196px");
        await Expect(page.Locator("#cell-C3")).ToHaveTextAsync("12");
        await Expect(page.Locator("#cell-C3")).ToHaveCSSAsync("background-color", "rgb(193, 240, 200)");
        await Expect(page.Locator("#cell-C3.has-conditional-fill")).ToHaveCountAsync(0);
        await Expect(page.Locator("#cell-B4")).ToHaveCSSAsync("background-color", "rgb(255, 255, 255)");
        await Expect(page.Locator("#cell-C4")).ToHaveTextAsync("42");
        await Expect(page.Locator("#cell-C4")).ToHaveCSSAsync("background-color", "rgb(255, 217, 102)");

        var columnHeader = page.GetByRole(AriaRole.Button, new() { Name = "Column B actions", Exact = true });
        var columnMenu = page.GetByRole(AriaRole.Menu, new() { Name = "Column B actions", Exact = true });
        var setWidth = columnMenu.GetByRole(AriaRole.Menuitem, new() { Name = "Set column width", Exact = true });
        await columnHeader.PressAsync("Shift+F10");
        await Expect(setWidth).ToBeVisibleAsync();
        await page.Keyboard.PressAsync("Escape");
        await Expect(columnMenu).ToBeHiddenAsync();
        await Expect(columnHeader).ToBeFocusedAsync();
        await columnHeader.PressAsync("Shift+F10");
        await setWidth.ClickAsync();
        await Expect(dialog.GetByRole(AriaRole.Spinbutton, new() { Name = "Width in Excel characters" })).ToHaveValueAsync("28");
        await dialog.GetByRole(AriaRole.Button, new() { Name = "Cancel", Exact = true }).ClickAsync();
        await Expect(dialog).ToBeHiddenAsync();

        var columnDivider = page.Locator(".column-header").Filter(new() { Has = columnHeader }).Locator(".axis-divider");
        var (dividerX, dividerY) = await CenterAsync(columnDivider);
        await page.Mouse.MoveAsync(dividerX, dividerY);
        await page.Mouse.DownAsync();
        await page.Mouse.MoveAsync(dividerX + 28, dividerY, new() { Steps = 8 });
        var resizePreview = page.Locator(".axis-resize-preview");
        await Expect(resizePreview).ToHaveTextAsync("Column B · 32 characters");
        await Expect(dialog).ToBeHiddenAsync();
        await SaveAsync(page, () => page.Mouse.UpAsync());
        await Expect(resizePreview).ToBeHiddenAsync();
        await Expect(dialog).ToBeHiddenAsync();
        await ExpectUnloadWarningAsync(page, expected: false);
        await Expect(tableHeader).ToHaveCSSAsync("width", "224px");
        await SaveStructureHistoryAsync(page, "#undo");
        await Expect(tableHeader).ToHaveCSSAsync("width", "196px");

        await SaveAsync(page, () => columnDivider.DblClickAsync());
        await Expect(dialog).ToBeHiddenAsync();
        await Expect(tableHeader).Not.ToHaveCSSAsync("width", "196px");
        if (!await tableHeader.EvaluateAsync<bool>(
                "cell => cell.offsetWidth < 196 && cell.firstElementChild.scrollWidth <= cell.firstElementChild.clientWidth"))
            throw new InvalidOperationException("AutoFit should shrink the wide column without clipping its header.");
        await SaveStructureHistoryAsync(page, "#undo");
        await Expect(tableHeader).ToHaveCSSAsync("width", "196px");

        var rowDivider = page.Locator(".row-header[data-row='1'] .axis-divider");
        await SaveAsync(page, () => rowDivider.DblClickAsync());
        await Expect(tableHeader).Not.ToHaveCSSAsync("height", "48px");
        await SaveStructureHistoryAsync(page, "#undo");
        await Expect(tableHeader).ToHaveCSSAsync("height", "48px");

        async Task CheckFarCellAsync(string populated, string cleared)
        {
            await SelectAsync(populated);
            await Expect(page.Locator($"#cell-{populated}")).ToHaveTextAsync(ExcelFarValue);
            await SelectAsync(cleared);
            await Expect(page.Locator($"#cell-{cleared}")).ToHaveTextAsync("");
        }

        async Task CheckClipboardFormattingAsync()
        {
            await SelectAsync("B3");
            var source = page.Locator("#cell-B3");
            await page.Locator("#italic").ClickAsync();
            await Expect(source).ToHaveCSSAsync("font-style", "italic");
            await page.Keyboard.PressAsync("Control+c");

            await SelectAsync("A1");
            var destination = page.Locator("#cell-A1");
            await page.Keyboard.PressAsync("Control+v");
            await Expect(destination).ToHaveTextAsync("North");
            await Expect(destination).ToHaveCSSAsync("font-style", "italic");

            var undo = page.Locator("#undo");
            await undo.ClickAsync();
            await Expect(destination).ToHaveTextAsync("");
            await Expect(destination).ToHaveCSSAsync("font-style", "normal");
            await undo.ClickAsync();
            await Expect(source).ToHaveCSSAsync("font-style", "normal");
            await ExpectUnloadWarningAsync(page, expected: false);
        }

        async Task CheckResizeTableFocusAsync()
        {
            var tableButton = page.Locator("#table-tools-button");
            await SelectAsync("A1");
            await Expect(tableButton).ToBeVisibleAsync();
            await Expect(tableButton).ToBeEnabledAsync();
            var createPanel = await OpenToolPanelAsync(page, tableButton);
            await Expect(createPanel.Locator("[data-structure-command='createTable']")).ToBeEnabledAsync();
            await page.Keyboard.PressAsync("Escape");
            var inactiveSlot = await BoxAsync(tableButton);

            await SelectAsync("B2");
            await Expect(tableButton).ToBeVisibleAsync();
            await Expect(tableButton).ToBeEnabledAsync();
            var activeSlot = await BoxAsync(tableButton);
            if (Math.Abs(activeSlot.X - inactiveSlot.X) > 1 || Math.Abs(activeSlot.Y - inactiveSlot.Y) > 1)
                throw new InvalidOperationException("The Workbook Table tools button moved when selecting a table cell.");

            var panel = await OpenToolPanelAsync(page, tableButton);
            await panel.Locator("button[data-structure-command='resizeTable']").ClickAsync();
            await Expect(dialog).ToBeVisibleAsync();
            await page.Keyboard.PressAsync("Escape");
            await Expect(dialog).ToBeHiddenAsync();
            await Expect(page.Locator("#grid")).ToBeFocusedAsync();
            await Expect(address).ToHaveValueAsync("B2");
        }

        async Task CheckChartPositionAsync()
        {
            await SelectAsync("B2");
            var frame = page.Locator("#workbook-charts .workbook-chart");
            var chart = frame.GetByRole(AriaRole.Img, new() { Name = ExcelChartTitle + ". Column chart" });
            var bar = chart.Locator("rect:has(title)").First;
            var selectChart = frame.GetByRole(AriaRole.Button, new() { Name = "Select chart " + ExcelChartTitle, Exact = true });
            var moveChart = frame.GetByRole(AriaRole.Button, new() { Name = "Move chart " + ExcelChartTitle });
            var resizeChart = frame.GetByRole(AriaRole.Button, new() { Name = "Resize chart " + ExcelChartTitle });
            var cancel = dialog.GetByRole(AriaRole.Button, new() { Name = "Cancel", Exact = true });
            var rangeField = dialog.Locator("#structure-chart-range");

            var chartButton = page.Locator("#chart-tools-button");
            await Expect(chartButton).ToBeVisibleAsync();
            var createPanel = await OpenToolPanelAsync(page, chartButton);
            await Expect(createPanel.Locator("[data-structure-command='addChart']")).ToBeDisabledAsync();
            await page.Keyboard.PressAsync("Escape");
            await Expect(chart).ToBeInViewportAsync();
            await Expect(bar.Locator("title")).ToHaveTextAsync("Amount, North: 12");
            await bar.ClickAsync();
            await Expect(selectChart).ToBeFocusedAsync();
            await Expect(selectChart).ToHaveAttributeAsync("aria-pressed", "true");

            var chartMenu = page.GetByRole(AriaRole.Menu, new() { Name = "Chart actions for " + ExcelChartTitle, Exact = true });
            await selectChart.PressAsync("Shift+F10");
            await Expect(chartMenu).ToBeVisibleAsync();
            await chartMenu.GetByRole(AriaRole.Menuitem, new() { Name = "Position chart", Exact = true }).ClickAsync();
            var positionDialog = page.GetByRole(AriaRole.Dialog, new() { Name = "Position chart", Exact = true });
            await Expect(positionDialog).ToBeVisibleAsync();
            await Expect(positionDialog.Locator("#structure-selection")).ToContainTextAsync(ExcelChartTitle);
            await Expect(rangeField).ToHaveValueAsync("E2:J14");
            await cancel.ClickAsync();
            await Expect(positionDialog).ToBeHiddenAsync();
            await Expect(selectChart).ToBeFocusedAsync();

            await page.Keyboard.PressAsync("Escape");
            await Expect(selectChart).ToHaveAttributeAsync("aria-pressed", "false");
            await bar.DblClickAsync();
            await Expect(selectChart).ToBeFocusedAsync();
            await Expect(selectChart).ToHaveAttributeAsync("aria-pressed", "true");
            await Expect(address).ToHaveValueAsync("B2");
            await Expect(valueBar).ToHaveValueAsync("Region");
            await Expect(page.Locator("#cell-editor")).ToBeHiddenAsync();

            var chartPanel = await OpenToolPanelAsync(page, chartButton);
            var deleteChart = chartPanel.Locator("button[data-structure-command='deleteChart']");
            await Expect(deleteChart).ToBeVisibleAsync();
            await Expect(deleteChart).ToBeEnabledAsync();
            await Expect(deleteChart).ToHaveAccessibleNameAsync("Delete chart");
            await page.Keyboard.PressAsync("Escape");
            await Expect(chartPanel).ToBeHiddenAsync();
            await selectChart.FocusAsync();
            await SaveAsync(page, () => page.Keyboard.PressAsync("Delete"));
            await Expect(dialog).ToBeHiddenAsync();
            await Expect(chart).ToHaveCountAsync(0);
            await SaveStructureHistoryAsync(page, "#undo");
            await Expect(selectChart).ToBeVisibleAsync();
            await selectChart.ClickAsync();

            await ExpectFrameRangeAsync("E2:J14");
            await DragAsync(moveChart, "E2", "F3", "F3:K15");

            await bar.ClickAsync();
            await DragAsync(resizeChart, "L16", "I8", ExcelChartRange);

            await ReloadAsync(page);
            await SelectAsync("B2");
            await ExpectFrameRangeAsync(ExcelChartRange);
            await selectChart.FocusAsync();
            await page.Keyboard.PressAsync("Enter");
            await Expect(selectChart).ToHaveAttributeAsync("aria-pressed", "true");
            for (var step = 0; step < 3; step++)
                await page.Locator("#zoom-out").ClickAsync();
            await Expect(page.Locator("#zoom")).ToHaveValueAsync("70");
            var title = await BoxAsync(chart.Locator("text[font-weight='600']").First);
            var occupied = new List<LocatorBoundingBoxResult> { title };
            foreach (var control in new[] { selectChart, moveChart, resizeChart, frame.GetByRole(AriaRole.Button, new() { Name = "Delete chart" }) })
            {
                var box = await BoxAsync(control);
                if (box.Width < 24 || box.Height < 24 || occupied.Any(other => Intersects(box, other)))
                    throw new InvalidOperationException($"The chart control {control} overlaps the title or another control, or is smaller than 24 pixels.");
                occupied.Add(box);
            }
            await page.Locator("#zoom").SelectOptionAsync("100");
            await resizeChart.PressAsync("Enter");
            await Expect(rangeField).ToHaveValueAsync(ExcelChartRange);
            await cancel.ClickAsync();
            await Expect(selectChart).ToBeFocusedAsync();
            await page.Keyboard.PressAsync("Escape");
            await Expect(selectChart).ToHaveAttributeAsync("aria-pressed", "false");

            static bool Intersects(LocatorBoundingBoxResult first, LocatorBoundingBoxResult second) =>
                first.X < second.X + second.Width && second.X < first.X + first.Width &&
                first.Y < second.Y + second.Height && second.Y < first.Y + first.Height;

            async Task DragAsync(ILocator handle, string from, string to, string expectedRange)
            {
                var (x, y) = await CenterAsync(handle);
                var start = await BoxAsync(page.Locator($"#cell-{from}"));
                var end = await BoxAsync(page.Locator($"#cell-{to}"));
                var preview = page.Locator("#chart-position-preview");
                await page.Mouse.MoveAsync(x, y);
                await page.Mouse.DownAsync();
                await page.Mouse.MoveAsync(x + end.X - start.X, y + end.Y - start.Y, new() { Steps = 8 });
                await Expect(preview).ToBeVisibleAsync();
                await Expect(preview).ToHaveTextAsync(expectedRange);
                await Expect(dialog).ToBeHiddenAsync();
                await SaveAsync(page, () => page.Mouse.UpAsync());
                await Expect(preview).ToBeHiddenAsync();
                await Expect(dialog).ToBeHiddenAsync();
                await ExpectFrameRangeAsync(expectedRange);
            }

            async Task ExpectFrameRangeAsync(string range)
            {
                var ends = range.Split(':');
                var first = await BoxAsync(page.Locator($"#cell-{ends[0]}"));
                var last = await BoxAsync(page.Locator($"#cell-{ends[1]}"));
                var plot = await BoxAsync(frame);
                if (Math.Abs(plot.X - first.X) > 1 || Math.Abs(plot.Y - first.Y) > 1 ||
                    Math.Abs(plot.X + plot.Width - last.X - last.Width) > 1 ||
                    Math.Abs(plot.Y + plot.Height - last.Y - last.Height) > 1)
                    throw new InvalidOperationException($"The chart does not occupy {range}.");
            }
        }

        async Task ExpectPairsAsync(string firstRegion, string firstAmount, string secondRegion, string secondAmount)
        {
            await Expect(page.Locator("#cell-B3")).ToHaveTextAsync(firstRegion);
            await Expect(page.Locator("#cell-C3")).ToHaveTextAsync(firstAmount);
            await Expect(page.Locator("#cell-B4")).ToHaveTextAsync(secondRegion);
            await Expect(page.Locator("#cell-C4")).ToHaveTextAsync(secondAmount);
        }

        async Task ApplySortHistoryAsync(string command)
        {
            await SaveAsync(page, async () =>
            {
                await page.Locator($"#{command.ToLowerInvariant()}").ClickAsync();
                await save.ClickAsync();
            });
        }

        static async Task<(float X, float Y)> CenterAsync(ILocator locator)
        {
            await Expect(locator).ToBeInViewportAsync();
            var box = await BoxAsync(locator);
            return (box.X + box.Width / 2, box.Y + box.Height / 2);
        }

        static async Task<LocatorBoundingBoxResult> BoxAsync(ILocator locator) =>
            await locator.BoundingBoxAsync() ?? throw new InvalidOperationException($"Missing bounds for {locator}.");

        Task SelectAsync(string range) => SelectExcelRangeAsync(address, valueBar, range,
            tableCreated && range.Split(':')[0] is "B2" or "C2");

        async Task SetCellAsync(string cell, string value)
        {
            await SelectAsync(cell);
            await valueBar.FillAsync(value);
            await SaveAsync(page, () => save.ClickAsync());
        }

        async Task ApplyAsync(string range, string command, Func<ILocator, Task>? configure = null)
        {
            await SelectAsync(range);
            var opener = command switch
            {
                "rowHeight" or "columnWidth" => "#structure",
                "createTable" or "resizeTable" or "styleTable" or "renameTableHeader" or "toggleTableTotals" or "setTableColumnFormula" or "deleteTable" => "#table-tools-button",
                "addChart" or "positionChart" or "deleteChart" => "#chart-tools-button",
                "addRule" or "editRule" or "clearRules" => "#rule-tools-button",
                "setDropdown" or "setValidation" => "#validation-tools-button",
                _ => null,
            };
            var scope = opener is not null
                ? await OpenToolPanelAsync(page, page.Locator(opener))
                : Toolstrip(page);
            await scope.Locator($"button[data-structure-command='{command}']").ClickAsync();
            await Expect(dialog).ToBeVisibleAsync();
            if (configure is not null)
                await configure(dialog.Locator($"fieldset[data-commands~='{command}']"));
            await SaveAsync(page, () => dialog.Locator("#structure-apply").ClickAsync());
            await Expect(dialog).ToBeHiddenAsync();
        }
    }

    private static Task SaveStructureHistoryAsync(IPage page, string selector) =>
        SaveAsync(page, () => page.Locator(selector).ClickAsync());

    private static async Task SelectExcelRangeAsync(ILocator address, ILocator valueBar, string range, bool tableHeader = false)
    {
        await address.FillAsync(range);
        await address.PressAsync("Enter");
        await Expect(address).ToHaveValueAsync(range);
        var field = tableHeader ? "Table header" : "Formula or value";
        await Expect(valueBar).ToHaveAttributeAsync("aria-label", $"{field} for {range.Split(':')[0]}");
    }

    private static async Task CheckToolstripFocusAsync(IPage page)
    {
        var viewport = page.ViewportSize ?? throw new InvalidOperationException("The editor needs a viewport.");
        await page.SetViewportSizeAsync(390, 844);
        var strip = Toolstrip(page);
        var sortAscending = strip.Locator("#sort-ascending");
        var sortDescending = strip.Locator("#sort-descending");
        await sortAscending.FocusAsync();
        await sortDescending.EvaluateAsync("""
            el => {
                const strip = el.closest('.editor-toolstrip');
                const right = strip.getBoundingClientRect().left + strip.clientLeft + strip.clientWidth;
                strip.scrollLeft += el.getBoundingClientRect().left + 8 - right;
            }
            """);
        var originalScroll = await page.EvaluateAsync<double[]>("() => [window.scrollX, window.scrollY]");
        await CheckFocusAsync("Tab", sortDescending);
        await CheckFocusAsync("Shift+Tab", sortAscending);
        await page.SetViewportSizeAsync(viewport.Width, viewport.Height);

        async Task CheckFocusAsync(string key, ILocator control)
        {
            await page.Keyboard.PressAsync(key);
            await Expect(control).ToBeFocusedAsync();
            var visible = await control.EvaluateAsync<bool>("""
                el => {
                    const strip = el.closest('.editor-toolstrip');
                    const left = strip.getBoundingClientRect().left + strip.clientLeft;
                    const bounds = el.getBoundingClientRect();
                    return bounds.left >= left - 0.5 &&
                        bounds.right <= left + strip.clientWidth + 0.5;
                }
                """);
            if (!visible)
                throw new InvalidOperationException($"{key} left the focused narrow toolstrip control clipped.");
            var scroll = await page.EvaluateAsync<double[]>("() => [window.scrollX, window.scrollY]");
            if (!scroll.SequenceEqual(originalScroll))
                throw new InvalidOperationException($"{key} moved the page while focusing a narrow toolstrip control.");
        }
    }

    internal static void CheckExcel(SpreadsheetDocument document)
    {
        var book = document.WorkbookPart ?? throw new InvalidDataException("The workbook part is missing.");
        var sheet = book.Workbook?.Sheets?.Elements<S.Sheet>().SingleOrDefault()
            ?? throw new InvalidDataException("The workbook sheet is missing.");
        var sheetLink = sheet.Id?.Value ?? throw new InvalidDataException("The workbook sheet relationship is missing.");
        var part = (WorksheetPart)book.GetPartById(sheetLink);
        var worksheet = part.Worksheet ?? throw new InvalidDataException("The worksheet XML is missing.");
        var cells = worksheet.Descendants<S.Cell>().ToDictionary(cell => cell.CellReference!.Value!);

        Require(ReadCell("BB502") == ExcelFarValue && ReadCell("BA501") is null,
            "The distant value did not move from BA501 to BB502 after the row and column insertions.");
        Require(ReadCell("B2") == "Region" && ReadCell("C2") == "Amount" &&
            ReadCell("B3") == "North" && ReadCell("C3") == "12" &&
            ReadCell("B4") == "South" && ReadCell("C4") == "42", "The table source cells contain unexpected values.");
        Require(cells.GetValueOrDefault("B6")?.CellFormula?.Text == "SUM(C2:C3)" &&
            cells.GetValueOrDefault("B7")?.CellFormula?.Text == "SUM(C3:C4)",
            "The original formula and its filled copy should reference consecutive ranges in column C.");
        Require(worksheet.Descendants<S.Row>().Any(row =>
            row.RowIndex?.Value == 2 && row.CustomHeight?.Value == true && row.Height?.Value == 36),
            "The second row lacks its custom height of 36 points.");
        Require(worksheet.Descendants<S.Column>().Any(column =>
            column.Min?.Value <= 2 && column.Max?.Value >= 2 && column.CustomWidth?.Value == true && column.Width?.Value == 28),
            "Column B lacks its custom width of 28 Excel character units.");

        var tableLink = worksheet.GetFirstChild<S.TableParts>()?.Elements<S.TablePart>().Single().Id?.Value
            ?? throw new InvalidDataException("The worksheet table relationship is missing.");
        var table = ((TableDefinitionPart)part.GetPartById(tableLink)).Table
            ?? throw new InvalidDataException("The table definition is missing.");
        Require(table.DisplayName?.Value == ExcelTableName && table.Reference?.Value == ExcelTableRange &&
            table.AutoFilter?.Reference?.Value == ExcelTableRange && table.TableStyleInfo?.Name?.Value == ExcelTableStyle &&
            table.TableColumns?.Elements<S.TableColumn>().Select(column => column.Name?.Value).SequenceEqual(["Region", "Amount"]) == true,
            "The saved table has an unexpected name, range, columns, filter or style.");

        var formatting = worksheet.Elements<S.ConditionalFormatting>().Single();
        var rule = formatting.Elements<S.ConditionalFormattingRule>().Single();
        Require(formatting.SequenceOfReferences?.InnerText == ExcelRuleRange && rule.Type?.Value == S.ConditionalFormatValues.CellIs &&
            rule.Operator?.Value == S.ConditionalFormattingOperatorValues.GreaterThan && rule.GetFirstChild<S.Formula>()?.Text == "20",
            "The saved conditional formatting rule does not compare the values in C3:C4 against 20.");
        var formatId = rule.FormatId?.Value ?? throw new InvalidDataException("The conditional rule has no differential format.");
        var differential = book.WorkbookStylesPart?.Stylesheet?.DifferentialFormats?.Elements<S.DifferentialFormat>()
            .ElementAtOrDefault(checked((int)formatId));
        var fill = differential?.GetFirstChild<S.Fill>()?.GetFirstChild<S.PatternFill>();
        Require(fill?.PatternType?.Value == S.PatternValues.Solid && fill.BackgroundColor?.Rgb?.Value == "FFFFD966",
            "The conditional formatting fill color is missing or incorrect.");

        var drawings = part.DrawingsPart ?? throw new InvalidDataException("The worksheet drawing is missing.");
        var chartPart = drawings.ChartParts.Single();
        using var chartStream = chartPart.GetStream(FileMode.Open, FileAccess.Read);
        var chartXml = XDocument.Load(chartStream);
        XNamespace c = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        using var drawingStream = drawings.GetStream(FileMode.Open, FileAccess.Read);
        var anchor = XDocument.Load(drawingStream).Root?.Elements(xdr + "twoCellAnchor").Single();
        Require((string?)anchor?.Descendants(c + "chart").Single().Attribute(r + "id") == drawings.GetIdOfPart(chartPart) &&
            HasMarker("from", 5, 2) && HasMarker("to", 8, 7),
            $"The saved chart two-cell anchor does not occupy {ExcelChartRange}.");
        var chart = chartXml.Root?.Element(c + "chart");
        Require(string.Concat(chart?.Element(c + "title")?.Descendants(a + "t").Select(text => text.Value) ?? []) == ExcelChartTitle,
            "The saved chart title is incorrect.");
        var columns = chart?.Element(c + "plotArea")?.Element(c + "barChart");
        var series = columns?.Elements(c + "ser").Single();
        var categories = series?.Element(c + "cat")?.Element(c + "strRef");
        var values = series?.Element(c + "val")?.Element(c + "numRef");
        var sheetPrefix = $"'{sheet.Name!.Value!.Replace("'", "''", StringComparison.Ordinal)}'!";
        Require((string?)columns?.Element(c + "barDir")?.Attribute("val") == "col" &&
            (string?)categories?.Element(c + "f") == sheetPrefix + "$B$3:$B$4" &&
            (string?)values?.Element(c + "f") == sheetPrefix + "$C$3:$C$4" &&
            categories?.Descendants(c + "v").Select(value => value.Value).SequenceEqual(["North", "South"]) == true &&
            values?.Descendants(c + "v").Select(value => value.Value).SequenceEqual(["12", "42"]) == true,
            "The saved column chart has unexpected category or value data.");

        bool HasMarker(string edge, int column, int row)
        {
            var marker = anchor?.Element(xdr + edge);
            return (int?)marker?.Element(xdr + "col") == column && (int?)marker?.Element(xdr + "row") == row &&
                (int?)marker?.Element(xdr + "colOff") == 0 && (int?)marker?.Element(xdr + "rowOff") == 0;
        }

        string? ReadCell(string address)
        {
            if (!cells.TryGetValue(address, out var cell))
                return null;
            if (cell.DataType?.Value == S.CellValues.SharedString)
            {
                var index = int.Parse(cell.CellValue!.Text, CultureInfo.InvariantCulture);
                return book.SharedStringTablePart!.SharedStringTable!.Elements<S.SharedStringItem>().ElementAt(index).InnerText;
            }
            return cell.GetFirstChild<S.InlineString>()?.InnerText ?? cell.CellValue?.Text;
        }

        static void Require(bool condition, string message)
        {
            if (!condition)
                throw new InvalidDataException(message);
        }
    }
}
