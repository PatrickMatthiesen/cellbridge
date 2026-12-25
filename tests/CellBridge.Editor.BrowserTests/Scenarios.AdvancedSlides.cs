using DocumentFormat.OpenXml.Packaging;
using Microsoft.Playwright;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using P14 = DocumentFormat.OpenXml.Office2010.PowerPoint;
using static Microsoft.Playwright.Assertions;

namespace CellBridge.Editor.BrowserTests;

internal static partial class Scenarios
{
    private const uint GroupedSlideId = 256;
    private const uint AppendixSlideId = 257;
    private const string GroupedSlidesSection = "Project review";
    private const string AppendixSlidesSection = "Appendix";
    private const string GroupedSlidesSectionId = "{A4A239E3-B57F-45D6-A9E8-E340EDFCF8F1}";
    private const string AppendixSlidesSectionId = "{A4A239E3-B57F-45D6-A9E8-E340EDFCF8F2}";
    private const string SlidesSectionExtensionUri = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}";
    private const string SlidesTableUri = "http://schemas.openxmlformats.org/drawingml/2006/table";
    private const string GroupedTableHeading = "Release checklist";
    private const string OriginalGroupedCell = "Pending";
    private const string EditedGroupedCell = "Approved";

    internal static byte[] CreateAdvancedSlides()
    {
        using var stream = new MemoryStream();
        stream.Write(OfficeDocumentTemplates.CreatePowerPointPresentation());
        stream.Position = 0;
        using (var document = PresentationDocument.Open(stream, true))
        {
            var part = document.PresentationPart!;
            var presentation = part.Presentation!;
            var slideIds = presentation.SlideIdList!;
            var original = (SlidePart)part.GetPartById(slideIds.Elements<P.SlideId>().Single().RelationshipId!.Value!);
            var appendix = part.AddNewPart<SlidePart>();
            appendix.AddPart(original.SlideLayoutPart!);
            appendix.Slide = (P.Slide)original.Slide!.CloneNode(true);
            appendix.Slide.Save();
            slideIds.Append(new P.SlideId { Id = AppendixSlideId, RelationshipId = part.GetIdOfPart(appendix) });

            var group = new P.GroupShape($"""
                <p:grpSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                         xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvGrpSpPr><p:cNvPr id="2" name="Release group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                  <p:grpSpPr><a:xfrm>
                    <a:off x="1270000" y="1016000"/><a:ext cx="6350000" cy="2540000"/>
                    <a:chOff x="0" y="0"/><a:chExt cx="6350000" cy="2540000"/>
                  </a:xfrm></p:grpSpPr>
                  <p:sp>
                    <p:nvSpPr><p:cNvPr id="3" name="Release heading"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
                    <p:spPr>
                      <a:xfrm><a:off x="0" y="0"/><a:ext cx="6350000" cy="635000"/></a:xfrm>
                      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/>
                    </p:spPr>
                    <p:txBody><a:bodyPr/><a:p><a:r><a:t>{GroupedTableHeading}</a:t></a:r></a:p></p:txBody>
                  </p:sp>
                </p:grpSp>
                """);
            var table = new A.Table(
                new A.TableProperties(new A.TableStyleId { Text = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}" }) { FirstRow = true },
                new A.TableGrid(new A.GridColumn { Width = 3175000 }, new A.GridColumn { Width = 3175000 }),
                new A.TableRow(Cell("Item"), Cell("Status")) { Height = 952500 },
                new A.TableRow(Cell("Release notes"), Cell(OriginalGroupedCell)) { Height = 952500 });
            group.Append(new P.GraphicFrame(
                new P.NonVisualGraphicFrameProperties(
                    new P.NonVisualDrawingProperties { Id = 4, Name = "Release status table" },
                    new P.NonVisualGraphicFrameDrawingProperties(),
                    new P.ApplicationNonVisualDrawingProperties()),
                new P.Transform(new A.Offset { X = 0, Y = 635000 }, new A.Extents { Cx = 6350000, Cy = 1905000 }),
                new A.Graphic(new A.GraphicData(table) { Uri = SlidesTableUri })));
            original.Slide.CommonSlideData!.ShapeTree!.Append(group);
            original.Slide.Save();

            presentation.PresentationExtensionList = new P.PresentationExtensionList(
                new P.PresentationExtension(
                    new P14.SectionList(
                        Section(GroupedSlidesSection, GroupedSlidesSectionId, GroupedSlideId),
                        Section(AppendixSlidesSection, AppendixSlidesSectionId, AppendixSlideId)))
                { Uri = SlidesSectionExtensionUri });
            presentation.Save();
        }

        return stream.ToArray();

        static A.TableCell Cell(string text) => new(
            new A.TextBody(new A.BodyProperties(), new A.ListStyle(),
                new A.Paragraph(new A.Run(new A.Text(text)))),
            new A.TableCellProperties());

        static P14.Section Section(string name, string id, uint slideId) =>
            new(new P14.SectionSlideIdList(new P14.SectionSlideIdListEntry { Id = slideId })) { Name = name, Id = id };
    }

    internal static async Task AdvancedSlidesAsync(IPage page)
    {
        var slides = page.Locator("#thumbnails > button");
        var table = page.Locator("#canvas").GetByRole(AriaRole.Table, new() { Name = "Slide table", Exact = true });
        var cell = table.GetByRole(AriaRole.Row).Nth(1).GetByRole(AriaRole.Cell).Nth(1);
        var duplicateSlide = page.Locator("#duplicate-slide");

        await Expect(slides).ToHaveCountAsync(2);
        var viewport = page.ViewportSize ?? throw new InvalidOperationException("The browser viewport is missing.");
        await page.SetViewportSizeAsync(390, 844);
        var next = page.GetByRole(AriaRole.Button, new() { Name = "Next slide", Exact = true });
        await Expect(next).ToBeInViewportAsync(new() { Ratio = 1 });
        await next.ClickAsync();
        await Expect(slides.Last).ToHaveAttributeAsync("aria-current", "true");
        await Expect(slides.Last).ToHaveAccessibleNameAsync($"Slide 2 {AppendixSlidesSection}");
        var previous = page.GetByRole(AriaRole.Button, new() { Name = "Previous slide", Exact = true });
        await Expect(previous).ToBeInViewportAsync(new() { Ratio = 1 });
        await previous.ClickAsync();
        await Expect(slides.First).ToHaveAttributeAsync("aria-current", "true");
        await Expect(slides.First).ToHaveAccessibleNameAsync($"Slide 1 {GroupedSlidesSection}");
        await Expect(cell).ToHaveTextAsync(OriginalGroupedCell);
        await SaveAsync(page, () => ChooseMenubarActionAsync(page, "Slide", "Duplicate slide"));
        await page.SetViewportSizeAsync(viewport.Width, viewport.Height);
        await Expect(slides).ToHaveCountAsync(3);

        await SelectSlideAsync(2, GroupedSlidesSection);
        await Expect(cell).ToHaveTextAsync(OriginalGroupedCell);
        await CheckGroupedHeadingMenuAsync(page);
        await cell.ClickAsync();
        await ChooseMenubarActionAsync(page, "Format", "Table properties…");
        var tablePanel = page.Locator("#table-tools");
        await Expect(tablePanel).ToBeVisibleAsync();
        await tablePanel.Locator("#table-edit-cell").ClickAsync();
        var cellText = page.Locator("#canvas td #cell-text");
        await cellText.FillAsync(EditedGroupedCell);
        await SaveAsync(page, () => cellText.PressAsync("Enter"));
        await Expect(cellText).ToBeHiddenAsync();
        await Expect(cell).ToHaveTextAsync(EditedGroupedCell);

        await ReloadAsync(page);
        await Expect(slides).ToHaveCountAsync(3);
        await Expect(slides.Locator(".thumbnail-section"))
            .ToHaveTextAsync(new[] { GroupedSlidesSection, GroupedSlidesSection, AppendixSlidesSection });
        await SelectSlideAsync(1, GroupedSlidesSection);
        await Expect(cell).ToHaveTextAsync(OriginalGroupedCell);
        await SelectSlideAsync(3, AppendixSlidesSection);
        await Expect(table).ToHaveCountAsync(0);
        await SelectSlideAsync(2, GroupedSlidesSection);
        await Expect(cell).ToHaveTextAsync(EditedGroupedCell);
        var heading = table.GetByRole(AriaRole.Cell).First;
        await Expect(heading.Locator("div")).ToHaveCSSAsync("font-weight", "700");
        await Expect(heading).Not.ToHaveCSSAsync("background-color", "rgba(0, 0, 0, 0)");

        Task SelectSlideAsync(int number, string section) =>
            page.GetByRole(AriaRole.Button, new() { Name = $"Slide {number} {section}", Exact = true }).ClickAsync();
    }

    private static async Task CheckGroupedHeadingMenuAsync(IPage page)
    {
        var heading = page.Locator("#canvas .grouped.selectable:has(textarea)");
        var menu = page.GetByRole(AriaRole.Menu, new() { Name = "Object actions", Exact = true });
        var dialog = page.GetByRole(AriaRole.Dialog, new() { Name = "Size and position", Exact = true });
        var originalLeft = await heading.EvaluateAsync<string>("el => el.style.left");
        await heading.PressAsync("Shift+F10");
        await Expect(menu.GetByRole(AriaRole.Menuitem, new() { Name = "Bring to front", Exact = true })).ToBeDisabledAsync();
        await Expect(menu.GetByRole(AriaRole.Menuitem, new() { Name = "Delete object", Exact = true })).ToBeDisabledAsync();
        await menu.GetByRole(AriaRole.Menuitem, new() { Name = "Edit text", Exact = true }).ClickAsync();
        await Expect(heading.Locator("textarea")).ToBeFocusedAsync();

        await page.GetByRole(AriaRole.Button, new() { Name = "Move selected object", Exact = true })
            .ClickAsync(new() { Button = MouseButton.Right });
        await menu.GetByRole(AriaRole.Menuitem, new() { Name = "Size and position", Exact = true }).ClickAsync();
        var horizontal = dialog.GetByLabel("Horizontal position (pt)");
        await Expect(horizontal).ToHaveValueAsync("100");
        await horizontal.FillAsync("105");
        await SaveAsync(page, () => horizontal.PressAsync("Enter"));
        await Expect(dialog).ToBeHiddenAsync();
        if (await heading.EvaluateAsync<string>("el => el.style.left") == originalLeft)
            throw new InvalidOperationException("The grouped heading did not move.");
        await SaveAsync(page, () => page.Locator("#undo").ClickAsync());
        if (await heading.EvaluateAsync<string>("el => el.style.left") != originalLeft)
            throw new InvalidOperationException("Undo did not restore the grouped heading's position.");
    }

    internal static void CheckAdvancedSlides(PresentationDocument document)
    {
        var part = document.PresentationPart
            ?? throw new InvalidOperationException("The download has no presentation part.");
        var presentation = part.Presentation
            ?? throw new InvalidOperationException("The download has no presentation element.");
        var references = presentation.SlideIdList?.Elements<P.SlideId>().ToArray();
        if (references is not { Length: 3 } || references[0].Id?.Value != GroupedSlideId ||
            references[2].Id?.Value != AppendixSlideId || references[1].Id?.Value is not uint duplicateId ||
            duplicateId is GroupedSlideId or AppendixSlideId)
            throw new InvalidOperationException("Expected the original slide, its duplicate with a new slide ID, and the appendix slide in that order.");

        var extension = presentation.PresentationExtensionList?.Elements<P.PresentationExtension>()
            .SingleOrDefault(item => item.Uri?.Value == SlidesSectionExtensionUri);
        var sections = extension?.GetFirstChild<P14.SectionList>()?.Elements<P14.Section>().ToArray();
        if (sections is not { Length: 2 })
            throw new InvalidOperationException("The download should have two native PowerPoint sections.");
        CheckSection(sections[0], GroupedSlidesSection, GroupedSlidesSectionId, GroupedSlideId, duplicateId);
        CheckSection(sections[1], AppendixSlidesSection, AppendixSlidesSectionId, AppendixSlideId);

        var slides = references.Select(reference => (SlidePart)part.GetPartById(reference.RelationshipId!.Value!)).ToArray();
        if (slides.Select(slide => slide.Uri).Distinct().Count() != 3)
            throw new InvalidOperationException("Each slide ID must refer to a separate slide part.");
        var originalTree = CheckGroupedTable(slides[0], OriginalGroupedCell);
        var duplicateTree = CheckGroupedTable(slides[1], EditedGroupedCell);
        if (slides[2].Slide?.CommonSlideData?.ShapeTree?.Descendants<A.Table>().Any() != false)
            throw new InvalidOperationException("The appendix slide should have no table.");
        if (originalTree.Descendants<A.TransformGroup>().Single().OuterXml !=
            duplicateTree.Descendants<A.TransformGroup>().Single().OuterXml)
            throw new InvalidOperationException("The duplicate should preserve the original table group's transform.");

        static void CheckSection(P14.Section section, string name, string id, params uint[] expectedSlides)
        {
            var members = section.SectionSlideIdList?.Elements<P14.SectionSlideIdListEntry>()
                .Select(reference => reference.Id?.Value).ToArray();
            if (section.Name?.Value != name || section.Id?.Value != id ||
                members is null || !members.SequenceEqual(expectedSlides.Select(value => (uint?)value)))
                throw new InvalidOperationException($"Unexpected section identity or slide membership for '{name}'.");
        }

        static P.ShapeTree CheckGroupedTable(SlidePart slide, string expectedStatus)
        {
            var tree = slide.Slide?.CommonSlideData?.ShapeTree
                ?? throw new InvalidOperationException("A slide has no shape tree.");
            var group = tree.Elements<P.GroupShape>().Single();
            var frame = group.Elements<P.GraphicFrame>().Single();
            var graphic = frame.Graphic?.GraphicData;
            if (graphic?.Uri?.Value != SlidesTableUri || graphic.GetFirstChild<A.Table>() is not { } nativeTable)
                throw new InvalidOperationException("The table must be a native PowerPoint table inside the original group.");
            if (Text(group.Elements<P.Shape>().Single()) != GroupedTableHeading || tree.Descendants<A.Table>().Count() != 1)
                throw new InvalidOperationException("The group should contain its heading and a single native table.");

            var rows = nativeTable.Elements<A.TableRow>().Select(row => row.Elements<A.TableCell>().ToArray()).ToArray();
            if (nativeTable.GetFirstChild<A.TableGrid>()?.Elements<A.GridColumn>().Count() != 2 ||
                rows.Length != 2 || rows.Any(row => row.Length != 2) ||
                !rows.SelectMany(row => row).Select(Text).SequenceEqual(["Item", "Status", "Release notes", expectedStatus]))
                throw new InvalidOperationException($"The grouped table should have its original labels and '{expectedStatus}' in row 2, column 2.");

            return tree;
        }

        static string Text(DocumentFormat.OpenXml.OpenXmlElement element) =>
            string.Concat(element.Descendants<A.Text>().Select(text => text.Text));
    }
}
