using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbook
{
    private const string WorksheetRevisionNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";

    private static MemoryStream AddWorksheet(ExcelPackage package, uint currentSheetId, string? name)
    {
        if (package.ListSheets().Count >= MaxSheets)
            throw InputError($"The workbook can contain at most {MaxSheets} sheets.");
        try
        {
            if (package.TypedWorkbook() is not { } book || package.TypedWorksheet(book, currentSheetId) is null)
                throw UnsupportedWorksheetEdit("worksheet identity");
        }
        catch (OpenXmlPackageException error)
        {
            throw new InvalidDataException("Open a valid, unencrypted .xlsx workbook in the browser.", error);
        }

        var newName = name ?? "";
        var names = package.Worksheets().Select(sheet => sheet.Name).ToArray();
        try
        {
            package.AddSheet(newName);
        }
        catch (Exception error) when (error is ArgumentException or XmlException)
        {
            throw InvalidSheetName(error);
        }
        package.EditExtendedProperties(properties => EditWorksheetTitles(properties, names, -1, newName));
        package.RequestRecalculation();
        return package.SaveForEditor();
    }

    private static InvalidDataException InvalidSheetName(Exception error) =>
        InputError("The sheet name is invalid or already in use. Choose another name.", error);

    private static void EditWorksheetList(ExcelPackage package, ExcelSheet target, SpreadsheetDocument document,
        WorkbookPart book, BrowserWorkbookEdit edit)
    {
        var deleting = edit.Kind == "deleteSheet";
        var moving = edit.Kind == "moveSheet";
        var duplicating = edit.Kind == "duplicateSheet";
        var newName = deleting || moving ? null : edit.Name ?? "";
        if (duplicating && package.ListSheets().Count >= MaxSheets)
            throw InputError($"The workbook can contain at most {MaxSheets} sheets.");
        if (newName is not null)
        {
            try
            {
                package.ValidateSheetName(newName, duplicating ? null : target.SheetId);
            }
            catch (Exception error) when (error is ArgumentException or XmlException)
            {
                throw InvalidSheetName(error);
            }
        }

        var root = book.Workbook ?? throw UnsupportedWorksheetEdit("workbook data");
        if (root.CalculationProperties?.ReferenceMode?.Value == ReferenceModeValues.R1C1 ||
            root.ChildElements.Any(child => child is not (FileVersion or FileSharing or WorkbookProperties or
                BookViews or Sheets or DefinedNames or CalculationProperties) && !IsWorkbookRevisionPointer(child)) ||
            root.ChildElements.Where(child => !IsWorkbookRevisionPointer(child)).Any(HasWorksheetExtensions) ||
            book.Parts.Any(pair => pair.OpenXmlPart is not
                (WorksheetPart or SharedStringTablePart or WorkbookStylesPart or ThemePart or CalculationChainPart)) ||
            book.ExternalRelationships.Any() || book.HyperlinkRelationships.Any() || book.DataPartReferenceRelationships.Any() ||
            document.Parts.Any(pair => pair.OpenXmlPart is not
                (WorkbookPart or ExtendedFilePropertiesPart or CoreFilePropertiesPart or CustomFilePropertiesPart or ThumbnailPart)))
            throw UnsupportedWorksheetEdit("workbook dependencies");

        var sheets = root.Sheets?.Elements<Sheet>().ToArray() ?? [];
        var targetIndex = Array.FindIndex(sheets, sheet => sheet.SheetId?.Value == target.SheetId);
        if (targetIndex < 0 || sheets.Length != package.ListSheets().Count ||
            sheets.Length != book.WorksheetParts.Count())
            throw UnsupportedWorksheetEdit("worksheet identity");
        var destination = moving ? WorksheetMoveDestination(sheets, targetIndex, edit.Type) : targetIndex;

        var worksheets = new WorksheetPart[sheets.Length];
        for (var index = 0; index < sheets.Length; index++)
        {
            if (sheets[index].SheetId?.Value is not { } id || package.TypedWorksheet(book, id) is not { } part ||
                part.Worksheet is not { } worksheet || !worksheet.Elements<SheetData>().Any() ||
                worksheet.ChildElements.Any(child => child is not
                    (SheetProperties or SheetDimension or SheetViews or SheetFormatProperties or Columns or SheetData or
                    AutoFilter or SortState or MergeCells or SheetProtection or ProtectedRanges or ConditionalFormatting or
                    DataValidations or Hyperlinks or PrintOptions or PageMargins or PageSetup or HeaderFooter or RowBreaks or
                    ColumnBreaks or TableParts or LegacyDrawing)) || HasWorksheetExtensions(worksheet) ||
                part.Parts.Any(pair => pair.OpenXmlPart is not
                    (SpreadsheetPrinterSettingsPart or TableDefinitionPart or WorksheetCommentsPart or VmlDrawingPart)) ||
                part.ExternalRelationships.Any() || part.HyperlinkRelationships.Any(link => !link.IsExternal) ||
                part.DataPartReferenceRelationships.Any())
                throw UnsupportedWorksheetEdit("worksheet dependencies");
            if ((worksheet.GetFirstChild<LegacyDrawing>() is not null ||
                part.Parts.Any(pair => pair.OpenXmlPart is WorksheetCommentsPart or VmlDrawingPart)) &&
                !HasGeneratedNotes(package, id))
                throw UnsupportedWorksheetEdit("worksheet drawing or comment dependencies");
            if (deleting && index == targetIndex && part.TableDefinitionParts.Any())
                throw UnsupportedWorksheetEdit("deleting worksheets with tables");
            worksheets[index] = part;
        }

        if (duplicating)
            ValidateWorksheetCopy(worksheets[targetIndex]);

        var worksheetNames = sheets.Select(sheet => sheet.Name?.Value ?? throw UnsupportedWorksheetEdit("worksheet titles"))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        string Rewrite(string formula) => RewriteWorksheetReference(formula, sheet =>
        {
            if (!worksheetNames.Contains(sheet))
                throw UnsupportedWorksheetEdit("unresolved worksheet references");
            if (moving || duplicating || !sheet.Equals(target.Name, StringComparison.OrdinalIgnoreCase))
                return null;
            return newName ?? throw InputError("Another worksheet, defined name, or link refers to this worksheet.");
        });

        for (var index = 0; index < sheets.Length; index++)
        {
            if (deleting && index == targetIndex)
                continue;
            var protectedSheet = !moving && !duplicating && package.Sheet(sheets[index].SheetId!.Value).IsProtected;
            RewriteWorksheetReferences(worksheets[index], formula =>
            {
                var rewritten = Rewrite(formula);
                if (protectedSheet && rewritten != formula)
                    throw UnsupportedWorksheetEdit("references in a protected worksheet");
                return rewritten;
            });
        }

        if (root.DefinedNames is { } names)
        {
            foreach (var name in names.Elements<DefinedName>().ToArray())
            {
                var scope = name.LocalSheetId?.Value;
                if (scope >= sheets.Length || name.Function?.Value == true || name.VbProcedure?.Value == true ||
                    name.Xlm?.Value == true)
                    throw UnsupportedWorksheetEdit("defined name dependencies");

                if (deleting && scope == targetIndex)
                {
                    name.Remove();
                    continue;
                }
                if (duplicating && scope == targetIndex)
                    throw InputError("Open this workbook in Excel to duplicate worksheets with local defined names.");

                var rewritten = Rewrite(name.Text);
                if (rewritten != name.Text)
                    name.Text = rewritten;
                if (deleting && scope > targetIndex)
                    name.LocalSheetId = scope.Value - 1;
                else if ((moving || duplicating) && scope is { } current && RemapSheetIndex(current) != current)
                    name.LocalSheetId = RemapSheetIndex(current);
            }
            if (!names.HasChildren)
                names.Remove();
        }

        if (document.ExtendedFilePropertiesPart is { } properties)
        {
            XDocument metadata;
            using (var reader = OpenPartReader(properties, Limits.MaxPartBytes))
                metadata = XDocument.Load(reader, LoadOptions.PreserveWhitespace);
            var titles = sheets.Select(sheet => sheet.Name?.Value ?? throw UnsupportedWorksheetEdit("worksheet titles"))
                .ToArray();
            if (EditWorksheetTitles(metadata.Root ?? throw UnsupportedWorksheetEdit("worksheet titles"), titles,
                targetIndex, newName, moving ? destination : null, duplicating))
            {
                using var contents = new MemoryStream();
                metadata.Save(contents, SaveOptions.DisableFormatting);
                if (contents.Length > Limits.MaxPartBytes)
                    throw UnsupportedWorksheetEdit("worksheet titles larger than the browser limit");
                contents.Position = 0;
                properties.FeedData(contents);
            }
        }

        if (deleting)
        {
            UpdateViewsAfterWorksheetDeletion(root, sheets, worksheets, targetIndex);
            sheets[targetIndex].Remove();
            book.DeletePart(worksheets[targetIndex]);
        }
        else if (moving || duplicating)
        {
            RemapWorkbookViews(root, sheets.Length, RemapSheetIndex);
            if (moving)
            {
                var sheet = sheets[targetIndex];
                sheet.Remove();
                if (destination < targetIndex)
                    sheets[destination].InsertBeforeSelf(sheet);
                else
                    sheets[destination].InsertAfterSelf(sheet);
            }
            else
                DuplicateWorksheet(book, sheets, targetIndex, worksheets[targetIndex], newName!);
        }
        else
            sheets[targetIndex].Name = newName;

        InvalidateCalculation(book, root).ForceFullCalculation = true;

        uint RemapSheetIndex(uint index)
        {
            if (duplicating)
                return index > targetIndex ? index + 1 : index;
            if (index == targetIndex)
                return (uint)destination;
            if (index > targetIndex && index <= destination)
                return index - 1;
            return index >= destination && index < targetIndex ? index + 1 : index;
        }
    }

    private static bool IsWorkbookRevisionPointer(OpenXmlElement element) =>
        element.LocalName == "revisionPtr" && element.NamespaceUri == WorksheetRevisionNamespace;

    private static int WorksheetMoveDestination(Sheet[] sheets, int source, string? direction)
    {
        var step = direction switch
        {
            "left" => -1,
            "right" => 1,
            _ => throw InputError("Choose left or right to move the worksheet.")
        };
        for (var index = source + step; index >= 0 && index < sheets.Length; index += step)
            if (sheets[index].State?.Value is null || sheets[index].State?.Value == SheetStateValues.Visible)
                return index;
        throw InputError($"There is no visible worksheet to the {direction}.");
    }

    private static void RemapWorkbookViews(Workbook workbook, int sheetCount, Func<uint, uint> remap)
    {
        var views = workbook.BookViews?.Elements<WorkbookView>().ToArray() ?? [];
        if (views.Length == 0 && remap(0) != 0)
        {
            var view = new WorkbookView();
            if (workbook.BookViews is { } existing)
                existing.Append(view);
            else
                workbook.AddChild(new BookViews(view));
            views = [view];
        }

        foreach (var view in views)
        {
            var active = view.ActiveTab?.Value ?? 0;
            var first = view.FirstSheet?.Value ?? 0;
            if (active >= sheetCount || first >= sheetCount)
                throw UnsupportedWorksheetEdit("workbook views with invalid sheet indexes");
            if (remap(active) != active)
                view.ActiveTab = remap(active);
            if (remap(first) != first)
                view.FirstSheet = remap(first);
        }
    }

    private static void ValidateWorksheetCopy(WorksheetPart part)
    {
        var worksheet = part.Worksheet!;
        if (part.Parts.Any() || part.HyperlinkRelationships.Any())
            throw InputError("Open this workbook in Excel to duplicate worksheets with linked parts.");
        if (worksheet.ChildElements.Any(child => child is not
                (SheetProperties or SheetDimension or SheetViews or SheetFormatProperties or Columns or SheetData or
                MergeCells or PrintOptions or PageMargins or PageSetup or HeaderFooter or RowBreaks or ColumnBreaks)) ||
            worksheet.GetFirstChild<SheetProperties>()?.CodeName is not null ||
            worksheet.Descendants<Cell>().Any(cell => cell.CellMetaIndex is not null || cell.ValueMetaIndex is not null) ||
            HasUnsupportedCopyAttributes(worksheet) || worksheet.Descendants().Any(HasUnsupportedCopyAttributes))
            throw InputError("Open this workbook in Excel to duplicate worksheets with advanced features.");

        bool HasUnsupportedCopyAttributes(OpenXmlElement element) => element.GetAttributes().Any(attribute =>
            attribute.NamespaceUri switch
            {
                "" or "http://www.w3.org/XML/1998/namespace" => false,
                "http://schemas.openxmlformats.org/markup-compatibility/2006" => attribute.LocalName != "Ignorable",
                "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" =>
                    attribute.LocalName != "dyDescent" || element is not (Row or SheetFormatProperties),
                WorksheetRevisionNamespace => element != worksheet || attribute.LocalName != "uid",
                var ns when ns == ExcelWorksheet.StructureRevisionAttribute.NamespaceName =>
                    element != worksheet || attribute.LocalName != ExcelWorksheet.StructureRevisionAttribute.LocalName,
                _ => true
            });
    }

    private static void DuplicateWorksheet(WorkbookPart book, Sheet[] sheets, int source, WorksheetPart part, string name)
    {
        var lastId = sheets.Max(sheet => sheet.SheetId!.Value);
        if (lastId == uint.MaxValue)
            throw InputError("The workbook has no available worksheet ID for the copy.");
        var copy = (Worksheet)part.Worksheet!.CloneNode(true);
        foreach (var view in copy.Descendants<SheetView>())
            view.TabSelected = null;
        var identity = copy.GetAttributes().FirstOrDefault(attribute =>
            attribute.NamespaceUri == WorksheetRevisionNamespace && attribute.LocalName == "uid");
        if (identity.LocalName == "uid")
            copy.SetAttribute(new OpenXmlAttribute(identity.Prefix, identity.LocalName, identity.NamespaceUri,
                Guid.NewGuid().ToString("B").ToUpperInvariant()));
        copy.RemoveAttribute(ExcelWorksheet.StructureRevisionAttribute.LocalName,
            ExcelWorksheet.StructureRevisionAttribute.NamespaceName);

        if (book.SharedStringTablePart?.SharedStringTable is { Count: { } count } strings)
        {
            var extra = (uint)copy.Descendants<Cell>().Count(cell => cell.CellFormula is null &&
                (cell.DataType?.Value == CellValues.SharedString || cell.DataType?.Value == CellValues.InlineString ||
                    cell.DataType?.Value == CellValues.String));
            if (extra != 0)
            {
                if (count.Value > uint.MaxValue - extra)
                    throw UnsupportedWorksheetEdit("the shared string count");
                strings.Count = count.Value + extra;
            }
        }

        var duplicate = book.AddNewPart<WorksheetPart>();
        duplicate.Worksheet = copy;
        sheets[source].InsertAfterSelf(new Sheet { Name = name, SheetId = lastId + 1, Id = book.GetIdOfPart(duplicate) });
    }

    private static bool HasWorksheetExtensions(OpenXmlElement root) =>
        root.Descendants().Any(child => child is OpenXmlUnknownElement or AlternateContent || child.LocalName == "extLst");

    private static void RewriteWorksheetReferences(WorksheetPart part, Func<string, string> rewrite)
    {
        var root = part.Worksheet!;
        foreach (var cell in root.Descendants<Cell>())
        {
            if (cell.CellFormula is not { } formula)
                continue;
            var shared = formula.FormulaType?.Value == CellFormulaValues.Shared;
            if (formula.FormulaType?.Value is { } type && type != CellFormulaValues.Normal && !shared ||
                formula.GetAttributes().Any(attribute => attribute.NamespaceUri.Length != 0 ||
                    attribute.LocalName is not ("t" or "ca") && !(shared && attribute.LocalName is "ref" or "si")) ||
                cell.CellMetaIndex is not null || cell.ValueMetaIndex is not null)
                throw UnsupportedWorksheetEdit("array, data table, or extended cell formulas");
            // A sheet rename leaves the anchor and relative offsets of a shared group unchanged.
            if (shared && formula.Text.Length == 0) continue;
            RewriteText(formula);
        }

        foreach (var formula in root.Descendants<Formula>())
            RewriteText(formula);
        foreach (var rule in root.Descendants<DataValidation>())
        {
            RewriteText(rule.Formula1);
            RewriteText(rule.Formula2);
        }
        foreach (var value in root.Descendants<ConditionalFormatValueObject>())
        {
            if (value.Type?.Value != ConditionalFormatValueObjectValues.Formula || value.Val?.Value is not { } formula)
                continue;
            var updated = rewrite(formula);
            if (updated != formula)
                value.Val = updated;
        }
        foreach (var link in root.Descendants<Hyperlink>())
        {
            if (link.Location?.Value is not { Length: > 0 } location)
                continue;
            if (link.Id is not null)
                throw UnsupportedWorksheetEdit("hyperlinks with an external relationship and a location");
            var prefix = location.StartsWith('#') && !location.StartsWith("#REF!", StringComparison.OrdinalIgnoreCase) ? 1 : 0;
            var updated = rewrite(location[prefix..]);
            if (updated != location[prefix..])
                link.Location = location[..prefix] + updated;
        }

        foreach (var partTable in part.TableDefinitionParts)
        {
            if (partTable.Table is not { } table || HasWorksheetExtensions(table) ||
                partTable.Parts.Any() || partTable.ExternalRelationships.Any() || partTable.HyperlinkRelationships.Any() ||
                partTable.DataPartReferenceRelationships.Any())
                throw UnsupportedWorksheetEdit("table dependencies");
            foreach (var formula in table.Descendants<CalculatedColumnFormula>())
                RewriteText(formula);
            foreach (var formula in table.Descendants<TotalsRowFormula>())
                RewriteText(formula);
        }

        void RewriteText(OpenXmlLeafTextElement? formula)
        {
            if (formula is null)
                return;
            var updated = rewrite(formula.Text);
            if (updated != formula.Text)
                formula.Text = updated;
        }
    }

    private static void UpdateViewsAfterWorksheetDeletion(Workbook workbook, Sheet[] sheets,
        WorksheetPart[] worksheets, int deleted)
    {
        var remaining = Enumerable.Range(0, sheets.Length).Where(index => index != deleted &&
            (sheets[index].State?.Value is null || sheets[index].State?.Value == SheetStateValues.Visible)).ToArray();
        var replacement = remaining.FirstOrDefault(index => index > deleted, remaining[^1]);
        var views = workbook.BookViews?.Elements<WorkbookView>().ToArray() ?? [];
        if (views.Length == 0 && deleted == 0 && replacement != 1)
        {
            var view = new WorkbookView();
            workbook.AddChild(new BookViews(view));
            views = [view];
        }

        for (var index = 0; index < views.Length; index++)
        {
            var view = views[index];
            var active = view.ActiveTab?.Value ?? 0;
            var first = view.FirstSheet?.Value ?? 0;
            if (active >= sheets.Length || first >= sheets.Length)
                throw UnsupportedWorksheetEdit("workbook views with invalid sheet indexes");

            if (active == deleted)
            {
                var worksheet = worksheets[replacement].Worksheet!;
                var sheetViews = worksheet.GetFirstChild<SheetViews>();
                if (sheetViews is null)
                {
                    sheetViews = new SheetViews();
                    worksheet.AddChild(sheetViews);
                }
                var sheetView = sheetViews.Elements<SheetView>().SingleOrDefault(item => item.WorkbookViewId?.Value == index);
                if (sheetView is null)
                    sheetViews.Append(sheetView = new SheetView { WorkbookViewId = (uint)index });
                sheetView.TabSelected = true;
            }

            var newActive = ShiftIndex(active);
            if (newActive != active || active == deleted)
                view.ActiveTab = newActive;
            var newFirst = ShiftIndex(first);
            if (newFirst != first)
                view.FirstSheet = newFirst;
        }

        uint ShiftIndex(uint index)
        {
            if (index == deleted)
                index = (uint)replacement;
            return index > deleted ? index - 1 : index;
        }
    }

    private static bool EditWorksheetTitles(XElement properties, string[] sheets, int editedIndex, string? newName,
        int? destination = null, bool duplicating = false)
    {
        var ap = properties.Name.Namespace;
        XNamespace vt = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
        if (ap.NamespaceName != "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ||
            properties.Name.LocalName != "Properties" ||
            properties.Elements(ap + "SharedDoc").Any(shared => shared.Value.Trim() is not ("0" or "false")) ||
            properties.Element(ap + "DigSig") is not null)
            throw UnsupportedWorksheetEdit("protected or shared workbook properties");
        if (editedIndex >= 0 && properties.Element(ap + "HLinks") is not null)
            throw UnsupportedWorksheetEdit("extended workbook hyperlink metadata");

        var headings = properties.Elements(ap + "HeadingPairs").SingleOrDefault();
        var titles = properties.Elements(ap + "TitlesOfParts").SingleOrDefault();
        if (headings is null && titles is null)
            return false;
        if (headings?.Elements().SingleOrDefault() is not { } headingVector || headingVector.Name != vt + "vector" ||
            titles?.Elements().SingleOrDefault() is not { } titleVector || titleVector.Name != vt + "vector")
            throw UnsupportedWorksheetEdit("worksheet title metadata");

        var entries = titleVector.Elements().ToArray();
        var labels = headingVector.Elements().ToArray();
        if (labels.Length % 2 != 0 || (string?)headingVector.Attribute("baseType") != "variant" ||
            (string?)titleVector.Attribute("baseType") != "lpstr" ||
            entries.Any(entry => entry.Name != vt + "lpstr" || entry.HasElements) ||
            (uint?)headingVector.Attribute("size") != labels.Length || (uint?)titleVector.Attribute("size") != entries.Length)
            throw UnsupportedWorksheetEdit("worksheet title metadata");

        var groups = new List<(XElement Count, int Start, int Length)>();
        var next = 0;
        for (var index = 0; index < labels.Length; index += 2)
        {
            var label = labels[index].Elements().SingleOrDefault();
            var count = labels[index + 1].Elements().SingleOrDefault();
            if (labels[index].Name != vt + "variant" || labels[index + 1].Name != vt + "variant" ||
                label?.Name != vt + "lpstr" || count?.Name != vt + "i4" ||
                !int.TryParse(count.Value, NumberStyles.None, CultureInfo.InvariantCulture, out var length) ||
                length > entries.Length - next)
                throw UnsupportedWorksheetEdit("worksheet title metadata");

            groups.Add((count, next, length));
            next += length;
        }

        // Match the titles to the sheet list because heading labels are localized by Excel.
        var matches = groups.Where(group => group.Length == sheets.Length &&
            entries.Skip(group.Start).Take(group.Length).Select(entry => entry.Value)
                .SequenceEqual(sheets, StringComparer.OrdinalIgnoreCase)).ToArray();
        if (next != entries.Length || matches.Length != 1)
            throw UnsupportedWorksheetEdit("worksheet title metadata");
        var worksheetGroup = matches[0];
        if (destination is { } movedTo)
        {
            var existing = entries[worksheetGroup.Start + editedIndex];
            var neighbor = entries[worksheetGroup.Start + movedTo];
            existing.Remove();
            if (movedTo < editedIndex)
                neighbor.AddBeforeSelf(existing);
            else
                neighbor.AddAfterSelf(existing);
        }
        else if (editedIndex < 0 || duplicating)
        {
            var afterIndex = duplicating ? editedIndex : worksheetGroup.Length - 1;
            entries[worksheetGroup.Start + afterIndex].AddAfterSelf(new XElement(vt + "lpstr", newName));
            SetGroupLength(worksheetGroup.Count, worksheetGroup.Length + 1);
        }
        else
        {
            var title = entries[worksheetGroup.Start + editedIndex];
            if (newName is null)
            {
                title.Remove();
                SetGroupLength(worksheetGroup.Count, worksheetGroup.Length - 1);
            }
            else
                title.Value = newName;

            // Excel also lists some sheet-local names, such as Print_Area, as part titles.
            foreach (var group in groups.Where(group => group.Start != worksheetGroup.Start))
            {
                var length = group.Length;
                foreach (var entry in entries.Skip(group.Start).Take(group.Length))
                {
                    if (!entry.Value.Contains('!'))
                        continue;
                    var matched = false;
                    var updated = RewriteWorksheetReference(entry.Value, sheet =>
                    {
                        if (!sheet.Equals(sheets[editedIndex], StringComparison.OrdinalIgnoreCase))
                            return null;
                        matched = true;
                        return newName;
                    });
                    if (!matched)
                        continue;
                    if (newName is null)
                    {
                        entry.Remove();
                        length--;
                    }
                    else
                        entry.Value = updated;
                }
                if (length != group.Length)
                    SetGroupLength(group.Count, length);
            }
        }

        titleVector.SetAttributeValue("size", titleVector.Elements().Count());
        return true;

        static void SetGroupLength(XElement count, int length) =>
            count.Value = length.ToString(CultureInfo.InvariantCulture);
    }

    private static string RewriteWorksheetReference(string formula, Func<string, string?> rename)
    {
        try
        {
            return ExcelFormula.RewriteWorksheetQualifiers(formula, rename);
        }
        catch (ArgumentException error)
        {
            throw InputError("Open this workbook in Excel to edit complex worksheet references safely.", error);
        }
    }

    private static InvalidDataException UnsupportedWorksheetEdit(string feature) =>
        InputError($"Open this workbook in Excel to edit {feature} safely.");
}
