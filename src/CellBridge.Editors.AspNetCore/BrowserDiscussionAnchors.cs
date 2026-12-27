using CellBridge.Client.Excel;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserDocumentEndpoints
{
    private static EditorDiscussionAnchor? MakeDiscussionAnchor(DiscussionLocation location, string version, ulong revision,
        string extension, Stream package) => (extension, location) switch
    {
        (".docx", { Paragraph: >= 0 and var paragraph, Sheet: null, Row: null, Column: null, EndRow: null,
            EndColumn: null, Slide: null, Shape: null }) => WordAnchor(package, paragraph, version, revision),
        (".xlsx", { Paragraph: null, Sheet: >= 0 and < BrowserWorkbook.MaxSheets and var sheet, Row: >= 0 and var row,
            Column: >= 0 and var column, EndRow: >= 0 and var endRow, EndColumn: >= 0 and var endColumn, Slide: null,
            Shape: null }) => WorkbookAnchor(package, sheet, row, column, endRow, endColumn, version, revision),
        (".pptx", { Paragraph: null, Sheet: null, Row: null, Column: null, EndRow: null, EndColumn: null,
            Slide: >= 0 and var slide, Shape: null or >= 0 }) => SlideAnchor(package, slide, location.Shape, version, revision),
        _ => null,
    };

    private static EditorDiscussionAnchor? WordAnchor(Stream package, int source, string version, ulong revision)
    {
        var view = BrowserWord.ReadView(package);
        var index = Array.FindIndex(view.Paragraphs, paragraph => paragraph.Source == source);
        if (index < 0 || view.Layout.Blocks.ElementAtOrDefault(source) is { Table: not null } or { Picture: not null } or
            { Chart: not null } or { Reference: not null } or { PageBreak: true }) return null;
        return new(version, revision, $"Paragraph {index + 1}", Paragraph: source);
    }

    private static EditorDiscussionAnchor? WorkbookAnchor(Stream package, int sheet, int row, int column,
        int endRow, int endColumn, string version, ulong revision)
    {
        var grid = BrowserWorkbook.Grid;
        if (endRow < row || endColumn < column || endRow >= grid.End.Row || endColumn >= grid.End.Column) return null;
        var name = BrowserWorkbook.DiscussionSheetName(package, sheet);
        if (name is null) return null;
        var start = new CellAddress(row + 1, column + 1);
        var end = new CellAddress(endRow + 1, endColumn + 1);
        var range = start == end ? start.ToString() : $"{start}:{end}";
        return new(version, revision, $"{name}!{range}", Sheet: sheet, Row: row, Column: column,
            EndRow: endRow, EndColumn: endColumn);
    }

    private static EditorDiscussionAnchor? SlideAnchor(Stream package, int slide, int? shape, string version, ulong revision)
    {
        var deck = BrowserSlides.Read(package);
        if (slide >= deck.Slides.Length || shape is { } n &&
            (n >= deck.Slides[slide].Shapes.Length || deck.Slides[slide].Shapes[n].Id <= 0)) return null;
        var label = shape is { } number ? $"Slide {slide + 1}, object {number + 1}" : $"Slide {slide + 1}";
        return new(version, revision, label, Slide: slide, Shape: shape);
    }

    private sealed record DiscussionLocation(int? Paragraph, int? Sheet, int? Row, int? Column,
        int? EndRow, int? EndColumn, int? Slide, int? Shape);
}

internal static partial class BrowserWorkbook
{
    internal static string? DiscussionSheetName(Stream package, int index) => WithWorkbook(package, workbook =>
    {
        var sheets = workbook.VisibleWorksheets(MaxSheets);
        return index < sheets.Count ? sheets[index].Name : null;
    });
}
