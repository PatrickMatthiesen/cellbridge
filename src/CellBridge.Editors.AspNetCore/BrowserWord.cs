using System.Text.Json.Serialization;
using CellBridge.Client.Word;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserParagraph(int? Source, string Style, string Align, BrowserRun[] Runs, bool ReadOnly = false,
    string? List = null, string? ReadOnlyReason = null, double? LineSpacing = null, string? LineRule = null,
    [property: JsonNumberHandling(JsonNumberHandling.Strict)] int? LineTwips = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] WordParagraphSettings? Settings = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    WordParagraphSettingLocks SettingLocks = WordParagraphSettingLocks.None,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull),
        JsonNumberHandling(JsonNumberHandling.Strict)] int? SplitFrom = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] WordNoteAnchorProjection[]? NoteAnchors = null);
internal sealed record BrowserRun(string Text, bool Bold = false, bool Italic = false, bool Underline = false, bool Strike = false,
    string? Font = null, double? Size = null, string? Color = null, int? SourceRun = null, string? Highlight = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Link = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? VerticalAlign = null);

internal static partial class BrowserWord
{
    internal static BrowserParagraph[] Read(Stream input) => Array.ConvertAll(WordEditingPackage.Read(input), ToBrowser);

    internal static MemoryStream Apply(Stream input, BrowserParagraph[] paragraphs) =>
        WordEditingPackage.Apply(input, paragraphs is null ? null! : Array.ConvertAll(paragraphs, ToProjection));

    private static BrowserParagraph ToBrowser(WordParagraphProjection paragraph) =>
        new(paragraph.Source, paragraph.Style, paragraph.Align, Array.ConvertAll(paragraph.Runs, ToBrowser),
            paragraph.ReadOnly, paragraph.List, paragraph.Restriction switch
            {
                WordProjectionRestriction.Table => "Select a table cell in Editing mode for available text and layout controls.",
                WordProjectionRestriction.UnsupportedRevisions =>
                    "This paragraph contains tracked changes. Use any available review actions or open it in Word.",
                WordProjectionRestriction.UnsupportedContent =>
                    "This content uses Word features the browser can't edit. Open it in Word to make changes.",
                WordProjectionRestriction.TrackedChanges => "Use the review controls to edit tracked changes in this paragraph.",
                WordProjectionRestriction.Comments => "This paragraph contains comments.",
                _ => null
            }, paragraph.LineSpacing, paragraph.LineRule, paragraph.LineTwips, paragraph.Settings, paragraph.SettingLocks,
            NoteAnchors: paragraph.NoteAnchors);

    private static BrowserRun ToBrowser(WordRunProjection run) =>
        new(run.Text, run.Bold, run.Italic, run.Underline, run.Strike, run.Font, run.Size, run.Color, run.SourceRun, run.Highlight,
            run.Link, run.VerticalAlign);

    private static WordParagraphProjection ToProjection(BrowserParagraph? paragraph) => paragraph is null ? null!
        : new(paragraph.Source, paragraph.Style, paragraph.Align,
            paragraph.Runs is null ? null! : Array.ConvertAll(paragraph.Runs, ToProjection), paragraph.ReadOnly, paragraph.List,
            LineSpacing: paragraph.LineSpacing, LineRule: paragraph.LineRule, LineTwips: paragraph.LineTwips,
            Settings: paragraph.Settings, SplitFrom: paragraph.SplitFrom, NoteAnchors: paragraph.NoteAnchors);

    private static WordRunProjection ToProjection(BrowserRun? run) => run is null ? null!
        : new(run.Text, run.Bold, run.Italic, run.Underline, run.Strike, run.Font, run.Size, run.Color, run.SourceRun, run.Highlight,
            run.Link, run.VerticalAlign);
}
