using System.Text.Json;
using System.Text.Json.Serialization;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserSlideEdit(string Kind,
    [property: JsonRequired, JsonNumberHandling(JsonNumberHandling.Strict)] int Slide,
    [property: JsonNumberHandling(JsonNumberHandling.Strict)] int? Shape = null,
    double? X = null, double? Y = null, double? Width = null, double? Height = null, string? Type = null,
    string? Text = null, string? Data = null, string? Color = null, int Row = 0, int Column = 0, int Rows = 1,
    int Columns = 1, int? Target = null, BrowserSlideObjectPosition?[]? Positions = null,
    BrowserSlideChartPoint? ChartPoint = null,
    [property: JsonNumberHandling(JsonNumberHandling.Strict)] uint? SlideId = null,
    [property: JsonNumberHandling(JsonNumberHandling.Strict)] double? CornerRadius = null,
    [property: JsonNumberHandling(JsonNumberHandling.Strict)] double? Rotation = null,
    BrowserSlideFormat? TableFormat = null, BrowserSlideChartLabel? ChartLabel = null, BrowserSlideLineStyle? LineStyle = null,
    BrowserSlideTextBoxEdit? TextBox = null, BrowserSlideChartSeriesEdit? ChartSeries = null, BrowserSlideCrop? Crop = null,
    BrowserSlideGradient? Gradient = null, BrowserSlideChartInsert? Chart = null,
    BrowserSlideLineEndpoint? LineEndpoint = null, string? LineFlip = null)
{
    [JsonExtensionData]
    public Dictionary<string, JsonElement>? ExtraProperties { get; init; }
}

[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
[JsonNumberHandling(JsonNumberHandling.Strict)]
internal sealed record BrowserSlideObjectPosition([property: JsonRequired] int Shape,
    [property: JsonRequired] double X, [property: JsonRequired] double Y);

[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
[JsonNumberHandling(JsonNumberHandling.Strict)]
internal sealed record BrowserSlideChartPoint([property: JsonRequired] uint SlideId,
    [property: JsonRequired] int Series, [property: JsonRequired] int Point,
    [property: JsonRequired] double Expected, [property: JsonRequired] double Value);

internal static partial class BrowserSlides
{
    internal static MemoryStream Author(Stream input, BrowserSlideEdit edit) =>
        WithPackage(input, deck => deck.Author(edit, validateProjection: true));

    internal static MemoryStream AuthorForSave(Stream input, BrowserSlideEdit edit) =>
        WithPackage(input, deck => deck.Author(edit, validateProjection: false));

    private sealed partial class Deck
    {
        internal MemoryStream Author(BrowserSlideEdit edit, bool validateProjection)
        {
            if (_locked)
                throw new InvalidDataException("Open this protected or signed presentation in PowerPoint to edit it.");
            if (string.IsNullOrWhiteSpace(edit.Kind))
                throw new InvalidDataException("Choose a supported presentation edit.");
            if (edit.Positions is not null && edit.Kind != "moveObjects")
                throw new InvalidDataException("Use positions only with a multi-object move.");
            if (edit.ChartPoint is not null && edit.Kind != "chartPoint")
                throw new InvalidDataException("Use chartPoint only with a chart point edit.");
            if (edit.ChartLabel is not null && edit.Kind != "chartLabel")
                throw new InvalidDataException("Use chartLabel only with a chart label edit.");
            if (edit.ChartSeries is not null && edit.Kind != "chartSeries")
                throw new InvalidDataException("Use chartSeries only with a chart series edit.");
            if (edit.Chart is not null && edit.Kind != "insertChart")
                throw new InvalidDataException("Use chart only when inserting a chart.");
            if (edit.TableFormat is not null && edit.Kind != "tableTextFormat")
                throw new InvalidDataException("Use tableFormat only with a table text format edit.");
            if (edit.LineStyle is not null && edit.Kind != "lineStyle")
                throw new InvalidDataException("Use lineStyle only with a line style edit.");
            if (edit.LineEndpoint is not null && edit.Kind != "lineEndpoint")
                throw new InvalidDataException("Use lineEndpoint only when moving a straight line endpoint.");
            if (edit.LineFlip is not null && (edit.Kind != "insertShape" || !IsLineInsertType(edit.Type)))
                throw new InvalidDataException("Use lineFlip only when inserting a straight line.");
            if (edit.TextBox is not null && edit.Kind != "textBox")
                throw new InvalidDataException("Use textBox only with a text box edit.");
            if (edit.CornerRadius is not null && edit.Kind != "cornerRadius")
                throw new InvalidDataException("Use cornerRadius only with a corner radius edit.");
            if (edit.Rotation is not null && edit.Kind != "rotate")
                throw new InvalidDataException("Use rotation only with a rotation edit.");
            if (edit.Crop is not null && edit.Kind != "pictureCrop")
                throw new InvalidDataException("Use crop only when cropping a picture.");
            if (edit.Gradient is not null && edit.Kind != "shapeGradient")
                throw new InvalidDataException("Use gradient only when changing a shape's fill.");
            if (edit.Kind == "slideNotes")
                return EditNotes(edit);
            var tableLayout = edit is { SlideId: not null, Type: "table" } &&
                edit.Kind is "transform" or "tableRowHeight" or "tableColumnWidth" or "tableFill" or "tableBorder" or
                    "tableInsertRow" or "tableInsertColumn" or "tableDeleteRow" or "tableDeleteColumn" or "tableMerge" or "tableSplit";
            var drawingEdit = edit.Kind is "shapeGradient" or "flip";
            if (edit.SlideId is not null && !drawingEdit && !tableLayout &&
                edit.Kind is not ("separateTableObjects" or "renameSection" or "insertChart" or "themeColors"))
                throw new InvalidDataException("This edit does not accept a slide ID.");

            var slideEdit = edit.Kind.StartsWith("slide", StringComparison.Ordinal);
            if (!slideEdit && (uint)edit.Slide >= (uint)_slides.Count)
                throw new InvalidDataException("Choose a slide in this presentation.");
            if (drawingEdit && edit.SlideId != _slides[edit.Slide].Id)
                throw new InvalidDataException("Select the object on the current slide and try again.");

            if (edit.Kind == "chartPoint")
                return EditChartPoint(_slides[edit.Slide], edit);
            if (edit.Kind == "chartLabel")
                return EditChartLabel(_slides[edit.Slide], edit);
            if (edit.Kind == "chartSeries")
                return EditChartSeries(edit);
            if (edit.Kind == "insertChart")
                InsertChart(_slides[edit.Slide], edit);
            else if (edit.Kind == "themeColors")
                ChangeThemeColors(edit);
            else if (edit.Kind == "slideLayout")
                ChangeSlideLayout(edit);
            else if (edit.Kind == "renameSection")
                RenameSlideSection(edit);
            else if (edit.Kind == "separateTableObjects")
                SeparateTableObjects(_slides[edit.Slide], edit);
            else if (slideEdit)
                EditSlide(edit);
            else if (tableLayout || edit.Kind.StartsWith("table", StringComparison.Ordinal))
                EditTable(edit);
            else if (edit.Kind is "shapeText" or "textBox")
                EditShapeText(_slides[edit.Slide], edit);
            else if (edit.Kind is "pictureCrop" or "pictureAlt" or "replaceImage")
                EditPicture(_slides[edit.Slide], edit);
            else
                EditObject(edit);

            if (_changes.Count == 0 && _removedSlideParts.Count == 0 && _addedObjectMedia is null)
                return _zip.UnchangedForEditor();
            if (validateProjection)
                ReadSlides(fingerprint: null);
            return _zip.RewriteForEditor(_changes, _removedSlideParts, Limits, _budget, _addedObjectMedia,
                additionalParts: _addedChartWorkbooks);
        }
    }
}
