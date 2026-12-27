using System.Text.Json.Serialization;
using System.Xml.Linq;

namespace CellBridge.Client.Word;

internal sealed record WordObjectEdit([property: JsonRequired] int Source, int? TableParagraph = null,
    string? Text = null, double? Width = null, double? Height = null, string? Alt = null, string? Data = null,
    WordRunProjection[]? Runs = null, string? Name = null, string? Alignment = null, bool Delete = false);

internal static partial class WordEditingPackage
{
    internal static MemoryStream EditObject(Stream input, WordObjectEdit edit)
    {
        var (output, read) = PrepareObjectEdit(input, edit);
        if (read is null) return output;
        try
        {
            read(null);
            output.Position = 0;
            return output;
        }
        catch
        {
            output.Dispose();
            throw;
        }
    }

    internal static (MemoryStream Package, Func<Action<string?>?, WordEditingView>? Read) PrepareObjectEdit(
        Stream input, WordObjectEdit edit)
    {
        HashSet<(int Source, int Paragraph)>? pictures = null;
        var output = WithProjectionDocument(input, document => document.EditObject(edit, out pictures), LayoutMode.ObjectEdit);
        if (pictures is null) return (output, null);
        return (output, appendStructure =>
        {
            var view = ReadView(output, appendStructure);
            if (!Document.KeepsPicturesVisible(view.Layout.Blocks, edit, pictures))
                throw new InvalidDataException("This replacement exceeds the browser's Word picture display limits.");
            return view;
        });
    }

    private sealed partial class Document
    {
        private const string ObjectTargetError = "Choose a current Word table paragraph or inline picture that can be edited.";

        internal MemoryStream EditObject(WordObjectEdit edit, out HashSet<(int Source, int Paragraph)>? pictures)
        {
            pictures = null;
            if (_locked)
                throw new InvalidDataException("Open this protected or signed document in Word to edit it.");
            if (_trackChanges)
                throw new InvalidDataException("Use suggestions when Word Track Changes is on.");
            if ((uint)edit.Source >= (uint)_blocks.Length || edit.TableParagraph < 0)
                throw new InvalidDataException(ObjectTargetError);

            var changePicture = edit.Width is not null || edit.Height is not null || edit.Alt is not null ||
                edit.Data is not null || edit.Name is not null || edit.Alignment is not null;
            var changeTable = edit.Text is not null || edit.Runs is not null;
            if (edit.Delete ? changePicture || changeTable || edit.TableParagraph is not null :
                changeTable == changePicture || changeTable &&
                (edit.TableParagraph is null || edit.Text is not null && edit.Runs is not null))
                throw new InvalidDataException("Send table paragraph text, formatted table runs, picture properties, or a picture deletion separately.");
            if (edit.Text is { } text && (text.Length > MaxTableText || !IsXmlText(text)))
                throw new InvalidDataException("Use valid Word table text with no more than 32,768 characters.");
            if (!ValidPictureSize(edit.Width) || !ValidPictureSize(edit.Height))
                throw new InvalidDataException("Use picture dimensions between 1 and 1440 points.");
            if (edit.Alt is { } alt && (alt.Length > MaxPictureAltLength || !IsXmlText(alt)))
                throw new InvalidDataException("Use valid picture alternative text with no more than 256 characters.");
            if (edit.Name is { } name && (name.Length > MaxPictureNameLength || string.IsNullOrWhiteSpace(name) || !IsXmlText(name)))
                throw new InvalidDataException("Use a picture name between 1 and 256 characters.");
            if (edit.Alignment is not (null or "left" or "center" or "right"))
                throw new InvalidDataException("Choose left, center or right Word picture alignment.");

            var block = _blocks[edit.Source];
            var (layout, tableBudget, remainingText, originalText) = ProjectObjectLayout(edit.Source);
            var target = block;
            var picture = layout.Picture;
            if (edit.TableParagraph is { } ordinal)
            {
                var paragraph = FindTableParagraph(layout.Table, ordinal);
                if (paragraph is null || edit.Text is not null && !paragraph.CanEditText ||
                    edit.Runs is not null && !paragraph.CanEditRuns)
                    throw new InvalidDataException(ObjectTargetError);
                target = NestedTableBlocks(block).Where(child => child.Name == W("p")).ElementAtOrDefault(ordinal)
                    ?? throw new InvalidDataException(ObjectTargetError);
                picture = paragraph.Picture;
            }

            if (changeTable)
            {
                var originalBudget = tableBudget;
                TryChargeTableLayout(block, ReadDisplayText(block)!, ref originalBudget);
                var changed = edit.Runs is { } runs ? ReplaceTableRuns(target, runs) :
                    ReplaceTableText(target, NormalizeLineBreaks(edit.Text!));
                if (!changed)
                    return _zip.UnchangedForEditor();
                // Only this table's text and element counts changed. Reuse its original budget in document order.
                var display = ReadDisplayText(block);
                var remainingRuns = 1;
                remainingText += originalText;
                CountRun(new WordRunProjection(display ?? "Table"), ref remainingRuns, ref remainingText);
                if (display is null || FindTableParagraph(ReadTableLayout(block, display, ref tableBudget),
                    edit.TableParagraph!.Value) is not { CanEditText: true } updated || edit.Runs is not null && !updated.CanEditRuns)
                    throw new InvalidDataException(TableSizeError);
                KeepFollowingTableLayouts(edit.Source + 1, originalBudget, tableBudget);
            }
            else
            {
                if (picture is not { CanEdit: true } || !_pictureLayouts.TryGetValue(target, out var indexed) ||
                    indexed.EditTarget is not { } pictureTarget)
                    throw new InvalidDataException(ObjectTargetError);
                if (edit.Delete)
                {
                    if (!picture.CanDelete)
                        throw new InvalidDataException(ObjectTargetError);
                    return DeletePicture(pictureTarget);
                }
                if (edit.Data is { } data)
                {
                    var layouts = new WordBlockLayout[_blocks.Length];
                    Project(layouts: layouts);
                    pictures = PictureLocations(layouts);
                    return ReplacePicture(edit, pictureTarget, data);
                }
                if (!EditPicture(pictureTarget, edit))
                    return _zip.UnchangedForEditor();
            }
            return SaveDocumentForEditor();
        }

        private (WordBlockLayout Layout, TableLayoutBudget Budget, int RemainingText, int OriginalText) ProjectObjectLayout(int source)
        {
            var ranges = BlockRanges;
            var budget = new TableLayoutBudget();
            var targetBudget = budget;
            var remainingRuns = MaxRuns;
            var remainingText = MaxText;
            var originalText = 0;
            var layout = new WordBlockLayout();
            var tableName = W("tbl");
            var targetIsTable = _blocks[source].Name == tableName;
            for (var index = 0; index < _blocks.Length; index++)
            {
                var block = _blocks[index];
                var range = ranges[index];
                var paragraph = ProjectBlock(index, range, out var display);
                if (targetIsTable && range.Isolated && index <= source && block.Name == tableName && display is not null)
                {
                    if (index == source)
                    {
                        targetBudget = budget;
                        originalText = display.Length;
                        layout = new(Table: ReadTableLayout(block, display, ref budget));
                    }
                    else
                    {
                        // Earlier tables consume the same budget even when their layout would fail.
                        TryChargeTableLayout(block, display, ref budget);
                    }
                }
                else if (index == source && range.Isolated && block.Name == W("p") &&
                    paragraph.Restriction == WordProjectionRestriction.UnsupportedContent)
                {
                    layout = new(Picture: ReadPictureLayout(block));
                }
                foreach (var run in paragraph.Runs)
                    CountRun(run, ref remainingRuns, ref remainingText);
            }
            return (layout, targetBudget, remainingText, originalText);
        }

        private static WordTableParagraph? FindTableParagraph(WordTableLayout? table, int ordinal) =>
            table?.SelfAndDescendants().SelectMany(item => item.Cells()).SelectMany(cell => cell.Paragraphs)
                .SingleOrDefault(paragraph => paragraph.TableParagraph == ordinal);

        private static bool ValidPictureSize(double? points) => points is null or (>= 1 and <= MaxPicturePoints);

        private bool EditPicture(PictureEditTarget target, WordObjectEdit edit)
        {
            var changed = false;
            if (edit.Width is { } width)
                SetSize("cx", width);
            if (edit.Height is { } height)
                SetSize("cy", height);
            if (edit.Alt is { } alt)
            {
                SetAttribute(target.Properties, "descr", alt);
                SetAttribute(target.PictureProperties, "descr", alt);
            }
            if (edit.Name is { } name)
            {
                // Some producers store the source filename on the nested picture.
                if ((string?)target.PictureProperties.Attribute("name") == (string?)target.Properties.Attribute("name"))
                    SetAttribute(target.PictureProperties, "name", name);
                SetAttribute(target.Properties, "name", name);
            }
            if (edit.Alignment is { } alignment)
            {
                var paragraph = target.Run.Parent!;
                var properties = paragraph.Element(W("pPr"));
                if (ReadAlignment(properties, ParagraphStyleId(properties)) != alignment)
                {
                    GetOrAddLayoutProperty(properties ?? AddParagraphProperties(paragraph), "jc")
                        .SetAttributeValue(W("val"), NativeAlignment(alignment));
                    changed = true;
                }
            }
            return changed;

            void SetAttribute(XElement element, string attribute, string value)
            {
                if ((string?)element.Attribute(attribute) == value)
                    return;
                element.SetAttributeValue(attribute, value);
                changed = true;
            }

            void SetSize(string name, double points)
            {
                var emus = (int)Math.Round(points * EmusPerPoint, MidpointRounding.AwayFromZero);
                if ((int?)target.Extent.Attribute(name) == emus)
                    return;
                target.Extent.SetAttributeValue(name, emus);
                target.ShapeExtent?.SetAttributeValue(name, emus);
                changed = true;
            }
        }

        private bool ReplaceTableText(XElement paragraph, string text)
        {
            var runs = paragraph.Elements(W("r")).Select(run => (Element: run, Text: ReadRun(run, 0)!.Text)).ToArray();
            var before = string.Concat(runs.Select(run => run.Text));
            if (before == text)
                return false;
            if (before.Length == 0)
            {
                if (runs.Length == 0)
                    paragraph.Add(new XElement(W("r"), TextElements(text)));
                else
                    ReplaceRunText(runs[0].Element, runs[0].Element.Element(W("rPr")), text);
                return true;
            }

            var start = 0;
            while (start < before.Length && start < text.Length && before[start] == text[start])
                start++;
            if (SplitsSurrogate(before, start) || SplitsSurrogate(text, start))
                start--;
            var oldEnd = before.Length;
            var newEnd = text.Length;
            while (oldEnd > start && newEnd > start && before[oldEnd - 1] == text[newEnd - 1])
            {
                oldEnd--;
                newEnd--;
            }
            if (SplitsSurrogate(before, oldEnd) || SplitsSurrogate(text, newEnd))
            {
                oldEnd++;
                newEnd++;
            }

            var offset = 0;
            var next = start;
            foreach (var run in runs)
            {
                var end = offset + run.Text.Length;
                // Insertions at a run boundary use the formatting of the preceding text, when present.
                var affected = run.Text.Length > 0 && (start == oldEnd
                    ? next < newEnd && offset <= start && end >= start
                    : offset < oldEnd && end > start);
                if (affected)
                {
                    var left = Math.Max(0, start - offset);
                    var right = Math.Min(run.Text.Length, oldEnd - offset);
                    var until = end >= oldEnd ? newEnd : Math.Min(newEnd, next + right - left);
                    if (SplitsSurrogate(text, until))
                        until++;
                    var updated = string.Concat(run.Text.AsSpan(0, left), text.AsSpan(next, until - next),
                        run.Text.AsSpan(right));
                    if (updated != run.Text)
                        ReplaceRunText(run.Element, run.Element.Element(W("rPr")), updated);
                    next = until;
                }
                offset = end;
            }
            return true;
        }
    }
}
