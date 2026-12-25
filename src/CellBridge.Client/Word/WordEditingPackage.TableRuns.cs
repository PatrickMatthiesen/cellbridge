using System.Xml.Linq;

namespace CellBridge.Client.Word;

internal static partial class WordEditingPackage
{
    private sealed partial class Document
    {
        private bool ReplaceTableRuns(XElement paragraph, WordRunProjection[] runs)
        {
            if (runs.Length > MaxTableElements)
                throw new InvalidDataException(TableSizeError);

            // Include empty runs in the source ordinals even though they are absent from the layout.
            var original = paragraph.Elements(W("r")).Select((run, index) => ReadRun(run, index)!).ToArray();
            var replacement = new List<WordRunProjection>(runs.Length);
            var remainingText = MaxTableText;
            foreach (var run in runs)
            {
                if (run?.Text is null || run.Text.Length > remainingText || !IsXmlText(run.Text))
                    throw new InvalidDataException("Use valid Word table text with no more than 32,768 characters.");
                if (run.Link is not null)
                    throw new InvalidDataException("Word table run edits do not support hyperlinks.");
                if (run.SourceRun is int index && (uint)index >= (uint)original.Length)
                    throw new InvalidDataException("Keep the original run indices within their source table paragraph.");
                ValidateRunFormatting(run);
                remainingText -= run.Text.Length;
                if (run.Text.Length != 0)
                    replacement.Add(run with
                    {
                        Text = NormalizeLineBreaks(run.Text),
                        Color = run.Color?.ToLowerInvariant(),
                        Highlight = run.Highlight ?? (run.SourceRun is int source ? original[source].Highlight : null)
                    });
            }
            return EditRuns(paragraph, original, replacement.ToArray());
        }
    }
}
