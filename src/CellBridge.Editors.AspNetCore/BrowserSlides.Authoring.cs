using System.Text.Json.Serialization;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserSlideEdit(string Kind, [property: JsonRequired] int Slide, int? Shape = null,
    double? X = null, double? Y = null, double? Width = null, double? Height = null, string? Type = null,
    string? Text = null, string? Data = null, string? Color = null, int Row = 0, int Column = 0, int Rows = 1,
    int Columns = 1, int? Target = null);

internal static partial class BrowserSlides
{
    internal static MemoryStream Author(Stream input, BrowserSlideEdit edit) =>
        WithPackage(input, deck => deck.Author(edit));

    private sealed partial class Deck
    {
        internal MemoryStream Author(BrowserSlideEdit edit)
        {
            if (_locked)
                throw new InvalidDataException("Open this protected or signed presentation in PowerPoint to edit it.");
            if (string.IsNullOrWhiteSpace(edit.Kind))
                throw new InvalidDataException("Choose a supported presentation edit.");

            var slideEdit = edit.Kind.StartsWith("slide", StringComparison.Ordinal);
            if (!slideEdit && (uint)edit.Slide >= (uint)_slides.Count)
                throw new InvalidDataException("Choose a slide in this presentation.");

            if (slideEdit)
                EditSlide(edit);
            else if (edit.Kind.StartsWith("table", StringComparison.Ordinal))
                EditTable(edit);
            else
                EditObject(edit);

            if (_changes.Count == 0 && _removedSlideParts.Count == 0 && _addedObjectMedia is null)
                return _zip.UnchangedForEditor();
            ReadSlides(fingerprint: null);
            return _zip.RewriteForEditor(_changes, _removedSlideParts, Limits, _budget, _addedObjectMedia);
        }
    }
}
