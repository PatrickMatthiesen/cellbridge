using System.Xml;
using CellBridge.Client.PowerPoint;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private const int MaxNotesCharacters = 32_767;

    private sealed partial class Deck
    {
        private HashSet<uint>? _slidesWithSharedNotes;

        private PowerPointPackage? OpenNotesPackage()
        {
            if (P.NamespaceName != Transitional + "presentationml/2006/main")
                return null;
            try
            {
                var package = new PowerPointPackage(_zip, _budget, Limits.MaxXmlDepth);
                if (string.Equals(package.PresentationPart, _presentationPath, StringComparison.OrdinalIgnoreCase))
                    return package;
                package.Dispose();
            }
            catch (Exception error) when (UnsupportedNotes(error))
            {
                // The canvas can still be projected when the notes package cannot be read safely.
            }
            return null;
        }

        private BrowserSlideNotes? ReadSpeakerNotes(PowerPointPackage? package, uint slideId)
        {
            if (package is null)
                return null;
            try
            {
                _slidesWithSharedNotes ??= _slides.SelectMany(slide =>
                        (slide.Part?.GetPartsOfType<NotesSlidePart>() ?? []).Select(notes => (slide.Id, Path: PartPath(notes))))
                    .GroupBy(notes => notes.Path, StringComparer.OrdinalIgnoreCase)
                    .Where(parts => parts.Skip(1).Any())
                    .SelectMany(parts => parts.Select(notes => notes.Id)).ToHashSet();
                if (_slidesWithSharedNotes.Contains(slideId))
                    return null;
                var (text, readOnly) = package.ReadSlideNotesForEditor(slideId);
                if (text.Length > MaxNotesCharacters)
                    return null;
                return new BrowserSlideNotes(text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n'),
                    readOnly);
            }
            catch (Exception error) when (UnsupportedNotes(error))
            {
                return null;
            }
        }

        private MemoryStream EditNotes(BrowserSlideEdit edit)
        {
            if (edit is not { Text.Length: <= MaxNotesCharacters, SlideId: { } slideId, Shape: null,
                    X: null, Y: null, Width: null, Height: null, Type: null, Data: null, Color: null, Row: 0,
                    Column: 0, Rows: 1, Columns: 1, Target: null, Positions: null, ChartPoint: null,
                    ExtraProperties: null or { Count: 0 } })
                throw new InvalidDataException($"Send a slide ID and up to {MaxNotesCharacters:N0} characters of speaker notes.");
            if ((uint)edit.Slide >= (uint)_slides.Count || _slides[edit.Slide].Id != slideId)
                throw new InvalidDataException("The selected slide does not match the speaker notes edit.");

            using var package = OpenNotesPackage();
            if (package is null || ReadSpeakerNotes(package, slideId) is not { ReadOnly: false })
                throw new InvalidDataException("Open this slide in PowerPoint to edit its speaker notes.");
            try
            {
                package.SetSlideNotes(slideId, PowerPointPresentation.NormalizeText(edit.Text!));
                return package.SaveNotesForEditor(Limits);
            }
            catch (InvalidOperationException error)
            {
                throw new InvalidDataException("Open this slide in PowerPoint to edit its speaker notes.", error);
            }
            catch (XmlException error)
            {
                throw new InvalidDataException("The speaker notes contain a character PowerPoint cannot store.", error);
            }
        }

        private static bool UnsupportedNotes(Exception error) => error is InvalidDataException or XmlException or IOException or
            ArgumentException or InvalidOperationException or FormatException or OverflowException or KeyNotFoundException;
    }
}
