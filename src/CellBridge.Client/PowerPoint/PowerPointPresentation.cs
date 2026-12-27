using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.PowerPoint;

public sealed record PowerPointShape(uint Id, string Name, string? Text);

/// <summary>A slide identified by its presentation slide ID, in presentation order.</summary>
public sealed record PowerPointSlide(uint Id, IReadOnlyList<PowerPointShape> Shapes, string? Notes)
{
    /// <summary>The zero-based position of the slide.</summary>
    public int Position { get; init; }
}

public sealed record PowerPointSlideChange(uint SlideId, PowerPointSlide? Before, PowerPointSlide? After);

public abstract record PowerPointEdit;
public sealed record PowerPointSetShapeText(uint SlideId, uint ShapeId, string Text) : PowerPointEdit;
public sealed record PowerPointSetSlideNotes(uint SlideId, string Text) : PowerPointEdit;
public sealed record PowerPointAddSlide(uint? LayoutFromSlideId = null) : PowerPointEdit;
public sealed record PowerPointDeleteSlide(uint SlideId) : PowerPointEdit;

public sealed record PowerPointMergeResult(PowerPointPresentation? Presentation, uint? AddedSlideId, string? Conflict)
{
    public bool Succeeded => Presentation is not null;
}

/// <summary>Reads and edits an OOXML presentation package in memory.</summary>
public sealed class PowerPointPresentation
{
    private sealed class Revision(RawOfficeZip.Snapshot snapshot)
    {
        internal readonly RawOfficeZip.Snapshot Snapshot = snapshot;
        internal long ProjectionBytes = long.MaxValue;
        internal IReadOnlyList<PowerPointSlide>? Slides;
        internal Dictionary<uint, PowerPointSlide>? SlidesById;
        internal PowerPointSlide? LastSlide;
        internal bool? ReadOnly;
    }

    private Revision _revision;
    internal RawOfficeZip.Snapshot Snapshot => _revision.Snapshot;

    private PowerPointPresentation(RawOfficeZip.Snapshot snapshot) => _revision = new(snapshot);

    public static PowerPointPresentation Open(byte[] package)
    {
        ArgumentNullException.ThrowIfNull(package);
        PowerPointPackage.CheckSize(package);
        return OpenSnapshot(new(package.ToArray()));
    }

    internal static PowerPointPresentation OpenSnapshot(RawOfficeZip.Snapshot snapshot)
    {
        var model = new PowerPointPresentation(snapshot);
        using var raw = new PowerPointPackage(model.Snapshot);
        ValidatePackage(snapshot.Bytes, raw);
        return model;
    }

    // Slides are projected lazily. Reserve the model, revision and collection headers
    // now, then admit either the complete list or a single slide within the remainder.
    internal bool TryCache(long available)
    {
        _revision.ProjectionBytes = available - 512;
        return _revision.ProjectionBytes >= 0;
    }

    private static long SlideBytes(PowerPointSlide slide)
    {
        // Include records, immutable list nodes, string headers, UTF-16 payloads
        // and space for the optional slide ID dictionary.
        var bytes = 384L + 2L * (slide.Notes?.Length ?? 0);
        foreach (var shape in slide.Shapes)
            bytes += 192L + 2L * (shape.Name.Length + (shape.Text?.Length ?? 0));
        return bytes;
    }

    internal static void ValidatePackage(byte[] bytes, PowerPointPackage raw)
    {
        using var stream = new MemoryStream(bytes, writable: false);
        using var document = PresentationDocument.Open(stream, false, new OpenSettings
        {
            MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(
                MarkupCompatibilityProcessMode.NoProcess, FileFormatVersions.Office2007),
        });
        if (document.DocumentType != PresentationDocumentType.Presentation ||
            document.PresentationPart?.Uri.OriginalString != "/" + raw.PresentationPart)
            throw new InvalidDataException("The package must be a .pptx presentation.");
    }

    public byte[] ToArray() => Snapshot.Bytes.ToArray();

    public IReadOnlyList<PowerPointSlide> ListSlides()
    {
        var checkProtection = false;
        return Read(null, ref checkProtection).Slides!;
    }

    public PowerPointSlide ReadSlide(uint slideId)
    {
        var checkProtection = false;
        return Read(slideId, ref checkProtection).Slide!;
    }

    // Reading one slide must not force validation of the contents of unrelated slides.
    internal (IReadOnlyList<PowerPointSlide>? Slides, PowerPointSlide? Slide) Read(uint? id, ref bool canEdit)
    {
        var revision = _revision;
        lock (revision)
        {
            PowerPointSlide? slide = null;
            if (id is { } slideId)
            {
                if (revision.Slides is { } slides)
                {
                    revision.SlidesById ??= slides.ToDictionary(item => item.Id);
                    revision.SlidesById.TryGetValue(slideId, out slide);
                }
                else if (revision.LastSlide?.Id == slideId)
                    slide = revision.LastSlide;
            }
            if ((id is null ? revision.Slides is null : slide is null) || (canEdit && revision.ReadOnly is null))
            {
                using var package = new PowerPointPackage(revision.Snapshot);
                if (canEdit)
                    canEdit = !(revision.ReadOnly ??= package.IsReadOnly());
                if (id is null && revision.Slides is null)
                {
                    var slides = package.ListSlides();
                    if (revision.ProjectionBytes != long.MaxValue && slides.Sum(SlideBytes) > revision.ProjectionBytes)
                        return (slides, null);
                    revision.Slides = slides;
                    revision.LastSlide = null;
                }
                else if (id.HasValue && slide is null)
                {
                    slide = package.ReadSlide(id.Value);
                    if (revision.ProjectionBytes == long.MaxValue || SlideBytes(slide) <= revision.ProjectionBytes)
                        revision.LastSlide = slide;
                }
            }
            else if (canEdit)
                canEdit = revision.ReadOnly == false;
            return (id is null ? revision.Slides : null, slide);
        }
    }

    private void Save(PowerPointPackage package)
    {
        if (package.HasChanges)
            _revision = new(new(package.Save()));
    }

    public void SetShapeText(uint slideId, uint shapeId, string text)
    {
        text = NormalizeText(text);
        using var package = new PowerPointPackage(Snapshot);
        package.SetShapeText(slideId, shapeId, text);
        Save(package);
    }

    public void SetSlideNotes(uint slideId, string text)
    {
        text = NormalizeText(text);
        using var package = new PowerPointPackage(Snapshot);
        package.SetSlideNotes(slideId, text);
        Save(package);
    }

    /// <summary>Appends a slide using the specified slide's layout, or an available blank layout.</summary>
    public uint AddSlide(uint? layoutFromSlideId = null)
    {
        using var package = new PowerPointPackage(Snapshot);
        var id = package.AddSlide(package.SelectLayout(layoutFromSlideId));
        Save(package);
        return id;
    }

    public void DeleteSlide(uint slideId)
    {
        using var package = new PowerPointPackage(Snapshot);
        package.DeleteSlide(slideId);
        Save(package);
    }

    /// <summary>Reports changes in slide order, shape IDs, names and text, and speaker notes.</summary>
    public IReadOnlyList<PowerPointSlideChange> Diff(PowerPointPresentation latest)
    {
        ArgumentNullException.ThrowIfNull(latest);
        var before = ListSlides().ToDictionary(slide => slide.Id);
        var after = latest.ListSlides().ToDictionary(slide => slide.Id);
        var changes = new List<PowerPointSlideChange>();
        foreach (var id in before.Keys.Concat(after.Keys.Where(id => !before.ContainsKey(id))))
        {
            before.TryGetValue(id, out var previous);
            after.TryGetValue(id, out var next);
            if (previous is null || next is null || previous.Position != next.Position ||
                previous.Notes != next.Notes || !previous.Shapes.SequenceEqual(next.Shapes))
                changes.Add(new(id, previous, next));
        }

        return changes.AsReadOnly();
    }

    /// <summary>Applies an edit based on the original presentation to the latest presentation.</summary>
    public static PowerPointMergeResult Merge(
        PowerPointPresentation original, PowerPointPresentation latest, PowerPointEdit edit)
    {
        ArgumentNullException.ThrowIfNull(original);
        ArgumentNullException.ThrowIfNull(latest);
        ArgumentNullException.ThrowIfNull(edit);
        var currentSnapshot = latest.Snapshot;
        var originalSnapshot = original.Snapshot;
        using var current = new PowerPointPackage(currentSnapshot);
        var samePackage = ReferenceEquals(original, latest) || originalSnapshot.Bytes.AsSpan().SequenceEqual(currentSnapshot.Bytes);
        using var baseline = samePackage ? null : new PowerPointPackage(originalSnapshot);
        uint? addedSlideId = null;
        try
        {
            switch (edit)
            {
                case PowerPointSetShapeText shape:
                    var shapeText = NormalizeText(shape.Text);
                    var currentShape = current.ShapeTarget(shape.SlideId, shape.ShapeId);
                    if (baseline is not null &&
                        !CanUpdate(baseline.ShapeTarget(shape.SlideId, shape.ShapeId), currentShape, shapeText))
                        return Conflict("The shape was replaced or its text changed.");
                    current.SetShapeText(shape.SlideId, shape.ShapeId, shapeText);
                    break;

                case PowerPointSetSlideNotes notes:
                    var notesText = NormalizeText(notes.Text);
                    var currentNotes = current.NotesTarget(notes.SlideId);
                    if (baseline is not null &&
                        !CanUpdate(baseline.NotesTarget(notes.SlideId), currentNotes, notesText))
                        return Conflict("The slide or its speaker notes changed.");
                    current.SetSlideNotes(notes.SlideId, notesText);
                    break;

                case PowerPointAddSlide add:
                    var layout = (baseline ?? current).SelectLayout(add.LayoutFromSlideId);
                    if (baseline is not null &&
                        (!current.HasLayout(layout) || baseline.LayoutFingerprint(layout) != current.LayoutFingerprint(layout) ||
                         (add.LayoutFromSlideId is uint template &&
                          (current.SelectLayout(template) != layout ||
                           baseline.SlideIdentity(template) != current.SlideIdentity(template)))))
                        return Conflict("The selected slide layout changed or was removed.");
                    addedSlideId = current.AddSlide(layout);
                    break;

                case PowerPointDeleteSlide delete:
                    if (baseline is not null &&
                        baseline.SlideFingerprint(delete.SlideId) != current.SlideFingerprint(delete.SlideId))
                        return Conflict("The slide or a part it references changed.");
                    current.DeleteSlide(delete.SlideId);
                    break;

                default:
                    throw new ArgumentException("Unknown PowerPoint edit.", nameof(edit));
            }

            return new(new PowerPointPresentation(current.HasChanges ? new(current.Save()) : currentSnapshot), addedSlideId, null);
        }
        catch (Exception error) when (error is KeyNotFoundException or InvalidOperationException)
        {
            return Conflict(error.Message);
        }
    }

    private static bool CanUpdate(PowerPointPackage.TextTarget original, PowerPointPackage.TextTarget current, string text)
    {
        if (original.SlideIdentity != current.SlideIdentity)
            return false;
        if (original.Identity != current.Identity && !(original.Identity is null && current.Text == text))
            return false;
        return current.Text == text || original.Markup == current.Markup;
    }

    private static PowerPointMergeResult Conflict(string detail) => new(null, null, detail);

    internal static string NormalizeText(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        if (text.Length > PowerPointPackage.MaxTextCharacters)
            throw new ArgumentOutOfRangeException(nameof(text));
        return XmlConvert.VerifyXmlChars(text).Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');
    }
}
