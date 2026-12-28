using System.Xml;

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
    private sealed class Revision(RawOfficeZip.Snapshot snapshot, bool macroReadOnly)
    {
        internal readonly RawOfficeZip.Snapshot Snapshot = snapshot;
        internal readonly bool MacroReadOnly = macroReadOnly;
        internal long ProjectionBytes = long.MaxValue;
        internal IReadOnlyList<PowerPointSlide>? Slides;
        internal Dictionary<uint, PowerPointSlide>? SlidesById;
        internal PowerPointSlide? LastSlide;
        internal bool? ReadOnly;
    }

    private Revision _revision;
    internal RawOfficeZip.Snapshot Snapshot => _revision.Snapshot;
    internal PowerPointPackage OpenPackage()
    {
        var revision = _revision;
        return new(revision.Snapshot, revision.MacroReadOnly);
    }

    private PowerPointPresentation(RawOfficeZip.Snapshot snapshot, bool macroReadOnly) => _revision = new(snapshot, macroReadOnly);

    public static PowerPointPresentation Open(byte[] package)
    {
        ArgumentNullException.ThrowIfNull(package);
        PowerPointPackage.CheckSize(package.LongLength);
        return OpenSnapshot(new(package.ToArray()));
    }

    internal static PowerPointPresentation OpenSnapshot(RawOfficeZip.Snapshot snapshot)
    {
        using var raw = new PowerPointPackage(snapshot);
        raw.ValidatePresentation();
        return new(snapshot, raw.MacroReadOnly);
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
                using var package = new PowerPointPackage(revision.Snapshot, revision.MacroReadOnly);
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
            _revision = new(new(package.Save()), package.MacroReadOnly);
    }

    public void SetShapeText(uint slideId, uint shapeId, string text)
    {
        text = NormalizeText(text);
        using var package = OpenPackage();
        package.SetShapeText(slideId, shapeId, text);
        Save(package);
    }

    public void SetSlideNotes(uint slideId, string text)
    {
        text = NormalizeText(text);
        using var package = OpenPackage();
        package.SetSlideNotes(slideId, text);
        Save(package);
    }

    /// <summary>Appends a slide using the specified slide's layout, or an available blank layout.</summary>
    public uint AddSlide(uint? layoutFromSlideId = null)
    {
        using var package = OpenPackage();
        var id = package.AddSlide(package.SelectLayout(layoutFromSlideId));
        Save(package);
        return id;
    }

    public void DeleteSlide(uint slideId)
    {
        using var package = OpenPackage();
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
        var (presentation, addedSlideId, conflict) = MergeCore(original, latest, edit, current =>
            new PowerPointPresentation(current.HasChanges ? new(current.Save()) : latest.Snapshot, current.MacroReadOnly));
        return new(presentation, addedSlideId, conflict);
    }

    internal static (OfficePackageUpdate? Package, uint? AddedSlideId, string? Conflict) MergeForSession(
        PowerPointPresentation original, PowerPointPresentation latest, PowerPointEdit edit) =>
        MergeCore(original, latest, edit, static current => current.SaveForSession());

    private static (TPackage? Package, uint? AddedSlideId, string? Conflict) MergeCore<TPackage>(
        PowerPointPresentation original, PowerPointPresentation latest, PowerPointEdit edit,
        Func<PowerPointPackage, TPackage> save) where TPackage : class
    {
        ArgumentNullException.ThrowIfNull(original);
        ArgumentNullException.ThrowIfNull(latest);
        ArgumentNullException.ThrowIfNull(edit);
        var currentSnapshot = latest.Snapshot;
        var originalSnapshot = original.Snapshot;
        using var current = latest.OpenPackage();
        var samePackage = originalSnapshot.ContentEquals(currentSnapshot);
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
                        return (null, null, "The shape was replaced or its text changed.");
                    current.SetShapeText(shape.SlideId, shape.ShapeId, shapeText);
                    break;

                case PowerPointSetSlideNotes notes:
                    var notesText = NormalizeText(notes.Text);
                    var currentNotes = current.NotesTarget(notes.SlideId);
                    if (baseline is not null &&
                        !CanUpdate(baseline.NotesTarget(notes.SlideId), currentNotes, notesText))
                        return (null, null, "The slide or its speaker notes changed.");
                    current.SetSlideNotes(notes.SlideId, notesText);
                    break;

                case PowerPointAddSlide add:
                    var layout = (baseline ?? current).SelectLayout(add.LayoutFromSlideId);
                    if (baseline is not null &&
                        (!current.HasLayout(layout) || baseline.LayoutFingerprint(layout) != current.LayoutFingerprint(layout) ||
                         (add.LayoutFromSlideId is uint template &&
                          (current.SelectLayout(template) != layout ||
                           baseline.SlideIdentity(template) != current.SlideIdentity(template)))))
                        return (null, null, "The selected slide layout changed or was removed.");
                    addedSlideId = current.AddSlide(layout);
                    break;

                case PowerPointDeleteSlide delete:
                    if (baseline is not null &&
                        baseline.SlideFingerprint(delete.SlideId) != current.SlideFingerprint(delete.SlideId))
                        return (null, null, "The slide or a part it references changed.");
                    current.DeleteSlide(delete.SlideId);
                    break;

                default:
                    throw new ArgumentException("Unknown PowerPoint edit.", nameof(edit));
            }

            return (save(current), addedSlideId, null);
        }
        catch (Exception error) when (error is KeyNotFoundException or InvalidOperationException)
        {
            return (null, null, error.Message);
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

    internal static string NormalizeText(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        if (text.Length > PowerPointPackage.MaxTextCharacters)
            throw new ArgumentOutOfRangeException(nameof(text));
        return XmlConvert.VerifyXmlChars(text).Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');
    }
}
