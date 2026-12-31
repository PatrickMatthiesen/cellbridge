using System.Text;
using System.Xml;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.AspNetCore;

internal sealed partial class OcsWordXml
{
    private const int XmlLimit = OcsWordDocument.MaxStreamBytes;
    private const string Transitional = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string Strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
    private const string Word2010 = "http://schemas.microsoft.com/office/word/2010/wordml";
    private const string Compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private const string Xml = "http://www.w3.org/XML/1998/namespace";
    private const uint MaxWordId = 0x7FFFFFFF;
    private const uint UnspecifiedTextId = 0x77777777;

    private readonly Source source;
    private readonly string word;
    private readonly Paragraph[] paragraphs;
    private readonly uint[] sourceIds;
    private readonly Prefixes bodyPrefixes;
    private readonly int declarationEnd;
    private readonly int contentStart;
    private readonly int contentEnd;
    private readonly int bodyEnd;
    private readonly string? standalone;
    private readonly OcsWordSection section;
    private readonly SectionMarkup? sectionMarkup;

    private OcsWordXml(Source source, string word, Paragraph[] paragraphs, int declarationEnd, int contentStart, int contentEnd,
        int bodyEnd, string? standalone, OcsWordSection section, SectionMarkup? sectionMarkup,
        Prefixes bodyPrefixes, HashSet<uint> explicitIds)
    {
        this.source = source;
        this.word = word;
        this.paragraphs = paragraphs;
        this.bodyPrefixes = bodyPrefixes;
        sourceIds = new uint[paragraphs.Length];
        uint nextId = 1;
        for (var i = 0; i < paragraphs.Length; i++)
        {
            var id = paragraphs[i].Model.ParagraphId;
            sourceIds[i] = id == 0 ? NextId(explicitIds, ref nextId) : id;
        }
        this.declarationEnd = declarationEnd;
        this.contentStart = contentStart;
        this.contentEnd = contentEnd;
        this.bodyEnd = bodyEnd;
        this.standalone = standalone;
        this.section = section;
        this.sectionMarkup = sectionMarkup;
    }

    internal OcsWordDocument Document =>
        new(paragraphs.Select(p => p.Model with { Runs = (OcsWordRun[])p.Model.Runs.Clone() }).ToArray()) { Section = section };

    internal static OcsWordXml Read(Stream xml, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        using var source = new Source(xml, ct);
        try
        {
            using var reader = XmlReader.Create(source, new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = XmlLimit,
                MaxCharactersFromEntities = XmlLimit
            });
            return new Parser(source, reader, ct).ReadDocument();
        }
        catch (XmlException ex)
        {
            throw new InvalidDataException("Invalid Word document XML.", ex);
        }
        catch (DecoderFallbackException ex)
        {
            throw new InvalidDataException("Invalid Word document XML encoding.", ex);
        }
    }

    internal bool Write(OcsWordDocument edited, Stream output, CancellationToken ct) =>
        Write(edited, output, preflight: true, ct);

    internal OcsStoredPart? WritePart(OcsWordDocument edited, OcsBlobBudget budget, CancellationToken ct)
    {
        // The buffer owns all pages until serialization succeeds.
        using var output = new OcsPartBuffer(budget);
        return Write(edited, output, preflight: false, ct) ? output.Finish() : null;
    }

    private bool Write(OcsWordDocument edited, Stream output, bool preflight, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        var reservedIds = Validate(edited, ct);
        var unchangedPrefix = section == edited.Section ? CountUnchangedPrefix(edited.Paragraphs, ct) : 0;
        if (unchangedPrefix == paragraphs.Length)
            return false;

        var matches = MatchParagraphs(edited.Paragraphs, ct);
        var placements = PlaceParagraphs(edited.Paragraphs, matches, reservedIds, unchangedPrefix, ct);
        // Preflight the UTF-8 byte limit while leaving the caller's forward-only stream untouched.
        if (preflight)
            WriteDocument(edited, placements, Stream.Null, ct);
        WriteDocument(edited, placements, output, ct);
        return true;
    }

    private int CountUnchangedPrefix(OcsWordParagraph[] edited, CancellationToken ct)
    {
        if (edited.Length != paragraphs.Length)
            return 0;
        for (var i = 0; i < edited.Length; i++)
        {
            ct.ThrowIfCancellationRequested();
            var incoming = edited[i];
            var original = paragraphs[i].Model;
            if ((incoming.ParagraphId != 0 && incoming.ParagraphId != sourceIds[i]) ||
                ResolveTextId(incoming, original) != ResolveTextId(original, null) ||
                !ParagraphComparer.Instance.Equals(incoming, original))
                return i;
        }
        return edited.Length;
    }

    private static HashSet<uint> Validate(OcsWordDocument document, CancellationToken ct)
    {
        if (document.Paragraphs is null || document.Paragraphs.Length is 0 or > OcsWordDocument.MaxParagraphs)
            throw Invalid("paragraph count");
        ValidateSection(document.Section);
        var characters = document.Paragraphs.Length;
        var runs = 0;
        var reservedIds = new HashSet<uint>();
        foreach (var paragraph in document.Paragraphs)
        {
            ct.ThrowIfCancellationRequested();
            if (paragraph?.Runs is null)
                throw Invalid("missing paragraph or runs");
            if (paragraph.ParagraphId > MaxWordId || paragraph.TextId > MaxWordId ||
                paragraph.ParagraphId != 0 && !reservedIds.Add(paragraph.ParagraphId))
                throw Invalid("invalid or duplicate paragraph identity");
            if (paragraph.Alignment is < OcsWordAlignment.Left or > OcsWordAlignment.Justify)
                throw Invalid("paragraph alignment");
            ValidateStyle(paragraph.Mark);
            if (paragraph.Runs.Length > OcsWordDocument.MaxRuns - runs)
                throw Invalid("run count");
            runs += paragraph.Runs.Length;
            foreach (var run in paragraph.Runs)
            {
                if (run?.Text is null || run.Text.Length > OcsWordDocument.MaxRunCharacters ||
                    run.Text.Length > OcsWordDocument.MaxCharacters - characters)
                    throw Invalid("text length");
                ValidateStyle(run.Style);
                characters += run.Text.Length;
                var text = run.Text.AsSpan();
                while (!text.IsEmpty)
                {
                    if (text[0] is '\t' or '\v' || XmlConvert.IsXmlChar(text[0]) && text[0] is not ('\n' or '\r'))
                    {
                        text = text[1..];
                        continue;
                    }
                    if (text.Length < 2 || !char.IsSurrogatePair(text[0], text[1]))
                        throw Invalid("character in run text");
                    text = text[2..];
                }
            }
        }
        return reservedIds;
    }

    private static void ValidateStyle(OcsWordStyle style)
    {
        if (style.HalfPoints is < 2 or > 1638 || style.ColorRgb > 0xFFFFFF)
            throw Invalid("run font size or color");
        if (style.Fonts is { } fonts)
            ValidateFonts(fonts);
    }

    private int[] MatchParagraphs(OcsWordParagraph[] edited, CancellationToken ct)
    {
        var matches = new int[edited.Length];
        Array.Fill(matches, -1);
        Dictionary<uint, int>? byId = null;
        var hasUnidentified = false;
        for (var i = 0; i < edited.Length; i++)
        {
            ct.ThrowIfCancellationRequested();
            var id = edited[i].ParagraphId;
            if (id == 0)
                hasUnidentified = true;
            else if (i < sourceIds.Length && id == sourceIds[i])
                matches[i] = i;
            else if ((byId ??= IndexSourceIds()).TryGetValue(id, out var original))
                matches[i] = original;
        }
        if (!hasUnidentified)
            return matches;

        var used = new bool[paragraphs.Length];
        foreach (var original in matches)
            if (original >= 0)
                used[original] = true;

        var comparer = ParagraphComparer.Instance;
        var start = 0;
        var oldEnd = paragraphs.Length;
        var newEnd = edited.Length;
        while (start < Math.Min(oldEnd, newEnd) && MatchAt(start, start))
        {
            ct.ThrowIfCancellationRequested();
            start++;
        }
        while (oldEnd > start && newEnd > start && MatchAt(oldEnd - 1, newEnd - 1))
        {
            ct.ThrowIfCancellationRequested();
            newEnd--;
            oldEnd--;
        }

        // Compare content only when the edit does not carry a paragraph identity.
        MatchCandidates(comparer);
        MatchCandidates(ParagraphComparer.TextOnly);

        // Within each gap, pair remaining replacements without IDs in order.
        var oldCursor = start;
        for (var i = start; i < newEnd;)
        {
            ct.ThrowIfCancellationRequested();
            if (matches[i] >= 0)
            {
                oldCursor = Math.Max(oldCursor, matches[i++] + 1);
                continue;
            }

            var gapEnd = i + 1;
            while (gapEnd < newEnd && matches[gapEnd] < 0)
                gapEnd++;
            var limit = gapEnd == newEnd ? oldEnd : matches[gapEnd];
            for (; i < gapEnd && oldCursor < limit; i++)
            {
                if (edited[i].ParagraphId != 0)
                    continue;
                while (oldCursor < limit && used[oldCursor])
                    oldCursor++;
                if (oldCursor < limit)
                    matches[i] = oldCursor++;
            }
            i = gapEnd;
        }
        return matches;

        Dictionary<uint, int> IndexSourceIds()
        {
            var index = new Dictionary<uint, int>(sourceIds.Length);
            for (var i = 0; i < sourceIds.Length; i++)
            {
                ct.ThrowIfCancellationRequested();
                index.Add(sourceIds[i], i);
            }
            return index;
        }

        bool MatchAt(int original, int index)
        {
            if (matches[index] >= 0)
                return matches[index] == original;
            if (edited[index].ParagraphId != 0 || used[original] || !comparer.Equals(paragraphs[original].Model, edited[index]))
                return false;
            matches[index] = original;
            used[original] = true;
            return true;
        }

        void MatchCandidates(ParagraphComparer keyComparer)
        {
            if (start == oldEnd)
                return;

            Dictionary<OcsWordParagraph, Queue<int>>? candidates = null;
            var pending = 0;
            for (var i = start; i < newEnd; i++)
            {
                ct.ThrowIfCancellationRequested();
                if (matches[i] >= 0 || edited[i].ParagraphId != 0)
                    continue;
                candidates ??= new(keyComparer);
                var model = edited[i];
                if (!candidates.TryGetValue(model, out var positions))
                    candidates.Add(model, positions = new());
                positions.Enqueue(i);
                pending++;
            }
            if (candidates is null)
                return;

            // Pair each key's source and edited paragraphs in their original order.
            for (var i = start; i < oldEnd && pending != 0; i++)
            {
                ct.ThrowIfCancellationRequested();
                if (!used[i] && candidates.TryGetValue(paragraphs[i].Model, out var positions) &&
                    positions.TryDequeue(out var index))
                {
                    matches[index] = i;
                    used[i] = true;
                    pending--;
                }
            }
        }
    }

    private Placement[] PlaceParagraphs(OcsWordParagraph[] edited, int[] matches, HashSet<uint> reservedIds,
        int unchangedPrefix, CancellationToken ct)
    {
        var placements = new Placement[edited.Length];
        var hasMissingId = false;
        var hasImplicitCopy = false;
        for (var i = 0; i < edited.Length; i++)
        {
            ct.ThrowIfCancellationRequested();
            var original = matches[i] < 0 ? null : paragraphs[matches[i]].Model;
            var id = edited[i].ParagraphId == 0 ? original?.ParagraphId ?? 0 : edited[i].ParagraphId;
            if (edited[i].ParagraphId == 0 && id != 0)
                reservedIds.Add(id);
            var textId = ResolveTextId(edited[i], original);
            var copyContent = original is not null && (i < unchangedPrefix && matches[i] == i ||
                ParagraphComparer.Instance.Equals(original, edited[i]));
            var copy = copyContent && textId == ResolveTextId(original!, null);
            hasMissingId |= id == 0;
            hasImplicitCopy |= copy && original is { ParagraphId: 0 };
            placements[i] = new(matches[i], id, textId, copy, copyContent);
        }
        if (hasMissingId)
        {
            uint nextId = 1;
            for (var i = 0; i < placements.Length; i++)
            {
                ct.ThrowIfCancellationRequested();
                if (placements[i].ParagraphId == 0)
                {
                    var id = NextId(reservedIds, ref nextId);
                    reservedIds.Add(id);
                    placements[i] = placements[i] with { ParagraphId = id };
                }
            }
        }
        if (!hasImplicitCopy)
            return placements;

        // The binary writer recreates absent IDs in ascending order, skipping explicit IDs.
        // Keep an absent ID only when recreating it will still produce the intended identity.
        uint firstFreeId = 1;
        while (reservedIds.Contains(firstFreeId))
            firstFreeId++;
        uint lastImplicitId = 0;
        for (var i = 0; i < placements.Length; i++)
        {
            ct.ThrowIfCancellationRequested();
            var placement = placements[i];
            if (!placement.CopyOriginal || paragraphs[placement.SourceIndex].Model.ParagraphId != 0)
                continue;
            if (placement.ParagraphId <= lastImplicitId || placement.ParagraphId >= firstFreeId)
                placements[i] = placement with { CopyOriginal = false };
            else
                lastImplicitId = placement.ParagraphId;
        }
        return placements;
    }

    private static uint NextId(HashSet<uint> explicitIds, ref uint nextId)
    {
        while (explicitIds.Contains(nextId))
            nextId++;
        return nextId++;
    }

    private static uint ResolveTextId(OcsWordParagraph edited, OcsWordParagraph? original) =>
        edited.TextId != 0 ? edited.TextId :
        original is { TextId: not 0 } ? original.TextId : UnspecifiedTextId;

    private static InvalidDataException Invalid(string feature) => new($"Invalid or unsupported Word document XML: {feature}.");

    private sealed record Paragraph(OcsWordParagraph Model, int LeadingStart, Range Element, Range Content,
        Prefixes Prefixes, Attribute[] Attributes, Properties Properties, Run[] Runs);
    private readonly record struct Prefixes(string Word, string Identity, string Compatibility);
    private readonly record struct Placement(int SourceIndex, uint ParagraphId, uint TextId, bool CopyOriginal,
        bool CopyContent);
    private sealed record Run(OcsWordRun Model, Range Element, Range Properties, string Prefix, Attribute[] Attributes);
    private sealed record Attribute(string Prefix, string Name, string Namespace, string Value);
    private readonly record struct Properties(Range Element, Range Style, Range Alignment, Range Mark,
        string? Prefix, Attribute[]? Attributes);
    private readonly record struct Range(int Start, int End);

    // Word and the binary stream can split a same-style span into different runs.
    private sealed class ParagraphComparer(bool includeFormatting) : IEqualityComparer<OcsWordParagraph>
    {
        internal static readonly ParagraphComparer Instance = new(true);
        internal static readonly ParagraphComparer TextOnly = new(false);

        public bool Equals(OcsWordParagraph? left, OcsWordParagraph? right)
        {
            if (ReferenceEquals(left, right))
                return true;
            if (left is null || right is null ||
                includeFormatting && (NormalizeFonts(left.Mark) != NormalizeFonts(right.Mark) || left.Alignment != right.Alignment))
                return false;

            var a = new RunCursor(left.Runs);
            var b = new RunCursor(right.Runs);
            while (!a.IsEmpty && !b.IsEmpty)
            {
                if (includeFormatting && a.Style != b.Style)
                    return false;
                int count = Math.Min(a.Text.Length, b.Text.Length);
                if (!a.Text[..count].SequenceEqual(b.Text[..count]))
                    return false;
                a.Advance(count);
                b.Advance(count);
            }
            return a.IsEmpty && b.IsEmpty;
        }

        public int GetHashCode(OcsWordParagraph paragraph)
        {
            var hash = new HashCode();
            if (includeFormatting)
            {
                hash.Add(NormalizeFonts(paragraph.Mark));
                hash.Add(paragraph.Alignment);
            }
            OcsWordStyle? previous = null;
            foreach (var run in paragraph.Runs)
            {
                if (run.Text.Length == 0)
                    continue;
                if (includeFormatting)
                {
                    var style = NormalizeFonts(run.Style);
                    if (style != previous)
                        hash.Add(style);
                    previous = style;
                }
                foreach (char character in run.Text)
                    hash.Add(character);
            }
            return hash.ToHashCode();
        }

        private ref struct RunCursor
        {
            private readonly OcsWordRun[] runs;
            private int index;
            internal ReadOnlySpan<char> Text { get; private set; }
            internal bool IsEmpty => index == runs.Length;
            internal OcsWordStyle Style => NormalizeFonts(runs[index].Style);

            internal RunCursor(OcsWordRun[] runs)
            {
                this.runs = runs;
                index = -1;
                Text = default;
                Advance(0);
            }

            internal void Advance(int count)
            {
                Text = Text[count..];
                while (Text.IsEmpty && ++index < runs.Length)
                    Text = runs[index].Text.AsSpan();
            }
        }
    }
}
