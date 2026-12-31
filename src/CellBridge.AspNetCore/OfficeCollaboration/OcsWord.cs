using System.Text;
using System.Text.Json;
using System.Xml;
using CellBridge.Client;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

internal sealed record OcsWordSource(OcsWordXml Xml, CompressedPackageEdit.ReplacementBudget ReplacementBudget);

// Word's ocsb2 dictionary contains a binary document and a skeletal ZIP.
// The skeletal document.xml is empty, even when the binary document has text.
// It is only for exchange with Word. Publication edits the original package.
internal sealed class OcsWord : IDisposable
{
    internal const string DocumentPath = "word/document.xml";
    private const string WireDocumentKey = "pkg/" + DocumentPath;
    private const string WireTypesKey = "pkg/[Content_Types].xml";
    private const string WireRelsKey = "pkg/_rels/.rels";
    private const string MainType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
    private const string RelsType = "application/vnd.openxmlformats-package.relationships+xml";
    private const string OfficeRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
    private const string TypesNamespace = "http://schemas.openxmlformats.org/package/2006/content-types";
    private const string RelsNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    // Word replaces the ZIP with these three parts on first edit. Use the same
    // shape from the start so the client never deletes parts of the saved DOCX.
    private static readonly byte[] ShellTypes = Encoding.UTF8.GetBytes(
        $"<Types xmlns='{TypesNamespace}'>" +
        $"<Default Extension='rels' ContentType='{RelsType}'/>" +
        "<Default Extension='xml' ContentType='application/xml'/>" +
        $"<Override PartName='/{DocumentPath}' ContentType='{MainType}'/></Types>");
    private static readonly byte[] ShellRels = Encoding.UTF8.GetBytes(
        $"<Relationships xmlns='{RelsNamespace}'>" +
        $"<Relationship Id='rId1' Type='{OfficeRelationship}' Target='{DocumentPath}'/></Relationships>");
    private static readonly byte[] ShellDocument = Encoding.UTF8.GetBytes($"<w:document xmlns:w='{WordNamespace}'/>");

    internal const string Body = "stg/WordDocument";
    internal const string Table = "stg/1Table";
    internal const string Data = "stg/Data";
    private static readonly byte[] SessionFormat =
        Encoding.Unicode.GetBytes("{\"OcsFormat\":\"ocsb2\",\"OriginalFtyp\":0}\0");
    internal const string Clock = "wocs/vclok/";
    private readonly Dictionary<string, OcsStoredPart> generated = new(StringComparer.Ordinal);
    private readonly OcsBlobBudget budget;
    private readonly OcsWordDefaults defaults;
    private readonly uint documentId;
    private OcsWordSource? original;

    private OcsWord(OcsWordSource source, OcsWordDocument document, OcsBlobBudget budget) =>
        (original, defaults, documentId, this.budget) = (source, document.Defaults, document.DocumentId, budget);

    private OcsWord(OcsWord source)
    {
        (original, defaults, documentId, budget) = (source.original, source.defaults, source.documentId, source.budget);
        foreach (var (name, part) in source.generated)
        {
            part.Blob.Retain();
            generated.Add(name, part);
        }
    }

    // The source XML and generated streams are immutable. Each view owns
    // its own projection and removes the keys covered by its own overrides.
    internal OcsManifest CopyManifest() =>
        new(generated.ToDictionary(p => p.Key, p => p.Value.Value, StringComparer.Ordinal), null, new(this));

    internal static OcsManifest CreateManifest(OcsWordSource source, OcsWordDocument document,
        OcsWordBinaryWriter.WritePrepared write, OcsBlobBudget budget, CancellationToken ct)
    {
        var result = new OcsWord(source, document, budget);
        var entries = new Dictionary<string, OcsValue>(StringComparer.Ordinal);
        try
        {
            AddShellPart(WireTypesKey, ShellTypes);
            AddShellPart(WireRelsKey, ShellRels);
            AddShellPart(WireDocumentKey, ShellDocument);
            using var body = new OcsPartBuffer(budget);
            using var table = new OcsPartBuffer(budget);
            using var styles = new OcsPartBuffer(budget);
            using var fonts = new OcsPartBuffer(budget);
            using var properties = new OcsPartBuffer(budget);
            using var paragraphs = new OcsPartBuffer(budget);
            using var session = new OcsPartBuffer(budget);
            write(new(body, table, styles, fonts, properties, paragraphs), ct);
            session.Write(SessionFormat);
            Add(Body, body);
            Add(Table, table);
            Add("Stsh", styles);
            Add("Sttbfffn", fonts);
            Add("Dop", properties);
            Add("Parids", paragraphs);
            Add("SessionFormat", session);
            return new(entries, null, result);
        }
        catch
        {
            result.Dispose();
            throw;
        }

        void AddShellPart(string name, ReadOnlySpan<byte> content)
        {
            using var buffer = new OcsPartBuffer(budget);
            buffer.Write(content);
            Add(name, buffer, raw: false);
        }

        void Add(string name, OcsPartBuffer source, bool raw = true)
        {
            var part = source.Finish(raw);
            result.generated.Add(name, part);
            entries.Add(name, part.Value);
        }
    }

    internal OcsStoredPart? GetOverride(string name) => generated.GetValueOrDefault(name);

    internal IEnumerable<(string Key, OcsStoredPart Part)> CheckpointParts()
    {
        // These generated streams depend on document.xml. The stylesheet and
        // properties use unchanged settings, styles and the session's document ID.
        yield return (Body, generated[Body]);
        yield return (Table, generated[Table]);
        yield return ("Sttbfffn", generated["Sttbfffn"]);
        yield return ("Parids", generated["Parids"]);
    }

    internal static bool IsPackagePart(string name) => name is
        "[Content_Types].xml" or "_rels/.rels" or DocumentPath or "word/_rels/document.xml.rels" or
        "word/settings.xml" or "word/styles.xml" or "word/theme/theme1.xml" or "word/fontTable.xml" or
        "word/webSettings.xml" or "docProps/core.xml" or "docProps/app.xml";

    internal static string ReadKey(JsonElement item)
    {
        var name = OcsControl.Required(item, "Key", JsonValueKind.String).GetString()!;
        // The two property set streams start with the actual OLE control character.
        if (name is Body or Table or Data or "stg/\u0005DocumentSummaryInformation" or
            "stg/\u0005SummaryInformation" or "SessionFormat" or "CoauthContent" or "Dop" or
            "ColorSchemeMapping" or "Oss" or "wpm/fallout-metadata" or "Parids" or "Rsid" or "Stsh" or "Sttbfffn") return name;
        if (name.StartsWith("pkg/", StringComparison.Ordinal))
        {
            if (name.Length > 516 || name.Any(char.IsControl) || name.Contains(':'))
                throw new InvalidDataException("Invalid Word package name.");
            // New Word parts can require a native save. Parse the dictionary
            // first so we can check its base and blob references before leaving.
            if (IsPackagePart(name[4..]) || name.StartsWith("pkg/word/", StringComparison.Ordinal)) return name;
        }
        if (name.Length == Clock.Length + 36 && name.StartsWith(Clock, StringComparison.Ordinal) &&
            Guid.TryParseExact(name.AsSpan(Clock.Length), "D", out var id) && id != Guid.Empty) return name;
        throw new OcsUnsupportedException();
    }

    internal static OcsChange ReadStream(string key, JsonElement value, string id)
    {
        // Word omits BlobSize for the empty Data stream, and ZIP attributes
        // are absent on all non-package streams.
        bool sized = value.TryGetProperty("BlobSize", out var length);
        long size = sized ? OcsControl.Number(length) : 0;
        if (value.GetPropertyCount() != (sized ? 2 : 1) || size > OcsWordDocument.MaxStreamBytes ||
            key != Data && size == 0 ||
            key.StartsWith(Clock, StringComparison.Ordinal) && size != 4)
            throw new InvalidDataException("Invalid Word collaboration stream.");
        return new(key, new(id, size, null), new(0, 0, (uint)size, (uint)size));
    }

    internal static void ValidateRemoval(string key)
    {
        // A checkpoint rewrites document.xml and preserves the other DOCX parts.
        if (key.StartsWith("pkg/", StringComparison.Ordinal) ||
            key is Body or Table or "Stsh" or "Sttbfffn" or "Dop" or "Parids" or "SessionFormat")
            throw new OcsUnsupportedException();
    }

    internal static void ValidatePart(string key, OcsStoredPart part, OcsStoredPart? prior, CancellationToken ct)
    {
        if (key.StartsWith("pkg/", StringComparison.Ordinal))
        {
            ValidateShell(key, part, ct);
            return;
        }
        if (key == "wpm/fallout-metadata")
        {
            using var input = part.Blob.OpenRead();
            OcsWordBinaryReader.ValidateFallout(input);
            return;
        }
        if (key == "SessionFormat")
        {
            if (part.Blob.Length > 256 || part.Blob.Length % 2 != 0) throw new OcsUnsupportedException();
            Span<byte> data = stackalloc byte[part.Blob.Length];
            using var input = part.Blob.OpenRead();
            input.ReadExactly(data);
            using var json = JsonDocument.Parse(Encoding.Unicode.GetString(data).TrimEnd('\0'));
            var root = json.RootElement;
            if (root.ValueKind != JsonValueKind.Object || root.GetPropertyCount() != 2 ||
                OcsControl.String(root, "OcsFormat", 16) != OcsFormats.Word ||
                OcsControl.Number(OcsControl.Required(root, "OriginalFtyp", JsonValueKind.Number)) != 0)
                throw new OcsUnsupportedException();
        }
        if (prior is null || prior.Value.BlobReference == part.Value.BlobReference) return;
        if (key is "Oss" or "ColorSchemeMapping") throw new OcsUnsupportedException();
    }

    private static void ValidateShell(string key, OcsStoredPart part, CancellationToken ct)
    {
        if (part.ExpandedBytes > 64 * 1024) throw new OcsUnsupportedException();
        using var input = OcsPartBuffer.Open(part, ct);
        using var xml = XmlReader.Create(input, new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = 64 * 1024,
        });
        const string compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        const string xmlns = "http://www.w3.org/2000/xmlns/";
        bool found = false;
        bool defaultRels = false, defaultXml = false;
        while (xml.Read())
        {
            ct.ThrowIfCancellationRequested();
            if (xml.NodeType is XmlNodeType.Text or XmlNodeType.CDATA or XmlNodeType.ProcessingInstruction)
                throw new OcsUnsupportedException();
            if (xml.NodeType != XmlNodeType.Element) continue;
            int attributes = 0;
            while (xml.MoveToNextAttribute())
            {
                if (xml.NamespaceURI == xmlns) continue;
                if (key == WireDocumentKey && xml.NamespaceURI == compatibility &&
                    xml.LocalName == "Ignorable") continue;
                if (xml.NamespaceURI.Length != 0) throw new OcsUnsupportedException();
                attributes++;
            }
            xml.MoveToElement();
            bool valid = (key, xml.Depth, xml.NamespaceURI, xml.LocalName, attributes) switch
            {
                (WireDocumentKey, 0, WordNamespace, "document", 0) => found = true,
                (WireRelsKey, 0, RelsNamespace, "Relationships", 0) => true,
                (WireRelsKey, 1, RelsNamespace, "Relationship", 3) when !found &&
                    xml.GetAttribute("Id") is { Length: > 0 } id && XmlConvert.VerifyNCName(id) == id &&
                    xml.GetAttribute("Type") == OfficeRelationship && xml.GetAttribute("Target") == DocumentPath => found = true,
                (WireTypesKey, 0, TypesNamespace, "Types", 0) => true,
                (WireTypesKey, 1, TypesNamespace, "Default", 2) =>
                    (xml.GetAttribute("Extension"), xml.GetAttribute("ContentType")) switch
                    {
                        ("rels", RelsType) when !defaultRels => defaultRels = true,
                        ("xml", "application/xml") when !defaultXml => defaultXml = true,
                        _ => false,
                    },
                (WireTypesKey, 1, TypesNamespace, "Override", 2) when !found &&
                    xml.GetAttribute("PartName") == "/" + DocumentPath && xml.GetAttribute("ContentType") == MainType => found = true,
                _ => false,
            };
            if (!valid) throw new OcsUnsupportedException();
        }
        if (!found || key == WireTypesKey && !defaultRels) throw new OcsUnsupportedException();
    }

    // Only the most recent projection is useful. A peer can reconstruct it from
    // the journaled streams after a restart without reading any other ZIP part.
    private long preparedSequence;
    private OcsStoredPart? projected;
    private OcsWordXml? projectedXml;

    internal void InvalidateSource()
    {
        ClearProjection();
        original = null;
    }

    internal async ValueTask EnsureSourceAsync(OcsPackage package, DocumentHead head,
        CancellationToken ct) => original ??= await package.ReadWordSourceAsync(head, ct);

    internal async ValueTask EnsureSourceAsync(OcsPackage package, ChunkMapStream parent,
        CancellationToken ct) => original ??= await package.ReadWordSourceAsync(parent, ct);

    internal bool TryPrepareUpdate(long sequence, IReadOnlyDictionary<string, OcsStoredPart> current,
        IReadOnlyDictionary<string, OcsStoredPart?> changes, CancellationToken ct, out CompressedPackagePart? part)
    {
        part = null;
        try
        {
            // A nonempty Data stream or a new Word part can carry content
            // such as tables and comments that a text projection would omit.
            if (changes.GetValueOrDefault(Data) is { Blob.Length: > 0 } ||
                changes.Keys.Any(key => key.StartsWith("pkg/", StringComparison.Ordinal) && !IsPackagePart(key[4..])))
            {
                if (changes.GetValueOrDefault(Body) is null)
                    throw new InvalidDataException("Additional Word content requires an updated document.");
                return false;
            }
            foreach (var (key, value) in changes)
                if (value is not null) ValidatePart(key, value, current.GetValueOrDefault(key), ct);
            part = Prepare(sequence, current, changes, ct);
            return true;
        }
        catch (OcsWordUnsupportedFeatureException)
        {
            return false;
        }
    }

    internal CompressedPackagePart? Prepare(long sequence, IReadOnlyDictionary<string, OcsStoredPart> current,
        IReadOnlyDictionary<string, OcsStoredPart?>? changes, CancellationToken ct)
    {
        // A new candidate can target the same sequence after a rejected publication.
        // Reuse a projection only to flush the accepted version of that candidate.
        if (changes is not null || sequence != preparedSequence)
        {
            using var body = Resolve(Body) ?? throw new InvalidDataException("Missing Word document stream.");
            using var table = Resolve(Table) ?? throw new InvalidDataException("Missing Word table stream.");
            using var previousStyles = changes?.GetValueOrDefault("Stsh") is { } styles &&
                current.GetValueOrDefault("Stsh") is { } prior &&
                prior.Value.BlobReference != styles.Value.BlobReference
                ? prior.Blob.OpenRead() : null;
            var document = OcsWordBinaryReader.Read(body, table, ct, Resolve, defaults, documentId, previousStyles);
            var source = original ?? throw new InvalidOperationException("The Word checkpoint source was not selected.");
            var candidate = source.Xml.WritePart(document, budget, ct);
            OcsWordXml? candidateXml = null;
            if (candidate is not null)
            {
                try
                {
                    if (changes is not null && !source.ReplacementBudget.Fits(candidate.Blob.Length, candidate.ExpandedBytes))
                        throw new OcsWordUnsupportedFeatureException("The Word edit exceeds the ZIP package size limit.");

                    // Copied markup can count toward XML limits even when it is absent from the model.
                    using var input = candidate.Blob.OpenRead();
                    candidateXml = OcsWordXml.Read(input, ct);
                }
                catch
                {
                    candidate.Blob.Dispose();
                    throw;
                }
            }
            // A declined edit can still require a checkpoint of the accepted projection.
            ClearProjection();
            projected = candidate;
            projectedXml = candidateXml;
            preparedSequence = sequence;
        }

        if (projected is null) return null;
        return DescribeProjection(projected);

        Stream? Resolve(string key)
        {
            var part = changes is not null && changes.TryGetValue(key, out var changed)
                ? changed : current.GetValueOrDefault(key) ?? generated.GetValueOrDefault(key);
            return part?.Blob.OpenRead();
        }
    }

    internal OcsStoredPart? ProjectionAt(long sequence) => preparedSequence == sequence ? projected : null;

    internal static CompressedPackagePart DescribeProjection(OcsStoredPart part)
    {
        var attributes = OcsZipAttributes.Decode(part.Value.Attributes);
        return new(attributes.Method, part.Blob.Blocks, attributes.Crc32, attributes.UncompressedBytes);
    }

    internal void Published()
    {
        // A Word checkpoint only replaces document.xml, so the byte budget
        // calculated from the retained ZIP entries still applies.
        if (projectedXml is not null) original = original! with { Xml = projectedXml };
        ClearProjection();
    }

    private void ClearProjection()
    {
        projected?.Blob.Dispose();
        projected = null;
        projectedXml = null;
        preparedSequence = 0;
    }

    public void Dispose()
    {
        ClearProjection();
        foreach (var part in generated.Values) part.Blob.Dispose();
        generated.Clear();
    }
}

internal sealed partial class OcsRoom
{
    internal void CheckWordCheckpointBudget(long stored, long expanded,
        IReadOnlyDictionary<string, OcsStoredPart?>? changes = null)
    {
        foreach (var (key, part) in Word!.CheckpointParts())
        {
            if (!Main.ContainsKey(key) || changes?.ContainsKey(key) == true) continue;
            stored += part.Blob.ReservedBytes;
            expanded += part.ExpandedBytes;
        }
        if (stored > OcsBlobBudget.MaxRoomBytes || expanded > OcsBlobBudget.MaxExpandedBytes)
            throw new OcsCapacityException();
    }

    internal void ApplyWordCheckpoint(uint version)
    {
        // Move only the values still served by the baseline. A client-supplied
        // override is already journaled and takes precedence over the DOCX.
        foreach (var (key, part) in Word!.CheckpointParts())
        {
            if (!Main.Remove(key)) continue;
            part.Blob.Retain();
            AddAlternate(key, part);
            RecordAlternate(key, part);
        }
        WordSaved(version);
    }
}
