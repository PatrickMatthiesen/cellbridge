using System.Buffers;
using System.Buffers.Binary;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

internal static class MacroPackagePreservation
{
    private const string Error = "A save must preserve the existing macro-enabled format, VBA parts and relationships.";
    private const string MicrosoftRelationships = "http://schemas.microsoft.com/office/2006/relationships/";
    private const string ProjectType = "application/vnd.ms-office.vbaProject";
    private const string WordDataType = "application/vnd.ms-word.vbaData+xml";
    private const string RelationshipsType = "application/vnd.openxmlformats-package.relationships+xml";
    private const string ProjectName = "vbaProject.bin";
    private const string WordDataName = "vbaData.xml";
    private const int MaxProjectComparisonBytes = 4 * 1024 * 1024;
    private const int MaxWordDataBytes = 1024 * 1024;
    private static readonly XNamespace WordExtensions = "http://schemas.microsoft.com/office/word/2006/wordml";
    private static readonly XName Ignorable = XName.Get("Ignorable", "http://schemas.openxmlformats.org/markup-compatibility/2006");

    internal readonly record struct PreservedSegment(bool FromCandidate, long CandidateOffset, long Length, ReadOnlyMemory<byte> Literal)
    {
        internal bool CanPackXml { get; init; }
        internal static PreservedSegment Candidate(long offset, long length, bool canPackXml) =>
            new(true, offset, length, default) { CanPackXml = canPackXml };
        internal static PreservedSegment Bytes(ReadOnlyMemory<byte> literal, bool canPackXml = false) =>
            new(false, 0, literal.Length, literal) { CanPackXml = canPackXml };
    }

    internal sealed record PreservedDeltaPlan(PreservedSegment[] Segments, long TotalLength);

    internal static async ValueTask<bool> PreserveAsync(Stream original, Stream candidate, Stream destination,
        ValidatedMacroPackage before, ValidatedMacroPackage after, long maxDocumentBytes, CancellationToken ct,
        ValidatedZipIndex? originalIndex = null, ValidatedZipIndex? candidateIndex = null,
        OfficePackageValidation.ValidatedDocumentResult? wholeCandidate = null)
    {
        var plan = await PlanAsync(original, candidate, originalIndex, candidateIndex, before, after, maxDocumentBytes, ct, wholeCandidate);
        if (plan is null) return false;

        destination.Position = 0;
        var buffer = ArrayPool<byte>.Shared.Rent(64 * 1024);
        try
        {
            long written = 0;
            foreach (var segment in plan.Segments)
            {
                ct.ThrowIfCancellationRequested();
                StorageLimits.Check("document bytes", checked(written + segment.Length), maxDocumentBytes);
                if (!segment.FromCandidate)
                {
                    await destination.WriteAsync(segment.Literal, ct);
                    written += segment.Length;
                    continue;
                }

                candidate.Position = segment.CandidateOffset;
                long remaining = segment.Length;
                while (remaining > 0)
                {
                    ct.ThrowIfCancellationRequested();
                    int toRead = (int)Math.Min(remaining, buffer.Length);
                    int read = await candidate.ReadAsync(buffer.AsMemory(0, toRead), ct);
                    if (read == 0) throw new InvalidDataException("Unexpected end of candidate ZIP archive.");
                    await destination.WriteAsync(buffer.AsMemory(0, read), ct);
                    remaining -= read;
                    written += read;
                }
            }
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
        }
        return true;
    }

    internal static ValueTask<PreservedDeltaPlan?> PlanDeltaAsync(Stream original, ChunkMapStream candidate,
        ValidatedZipIndex? originalIndex, ValidatedZipIndex? candidateIndex,
        ValidatedMacroPackage before, ValidatedMacroPackage after, long maxDocumentBytes, CancellationToken ct) =>
        PlanAsync(original, candidate, originalIndex, candidateIndex, before, after, maxDocumentBytes, ct);

    private static async ValueTask<PreservedDeltaPlan?> PlanAsync(Stream original, Stream candidate,
        ValidatedZipIndex? originalIndex, ValidatedZipIndex? candidateIndex,
        ValidatedMacroPackage before, ValidatedMacroPackage after, long maxDocumentBytes, CancellationToken ct,
        OfficePackageValidation.ValidatedDocumentResult? wholeCandidate = null)
    {
        ct.ThrowIfCancellationRequested();
        if (before.ReadOnly || after.ReadOnly || before.Extension != after.Extension ||
            OfficeDocumentFormat.ForExtension(before.Extension) is not { MacroEnabled: true } format)
            throw new InvalidDataException(Error);

        StorageLimits.Check("document bytes", original.Length, maxDocumentBytes);
        StorageLimits.Check("document bytes", candidate.Length, maxDocumentBytes);

        var stored = await RawZipArchive.OpenAsync(original, originalIndex, maxDocumentBytes, ct);
        var proposed = await RawZipArchive.OpenAsync(candidate, candidateIndex, maxDocumentBytes, ct, wholeCandidate);

        var storedGraph = await ReadCanonicalGraphAsync(stored, format, maxDocumentBytes, ct);
        var proposedGraph = await ReadCanonicalGraphAsync(proposed, format, maxDocumentBytes, ct);

        string oldId = storedGraph.ProjectLink.Id;
        string newId = proposedGraph.ProjectLink.Id;
        if (storedGraph.WordDataLink != proposedGraph.WordDataLink ||
            oldId != newId && !(MacroPackageValidation.IsNumericRelationshipId(oldId) && MacroPackageValidation.IsNumericRelationshipId(newId)))
            throw new InvalidDataException(Error);

        var oldProject = stored.Require(storedGraph.ProjectLink.Resolved!);
        var newProject = proposed.Require(proposedGraph.ProjectLink.Resolved!);
        bool rewrite = !await HaveSameBytesAsync(stored, oldProject, proposed, newProject, ct);
        if (rewrite)
        {
            var oldBytes = await ReadProjectAsync(stored, oldProject, ct);
            var newBytes = await ReadProjectAsync(proposed, newProject, ct);
            if (!VbaProjectComparison.HaveSameSource(oldBytes, newBytes, isWordDocument: format.Extension == ".docm", ct))
                throw new InvalidDataException(Error);
        }

        var replacements = new Dictionary<string, RawZipEntry>(StringComparer.Ordinal)
        {
            [oldProject.Cd.FullName] = oldProject,
        };
        if (storedGraph.WordDataLink is { Resolved: { } wordData, RelationshipPart: var wordRelationships })
        {
            var oldData = stored.Require(wordData);
            var newData = proposed.Require(wordData);
            if (!await HaveSameBytesAsync(stored, oldData, proposed, newData, ct))
            {
                var oldXml = ReadWordData(await stored.ReadUncompressedBytesAsync(oldData, MaxWordDataBytes, ct), ct);
                var newXml = ReadWordData(await proposed.ReadUncompressedBytesAsync(newData, MaxWordDataBytes, ct), ct);
                if (!XNode.DeepEquals(oldXml, newXml))
                    throw new InvalidDataException(Error);
                rewrite = true;
            }

            var oldRelationships = stored.Require(wordRelationships);
            var newRelationships = proposed.Require(wordRelationships);
            rewrite |= !await HaveSameBytesAsync(stored, oldRelationships, proposed, newRelationships, ct);
            replacements.Add(wordData, oldData);
            replacements.Add(wordRelationships, oldRelationships);
        }

        ct.ThrowIfCancellationRequested();
        if (!rewrite) return null;

        // Keep the candidate's main relationship ID. Other links may already use the stored ID.
        // Every VBA-owned part comes from the current revision, including compiled project data.
        return await BuildRawPlanAsync(stored, proposed, replacements, maxDocumentBytes, ct);
    }

    private static async ValueTask<PreservedDeltaPlan> BuildRawPlanAsync(RawZipArchive stored, RawZipArchive proposed,
        Dictionary<string, RawZipEntry> replacements, long maxBytes, CancellationToken ct)
    {
        long expanded = 0;
        foreach (var entry in proposed.CdOrder)
        {
            ct.ThrowIfCancellationRequested();
            long length = replacements.TryGetValue(entry.Cd.FullName, out var rep)
                ? rep.Cd.UncompressedSize : entry.Cd.UncompressedSize;
            expanded = checked(expanded + length);
            StorageLimits.Check("expanded package bytes", expanded, maxBytes);
        }

        // Resolve exact local record lengths for all replaced entries from original and all untouched entries from candidate.
        await stored.EnsureLocalRecordLengthsAsync(replacements.Values, ct);
        var untouched = proposed.LocalOrder.Where(e => !replacements.ContainsKey(e.Cd.FullName)).ToArray();
        await proposed.EnsureLocalRecordLengthsAsync(untouched, ct);

        // Read replaced VBA records from the original revision.
        if (stored.Stream is ChunkMapStream originalChunks)
        {
            var ranges = replacements.Values.Select(r => (r.Cd.LocalHeaderOffset, r.LocalRecordLength)).ToArray();
            if (ranges.Length > 0) await originalChunks.WarmRangesAsync(ranges, ct);
        }

        var segments = new List<PreservedSegment>(proposed.LocalOrder.Length + 1);
        var newOffsets = new Dictionary<string, long>(proposed.LocalOrder.Length, StringComparer.Ordinal);
        long position = 0;
        foreach (var entry in proposed.LocalOrder)
        {
            ct.ThrowIfCancellationRequested();
            newOffsets[entry.Cd.FullName] = position;
            if (replacements.TryGetValue(entry.Cd.FullName, out var rep))
            {
                var rawRecord = await stored.ReadRawLocalRecordAsync(rep, ct);
                segments.Add(PreservedSegment.Bytes(rawRecord, CanPackXml(rep.Cd, rawRecord.Length)));
                position = checked(position + rawRecord.Length);
            }
            else
            {
                AppendCandidateSegment(segments, entry.Cd.LocalHeaderOffset, entry.LocalRecordLength,
                    CanPackXml(entry.Cd, entry.LocalRecordLength));
                position = checked(position + entry.LocalRecordLength);
            }
            StorageLimits.Check("document bytes", position, maxBytes);
        }

        long newCdOffset = position;
        using var tail = new MemoryStream(proposed.CdBytes.Length + 128);
        foreach (var entry in proposed.CdOrder)
        {
            ct.ThrowIfCancellationRequested();
            var source = replacements.TryGetValue(entry.Cd.FullName, out var rep) ? (Archive: stored, Entry: rep) : (Archive: proposed, Entry: entry);
            var cdRecord = source.Archive.CdBytes.AsSpan(source.Entry.Cd.CentralOffset, source.Entry.Cd.CentralLength).ToArray();
            PatchCentralLocalOffset(cdRecord, source.Entry.Cd, newOffsets[entry.Cd.FullName]);
            tail.Write(cdRecord);
        }
        long newCdSize = tail.Length;
        WriteEndOfCentralDirectory(tail, proposed, newCdOffset, newCdSize);

        var tailBytes = tail.ToArray();
        long totalLength = checked(newCdOffset + tailBytes.Length);
        StorageLimits.Check("document bytes", totalLength, maxBytes);
        segments.Add(PreservedSegment.Bytes(tailBytes, canPackXml: false));
        return new PreservedDeltaPlan(segments.ToArray(), totalLength);
    }

    private static bool CanPackXml(OfficePackageValidation.CdEntry cd, long localRecordLength) =>
        localRecordLength < ZipChunking.DefaultMinAlignedRecordSize && ZipChunking.IsXmlPart(cd.RawName);

    private static void AppendCandidateSegment(List<PreservedSegment> segments, long offset, long length, bool canPackXml)
    {
        if (length <= 0) return;
        if (segments.Count > 0 && segments[^1] is { FromCandidate: true } last &&
            last.CandidateOffset + last.Length == offset)
        {
            segments[^1] = last with { Length = checked(last.Length + length), CanPackXml = last.CanPackXml && canPackXml };
            return;
        }
        segments.Add(PreservedSegment.Candidate(offset, length, canPackXml));
    }

    private static void PatchCentralLocalOffset(byte[] cdRecord, OfficePackageValidation.CdEntry cd, long newLocalOffset)
    {
        uint old32 = BinaryPrimitives.ReadUInt32LittleEndian(cdRecord.AsSpan(42));
        if (old32 != uint.MaxValue)
        {
            if (newLocalOffset >= uint.MaxValue)
                throw new InvalidDataException("Rewritten ZIP entry offset exceeds ZIP32 bounds.");
            BinaryPrimitives.WriteUInt32LittleEndian(cdRecord.AsSpan(42), (uint)newLocalOffset);
            return;
        }

        // Update the 64-bit local header offset inside the ZIP64 extra field (0x0001).
        int nameLen = BinaryPrimitives.ReadUInt16LittleEndian(cdRecord.AsSpan(28));
        int extraLen = BinaryPrimitives.ReadUInt16LittleEndian(cdRecord.AsSpan(30));
        uint comp32 = BinaryPrimitives.ReadUInt32LittleEndian(cdRecord.AsSpan(20));
        uint uncomp32 = BinaryPrimitives.ReadUInt32LittleEndian(cdRecord.AsSpan(24));
        var extra = cdRecord.AsSpan(46 + nameLen, extraLen);
        int pos = 0;
        while (pos <= extra.Length - 4)
        {
            ushort id = BinaryPrimitives.ReadUInt16LittleEndian(extra[pos..]);
            ushort size = BinaryPrimitives.ReadUInt16LittleEndian(extra[(pos + 2)..]);
            pos += 4;
            if (size > extra.Length - pos) throw new InvalidDataException("Malformed ZIP extra field.");
            if (id == 0x0001)
            {
                int f = 0;
                if (uncomp32 == uint.MaxValue) f += 8;
                if (comp32 == uint.MaxValue) f += 8;
                if (f + 8 > size) throw new InvalidDataException("Truncated ZIP64 local offset field.");
                BinaryPrimitives.WriteUInt64LittleEndian(extra.Slice(pos + f, 8), (ulong)newLocalOffset);
                return;
            }
            pos += size;
        }
        throw new InvalidDataException("Missing ZIP64 extra field for local offset.");
    }

    private static void WriteEndOfCentralDirectory(MemoryStream tail, RawZipArchive proposed, long cdOffset, long cdSize)
    {
        int count = proposed.CdOrder.Count;
        bool needZip64 = proposed.Zip64 || count >= ushort.MaxValue || cdOffset >= uint.MaxValue || cdSize >= uint.MaxValue;
        if (needZip64)
        {
            long zip64EocdOffset = cdOffset + cdSize;
            Span<byte> z64 = stackalloc byte[56];
            BinaryPrimitives.WriteUInt32LittleEndian(z64[0..], 0x06064b50);
            BinaryPrimitives.WriteUInt64LittleEndian(z64[4..], 44);
            BinaryPrimitives.WriteUInt16LittleEndian(z64[12..], 45);
            BinaryPrimitives.WriteUInt16LittleEndian(z64[14..], 45);
            BinaryPrimitives.WriteUInt32LittleEndian(z64[16..], 0);
            BinaryPrimitives.WriteUInt32LittleEndian(z64[20..], 0);
            BinaryPrimitives.WriteUInt64LittleEndian(z64[24..], (ulong)count);
            BinaryPrimitives.WriteUInt64LittleEndian(z64[32..], (ulong)count);
            BinaryPrimitives.WriteUInt64LittleEndian(z64[40..], (ulong)cdSize);
            BinaryPrimitives.WriteUInt64LittleEndian(z64[48..], (ulong)cdOffset);
            tail.Write(z64);

            Span<byte> locator = stackalloc byte[20];
            BinaryPrimitives.WriteUInt32LittleEndian(locator[0..], 0x07064b50);
            BinaryPrimitives.WriteUInt32LittleEndian(locator[4..], 0);
            BinaryPrimitives.WriteUInt64LittleEndian(locator[8..], (ulong)zip64EocdOffset);
            BinaryPrimitives.WriteUInt32LittleEndian(locator[16..], 1);
            tail.Write(locator);
        }

        var eocd = new byte[22 + proposed.Comment.Length];
        BinaryPrimitives.WriteUInt32LittleEndian(eocd.AsSpan(0), 0x06054b50);
        BinaryPrimitives.WriteUInt16LittleEndian(eocd.AsSpan(4), 0);
        BinaryPrimitives.WriteUInt16LittleEndian(eocd.AsSpan(6), 0);
        ushort count16 = count >= ushort.MaxValue ? ushort.MaxValue : (ushort)count;
        BinaryPrimitives.WriteUInt16LittleEndian(eocd.AsSpan(8), count16);
        BinaryPrimitives.WriteUInt16LittleEndian(eocd.AsSpan(10), count16);
        BinaryPrimitives.WriteUInt32LittleEndian(eocd.AsSpan(12), cdSize >= uint.MaxValue ? uint.MaxValue : (uint)cdSize);
        BinaryPrimitives.WriteUInt32LittleEndian(eocd.AsSpan(16), cdOffset >= uint.MaxValue ? uint.MaxValue : (uint)cdOffset);
        BinaryPrimitives.WriteUInt16LittleEndian(eocd.AsSpan(20), (ushort)proposed.Comment.Length);
        proposed.Comment.CopyTo(eocd.AsSpan(22));
        tail.Write(eocd);
    }

    private static async ValueTask<(MacroPackageValidation.PackageLink ProjectLink, MacroPackageValidation.PackageLink? WordDataLink)>
        ReadCanonicalGraphAsync(RawZipArchive zip, OfficeDocumentFormat format, long maxDocumentBytes, CancellationToken ct)
    {
        try
        {
            var directory = format.MainPart[..(format.MainPart.LastIndexOf('/') + 1)];
            var mainRelationships = directory + "_rels/" + format.MainPart[directory.Length..] + ".rels";
            var project = directory + ProjectName;

            var root = zip.Require(ExcelWorkbookPart.RootRelationships);
            var types = zip.Require(ExcelWorkbookPart.ContentTypes);
            foreach (var entry in zip.CdOrder)
            {
                if (entry.Cd.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) || entry == types)
                    await zip.EnsureLocalHeaderLengthAsync(entry, ct);
            }

            var target = root.Validated?.MacroOfficeDocumentTarget;
            if (target is null)
            {
                using var relationships = OpenPart(root.Cd.FullName);
                target = await ExcelWorkbookPart.ReadOfficeDocumentTargetAsync(relationships, ct);
            }
            if (target != format.MainPart)
                throw new InvalidDataException(Error);

            var main = zip.Require(format.MainPart);
            var contentTypes = types.Validated?.MacroContentTypes is { } summary
                ? new MacroPackageValidation.ContentTypes(summary) : null;
            var metadata = new MacroPackageValidation.RelationshipMetadata(zip.MacroRelationshipScope,
                name => zip.Require(name).Validated?.MacroRelationships, retain: false);
            var graph = await MacroPackageValidation.ReadGraphAsync(zip.CdOrder.Select(entry => entry.Cd.FullName),
                OpenPart, ct, canonicalVbaLinks: true, contentTypes, metadata);
            bool word = format.Extension == ".docm";
            if (graph.ReadOnly || graph.Parts.Count != (word ? 3 : 1) || graph.Links.Count != (word ? 2 : 1) ||
                !graph.Parts.Contains(new MacroPackageValidation.VbaPart(project, ProjectType)))
                throw new InvalidDataException(Error);

            var projectLink = FindLink(graph, mainRelationships, "vbaProject", ProjectName, project);
            await RequireImplicitLinkAsync(zip, main, format, projectLink.Id, maxDocumentBytes, ct);

            if (!word) return (projectLink, null);
            var wordData = directory + WordDataName;
            var projectRelationships = directory + "_rels/" + ProjectName + ".rels";
            if (!graph.Parts.Contains(new MacroPackageValidation.VbaPart(wordData, WordDataType)) ||
                !graph.Parts.Contains(new MacroPackageValidation.VbaPart(projectRelationships, RelationshipsType)))
                throw new InvalidDataException(Error);
            return (projectLink, FindLink(graph, projectRelationships, "wordVbaData", WordDataName, wordData));
        }
        catch (XmlException error)
        {
            throw new InvalidDataException(Error, error);
        }

        XmlReader OpenPart(string name)
        {
            var entry = zip.Require(name);
            return OpenXml(entry, new OfficePackageValidation.BoundedSubStream(zip.Stream,
                entry.Cd.LocalHeaderOffset + entry.LocalHeaderLength, entry.Cd.CompressedSize),
                maxDocumentBytes);
        }
    }

    private static MacroPackageValidation.PackageLink FindLink(MacroPackageValidation.VbaGraph graph,
        string relationshipPart, string type, string target, string resolved) =>
        graph.Links.FirstOrDefault(link => link.RelationshipPart == relationshipPart &&
            link.Type == MicrosoftRelationships + type && link.Mode is null && link.Target == target &&
            link.Resolved == resolved) ?? throw new InvalidDataException(Error);

    private static async ValueTask RequireImplicitLinkAsync(RawZipArchive zip, RawZipEntry main,
        OfficeDocumentFormat format, string id, long maxBytes, CancellationToken ct)
    {
        if (main.Validated?.MacroMain is { NumericRelationshipIds: { } ids } summary &&
            summary.Extension == format.Extension && MacroPackageValidation.IsNumericRelationshipId(id))
        {
            if (ids.Contains(id, StringComparer.Ordinal))
                throw new InvalidDataException(Error);
            return;
        }
        await zip.EnsureLocalHeaderLengthAsync(main, ct);
        using var reader = OpenXml(main, new OfficePackageValidation.BoundedSubStream(zip.Stream,
            main.Cd.LocalHeaderOffset + main.LocalHeaderLength, main.Cd.CompressedSize), maxBytes);
        while (await reader.ReadAsync())
        {
            ct.ThrowIfCancellationRequested();
            if (reader.NodeType != XmlNodeType.Element) continue;
            while (reader.MoveToNextAttribute())
            {
                if (reader.Value.AsSpan().Trim().SequenceEqual(id))
                    throw new InvalidDataException(Error);
            }
            reader.MoveToElement();
        }
    }

    private static XElement ReadWordData(byte[] xmlBytes, CancellationToken ct)
    {
        // MS-OFFMACRO2 vbaSuppData contains document events and macro descriptors.
        // Compare their expanded XML names and values. Desktop Word can add unused namespace declarations.
        if (xmlBytes.Length > MaxWordDataBytes) throw new InvalidDataException(Error);
        try
        {
            using var ms = new MemoryStream(xmlBytes, writable: false);
            using var reader = XmlReader.Create(ms, new XmlReaderSettings
            {
                CloseInput = false,
                DtdProcessing = DtdProcessing.Prohibit,
                IgnoreWhitespace = true,
                XmlResolver = null,
                MaxCharactersInDocument = MaxWordDataBytes,
            });
            var document = XDocument.Load(reader);
            var root = document.Root;
            if (root?.Name != WordExtensions + "vbaSuppData" ||
                document.Nodes().Any(node => node is not XElement and not XComment))
                throw new InvalidDataException(Error);

            if (root.Attribute(Ignorable) is { } ignorable)
            {
                foreach (var prefix in ignorable.Value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries))
                {
                    if (root.GetNamespaceOfPrefix(XmlConvert.VerifyNCName(prefix)) is not { } ns ||
                        ns == WordExtensions || ns == XNamespace.Xml || ns == XNamespace.Xmlns)
                        throw new InvalidDataException(Error);
                }
                ignorable.Remove();
            }

            foreach (var element in root.DescendantsAndSelf())
            {
                ct.ThrowIfCancellationRequested();
                if (element.Name.Namespace != WordExtensions || !IsWordDataElement(element))
                    throw new InvalidDataException(Error);
                foreach (var comment in element.Nodes().OfType<XComment>().ToArray())
                    comment.Remove();
                if (element.Nodes().Any(node => node is not XElement))
                    throw new InvalidDataException(Error);

                var attributes = element.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration).ToArray();
                if (attributes.Any(attribute => element.Name.LocalName != "mcd" ||
                    attribute.Name.Namespace != WordExtensions ||
                    attribute.Name.LocalName is not ("macroName" or "name" or "menuHelp" or "bEncrypt" or "cmg")))
                    throw new InvalidDataException(Error);
                element.ReplaceAttributes(attributes.OrderBy(attribute => attribute.Name.LocalName, StringComparer.Ordinal));
            }
            return root;
        }
        catch (XmlException error)
        {
            throw new InvalidDataException(Error, error);
        }
    }

    private static bool IsWordDataElement(XElement element) => element.Parent?.Name.LocalName switch
    {
        null => true,
        "vbaSuppData" => element.Name.LocalName is "docEvents" or "mcds",
        "mcds" => element.Name.LocalName == "mcd",
        "docEvents" => element.Name.LocalName.StartsWith("eventDoc", StringComparison.Ordinal),
        _ => false,
    };

    private static async ValueTask<byte[]> ReadProjectAsync(RawZipArchive zip, RawZipEntry entry, CancellationToken ct)
    {
        if (entry.Cd.UncompressedSize > MaxProjectComparisonBytes) throw new InvalidDataException(Error);
        return await zip.ReadUncompressedBytesAsync(entry, MaxProjectComparisonBytes, ct);
    }

    private static async ValueTask<bool> HaveSameBytesAsync(RawZipArchive originalZip, RawZipEntry original,
        RawZipArchive candidateZip, RawZipEntry candidate, CancellationToken ct)
    {
        if (original.Cd.UncompressedSize != candidate.Cd.UncompressedSize ||
            original.Cd.Crc32 != candidate.Cd.Crc32)
            return false;
        if (original.Validated is { } origV && candidate.Validated is { } candV)
            return origV.UncompressedSha256 == candV.UncompressedSha256;

        var oldBytes = await originalZip.ReadUncompressedBytesAsync(original, original.Cd.UncompressedSize, ct);
        var newBytes = await candidateZip.ReadUncompressedBytesAsync(candidate, candidate.Cd.UncompressedSize, ct);
        return oldBytes.AsSpan().SequenceEqual(newBytes);
    }

    private static XmlReader OpenXml(RawZipEntry entry, Stream source, long maxBytes)
    {
        Stream stream = entry.Cd.CompressionMethod == 8
            ? new DeflateStream(source, CompressionMode.Decompress, leaveOpen: false)
            : source;
        return XmlReader.Create(stream, new XmlReaderSettings
        {
            Async = true,
            CloseInput = true,
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = maxBytes,
        });
    }

    private sealed class RawZipEntry(OfficePackageValidation.CdEntry cd, long nextBoundary, ValidatedZipEntry? validated)
    {
        internal OfficePackageValidation.CdEntry Cd { get; } = cd;
        internal long NextBoundary { get; } = nextBoundary;
        internal ValidatedZipEntry? Validated { get; } = validated;
        internal int LocalHeaderLength { get; set; } = validated?.LocalHeaderLength ?? -1;
        internal long LocalRecordLength { get; set; } = validated?.LocalRecordLength ?? -1;
    }

    private sealed class RawZipArchive
    {
        internal Stream Stream { get; }
        internal byte[] CdBytes { get; }
        internal List<RawZipEntry> CdOrder { get; }
        internal RawZipEntry[] LocalOrder { get; }
        internal bool Zip64 { get; }
        internal byte[] Comment { get; }
        internal string? MacroRelationshipScope { get; }
        private readonly Dictionary<string, RawZipEntry> _byName;

        private RawZipArchive(Stream stream, byte[] cdBytes, List<RawZipEntry> cdOrder, RawZipEntry[] localOrder,
            bool zip64, byte[] comment, string? macroRelationshipScope)
        {
            Stream = stream;
            CdBytes = cdBytes;
            CdOrder = cdOrder;
            LocalOrder = localOrder;
            Zip64 = zip64;
            Comment = comment;
            MacroRelationshipScope = macroRelationshipScope;
            _byName = cdOrder.ToDictionary(e => e.Cd.FullName, StringComparer.Ordinal);
        }

        internal static async ValueTask<RawZipArchive> OpenAsync(Stream stream, ValidatedZipIndex? index,
            long maxBytes, CancellationToken ct, OfficePackageValidation.ValidatedDocumentResult? wholeFile = null)
        {
            long totalLength = stream.Length;
            if (index is not null && (index.PackageLength != totalLength ||
                stream is ChunkMapStream chunks && index.PackageDigest != chunks.ChunkMap.PackageDigest))
                throw new InvalidDataException(Error);
            var (cdOffset, cdSize, entryCount, zip64) =
                await OfficePackageValidation.ReadCentralDirectoryBoundsAsync(stream, totalLength, maxBytes, ct);
            var cdBytes = new byte[checked((int)cdSize)];
            await ReadExactAtAsync(stream, cdOffset, cdBytes, ct);
            var cdEntries = OfficePackageValidation.ParseCentralDirectory(cdBytes, entryCount, cdOffset, maxBytes, out _);

            // Read ZIP comment from EOCD tail without scanning backwards into media chunks.
            int maxTail = (int)Math.Min(totalLength, ushort.MaxValue + 22);
            int tailLen = Math.Min(42, maxTail);
            byte[] comment = [];
            while (true)
            {
                var tail = new byte[tailLen];
                await ReadExactAtAsync(stream, totalLength - tailLen, tail, ct);
                int eocdPos = OfficePackageValidation.FindEnd(tail);
                if (eocdPos >= 0)
                {
                    int commentLen = BinaryPrimitives.ReadUInt16LittleEndian(tail.AsSpan(eocdPos + 20));
                    comment = commentLen == 0 ? [] : tail.AsSpan(eocdPos + 22, commentLen).ToArray();
                    break;
                }
                if (tailLen == maxTail) break;
                int lastLeaf = stream is ChunkMapStream map ? map.ChunkMap.Slices[^1].Length : maxTail;
                tailLen = lastLeaf > tailLen ? Math.Min(lastLeaf, maxTail) : maxTail;
            }

            IReadOnlyList<ValidatedZipEntry>? validatedEntries = index is null ? wholeFile?.Entries : index.Entries;
            var validatedMap = validatedEntries?.ToDictionary(e => e.FullName, StringComparer.Ordinal);
            if (validatedMap is not null && validatedMap.Count != cdEntries.Count)
                throw new InvalidDataException(Error);
            var sortedByLocal = cdEntries.OrderBy(e => e.LocalHeaderOffset).ToArray();
            var nextByLocal = new Dictionary<string, long>(sortedByLocal.Length, StringComparer.Ordinal);
            for (int i = 0; i < sortedByLocal.Length; i++)
                nextByLocal[sortedByLocal[i].FullName] = i + 1 < sortedByLocal.Length ? sortedByLocal[i + 1].LocalHeaderOffset : cdOffset;

            var cdOrder = new List<RawZipEntry>(cdEntries.Count);
            foreach (var cd in cdEntries)
            {
                ValidatedZipEntry? v = null;
                if (validatedMap is not null && validatedMap.TryGetValue(cd.FullName, out var candidateV) &&
                    candidateV.LocalHeaderOffset == cd.LocalHeaderOffset &&
                    candidateV.CompressionMethod == cd.CompressionMethod &&
                    candidateV.Flags == cd.Flags &&
                    candidateV.CompressedSize == cd.CompressedSize &&
                    candidateV.UncompressedBytes == cd.UncompressedSize &&
                    candidateV.Crc32 == cd.Crc32 &&
                    candidateV.LocalRecordLength <= nextByLocal[cd.FullName] - cd.LocalHeaderOffset)
                    v = candidateV;
                if (validatedMap is not null && v is null)
                    throw new InvalidDataException(Error);
                cdOrder.Add(new RawZipEntry(cd, nextByLocal[cd.FullName], v));
            }
            var localOrder = cdOrder.OrderBy(e => e.Cd.LocalHeaderOffset).ToArray();
            return new RawZipArchive(stream, cdBytes, cdOrder, localOrder, zip64, comment,
                index?.MacroRelationshipScopeSha256 ?? wholeFile?.MacroRelationshipScope);
        }

        internal RawZipEntry Require(string name) =>
            _byName.TryGetValue(name, out var entry) ? entry : throw new InvalidDataException(Error);

        internal async ValueTask EnsureLocalHeaderLengthAsync(RawZipEntry entry, CancellationToken ct)
        {
            if (entry.LocalHeaderLength >= 0) return;
            var header = new byte[30];
            await ReadExactAtAsync(Stream, entry.Cd.LocalHeaderOffset, header, ct);
            if (BinaryPrimitives.ReadUInt32LittleEndian(header) != 0x04034b50)
                throw new InvalidDataException("Invalid ZIP local file header signature.");
            int nameLen = BinaryPrimitives.ReadUInt16LittleEndian(header.AsSpan(26));
            int extraLen = BinaryPrimitives.ReadUInt16LittleEndian(header.AsSpan(28));
            entry.LocalHeaderLength = 30 + nameLen + extraLen;
        }

        internal async ValueTask EnsureLocalRecordLengthsAsync(IEnumerable<RawZipEntry> entries, CancellationToken ct)
        {
            foreach (var entry in entries)
            {
                ct.ThrowIfCancellationRequested();
                if (entry.LocalRecordLength >= 0) continue;
                await EnsureLocalHeaderLengthAsync(entry, ct);
                long payloadEnd = entry.Cd.LocalHeaderOffset + entry.LocalHeaderLength + entry.Cd.CompressedSize;
                int descriptorLength = (entry.Cd.Flags & 8) != 0
                    ? await OfficePackageValidation.ValidateDataDescriptorAsync(Stream, payloadEnd, entry.NextBoundary, entry.Cd, ct)
                    : 0;
                entry.LocalRecordLength = checked(entry.LocalHeaderLength + entry.Cd.CompressedSize + descriptorLength);
            }
        }

        internal async ValueTask<byte[]> ReadRawLocalRecordAsync(RawZipEntry entry, CancellationToken ct)
        {
            await EnsureLocalRecordLengthsAsync([entry], ct);
            if (entry.LocalRecordLength > Array.MaxLength) throw new InvalidDataException(Error);
            var bytes = new byte[(int)entry.LocalRecordLength];
            await ReadExactAtAsync(Stream, entry.Cd.LocalHeaderOffset, bytes, ct);
            return bytes;
        }

        internal async ValueTask<byte[]> ReadUncompressedBytesAsync(RawZipEntry entry, long maxBytes, CancellationToken ct)
        {
            if (entry.Cd.UncompressedSize > maxBytes) throw new InvalidDataException(Error);
            await EnsureLocalHeaderLengthAsync(entry, ct);
            var compressed = new byte[checked((int)entry.Cd.CompressedSize)];
            if (compressed.Length > 0)
                await ReadExactAtAsync(Stream, entry.Cd.LocalHeaderOffset + entry.LocalHeaderLength, compressed, ct);
            if (entry.Cd.CompressionMethod == 0) return compressed;
            var uncompressed = new byte[checked((int)entry.Cd.UncompressedSize)];
            using var ms = new MemoryStream(compressed, writable: false);
            using var deflate = new DeflateStream(ms, CompressionMode.Decompress);
            await deflate.ReadExactlyAsync(uncompressed, ct);
            return uncompressed;
        }

        private static async ValueTask ReadExactAtAsync(Stream stream, long offset, byte[] buffer, CancellationToken ct)
        {
            stream.Position = offset;
            int total = 0;
            while (total < buffer.Length)
            {
                int read = await stream.ReadAsync(buffer.AsMemory(total), ct);
                if (read == 0) throw new InvalidDataException("Unexpected end of ZIP archive.");
                total += read;
            }
        }
    }
}
