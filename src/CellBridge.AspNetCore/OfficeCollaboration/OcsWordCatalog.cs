using System.Buffers.Binary;
using System.Xml;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.Caching.Memory;

namespace CellBridge.AspNetCore;

// A DOCX can be edited over MS-FSSHTTP even when the binary collaboration
// format cannot describe its content. Decide before advertising OCS.
internal sealed class OcsWordCatalog(StorageProvider provider, OcsBlobBudget budget) : IDisposable
{
    private readonly MemoryCache eligibility = new(new MemoryCacheOptions { SizeLimit = 1024 });

    internal async ValueTask<bool> CanOpenAsync(DocumentHead head, CancellationToken ct)
    {
        string key = head.Package.ZipIndexSha256!;
        if (eligibility.TryGetValue(key, out bool supported)) return supported;

        try
        {
            await using var selection = await provider.OpenSelectedPackageAsync(head, head.Package, ct);
            if (selection is not ChunkMapStream { ZipIndex: { } zip } chunks) return false;
            var (_, document, source, _) = await ReadAsync(head.ResourceId, chunks, zip, ct);
            source.Dispose();
            OcsWordBinaryWriter.Write(document, OcsWordOutput.Discard, ct);
            supported = true;
        }
        catch (Exception ex) when (ex is InvalidDataException or XmlException or OcsUnsupportedException)
        {
            supported = false;
        }
        catch (OcsCapacityException) { return false; }
        eligibility.Set(key, supported, new MemoryCacheEntryOptions { Size = 1, SlidingExpiration = TimeSpan.FromMinutes(10) });
        return supported;
    }

    internal async ValueTask<OcsWord> OpenAsync(Guid resourceId, ChunkMapStream chunks, ValidatedZipIndex zip,
        Dictionary<string, OcsValue> entries, CancellationToken ct)
    {
        var (xml, document, source, expandedBytes) = await ReadAsync(resourceId, chunks, zip, ct);
        using var sourceLease = source;
        var value = entries[OcsWord.WireDocumentKey];
        source.CompleteGenerated(value.BlobReference);
        return OcsWord.Create(xml, document, entries, new(value, source, expandedBytes), budget, ct);
    }

    private async ValueTask<(OcsWordXml Xml, OcsWordDocument Document, OcsBlob Source, uint ExpandedBytes)>
        ReadAsync(Guid resourceId, ChunkMapStream chunks, ValidatedZipIndex zip, CancellationToken ct)
    {
        if (zip.Entries.Any(e => !OcsWord.IsPackagePart(e.FullName))) throw new OcsUnsupportedException();
        var parts = zip.Entries.Where(e => e.FullName is OcsWord.DocumentPath or "word/settings.xml" or
            "word/styles.xml" or "word/theme/theme1.xml").ToArray();
        if (parts.Any(e => e.UncompressedBytes > OcsPartBuffer.Limit) ||
            parts.Sum(e => (long)e.CompressedSize) > OcsBlobBudget.MaxRoomBytes) throw new OcsUnsupportedException();

        chunks.PlanBatchReads(parts.Select(OcsPackage.PayloadRange).ToArray());
        var data = new Dictionary<string, (OcsBlob Blob, ValidatedZipEntry Entry)>(StringComparer.Ordinal);
        try
        {
            foreach (var part in parts)
            {
                ct.ThrowIfCancellationRequested();
                data.Add(part.FullName, (await OcsPartBuffer.ReadAsync(chunks, part, budget, ct), part));
            }

            using var source = Open(OcsWord.DocumentPath) ?? throw new OcsUnsupportedException();
            var xml = OcsWordXml.Read(source, ct);
            using var settings = Open("word/settings.xml");
            using var styles = Open("word/styles.xml");
            using var theme = Open("word/theme/theme1.xml");
            var (defaults, documentId) = OcsWordDefaultsXml.Read(settings, styles, theme, ct);
            // A package can omit w14:docId. Use the same ID on all hosts and
            // after a checkpoint even when every character has changed.
            if (documentId == 0)
            {
                Span<byte> id = stackalloc byte[16];
                resourceId.TryWriteBytes(id);
                documentId = Math.Max(1u, BinaryPrimitives.ReadUInt32LittleEndian(id) & int.MaxValue);
            }
            var document = xml.Document with { Defaults = defaults, DocumentId = documentId };
            var sourcePart = data[OcsWord.DocumentPath];
            return (xml, document, sourcePart.Blob.Retain(), (uint)sourcePart.Entry.UncompressedBytes);
        }
        finally
        {
            foreach (var part in data.Values) part.Blob.Dispose();
        }

        Stream? Open(string name) =>
            data.TryGetValue(name, out var part) ? OcsPartBuffer.Open(part.Blob, part.Entry) : null;
    }

    public void Dispose() => eligibility.Dispose();
}
