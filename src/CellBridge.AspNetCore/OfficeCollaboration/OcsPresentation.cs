using CellBridge.Client;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

// PowerPoint addresses parts by their slide and creation IDs. Keep the saved ZIP
// names intact and retain wire bytes only where the two representations differ.
internal sealed class OcsPresentation(IReadOnlyDictionary<string, string> hostToWire, OcsBlobBudget budget) : IDisposable
{
    internal const string Manifest = "[Content_Types].xml";
    private static readonly (string Id, OcsBlobSource Blob) Accepted = CreateAcceptedResponse();
    private readonly HashSet<string> shadowedNames = new(hostToWire.Keys, StringComparer.Ordinal);
    private readonly Dictionary<string, string> wireToHost =
        hostToWire.ToDictionary(pair => pair.Value, pair => pair.Key, StringComparer.Ordinal);
    private readonly Dictionary<string, OcsStoredPart> overrides = new(StringComparer.Ordinal);
    private int reservedBytes;
    private readonly OcsBlobBudget pages = budget;

    internal static bool IsMetadata(string name) =>
        name == Manifest || name.EndsWith(".rels", StringComparison.Ordinal);

    // PowerPoint checks the application result separately from ChangeAccepted.
    // The optional AppResponse points to a UTF-8 blob outside the ZIP dictionary.
    internal static OcsReply Acknowledge(Dictionary<string, object> control, OcsBlobOptions options)
    {
        if (!options.ShouldSend(Accepted.Id)) return new(200, control);
        control["AppResponse"] = new[] { Accepted.Id };
        return new(200, control) { Blobs = [Accepted.Blob] };
    }

    private static (string Id, OcsBlobSource Blob) CreateAcceptedResponse()
    {
        var payload = """{"Result":1}"""u8.ToArray();
        var hash = new OcsBlobHash();
        hash.Append(payload);
        var id = hash.Finish();
        return (id, new(OcsFrameCodec.BlobReferenceToFrameName(id), payload.Length,
            _ => ValueTask.FromResult<Stream>(new MemoryStream(payload, writable: false))));
    }

    internal static async ValueTask<OcsPresentation> CreateAsync(ChunkMapStream chunks, ValidatedZipIndex zip,
        Dictionary<string, OcsValue> entries, IReadOnlyDictionary<string, string> aliases, OcsBlobBudget budget,
        CancellationToken ct)
    {
        var result = new OcsPresentation(aliases, budget);
        try
        {
            foreach (var (host, wire) in aliases)
            {
                if (entries.Remove(host, out var value)) entries.Add(wire, value);
            }
            var metadata = zip.Entries.Where(e => e.FullName == Manifest ||
                aliases.Count != 0 && IsMetadata(e.FullName)).ToArray();
            if (metadata.Sum(e => e.UncompressedBytes) > OcsBlobBudget.MaxExpandedBytes)
                throw new OcsCapacityException();
            chunks.PlanBatchReads(metadata.Select(OcsPackage.PayloadRange).ToArray());
            foreach (var entry in metadata)
            {
                ct.ThrowIfCancellationRequested();
                string key = aliases.GetValueOrDefault(entry.FullName, entry.FullName);
                using var original = await OcsPartBuffer.ReadAsync(chunks, entry, budget, ct);
                using var input = OcsPartBuffer.Open(original, entry);
                using var output = new OcsPartBuffer(budget);
                OcsStoredPart part;
                if (OcsPresentationNames.Rewrite(entry.FullName, input, output, aliases, ct))
                {
                    part = output.Finish();
                    entries[key] = part.Value;
                }
                else if (key == Manifest)
                {
                    // A later membership change can require new host overrides
                    // even when the client sends no new content-type dictionary.
                    part = new(entries[key], original.Retain(), (uint)entry.UncompressedBytes);
                }
                else continue;

                result.overrides.Add(key, part);
                result.reservedBytes += part.Blob.ReservedBytes;
                if (result.reservedBytes > OcsBlobBudget.MaxRoomBytes) throw new OcsCapacityException();
            }
            return result;
        }
        catch
        {
            result.Dispose();
            throw;
        }
    }

    internal OcsStoredPart? GetOverride(string key) => overrides.GetValueOrDefault(key);

    internal OcsPresentation Copy()
    {
        var copy = new OcsPresentation(wireToHost.ToDictionary(p => p.Value, p => p.Key, StringComparer.Ordinal), pages);
        foreach (var (key, part) in overrides) copy.RestoreOverride(key, part);
        return copy;
    }

    internal void RestoreOverride(string key, OcsStoredPart? part)
    {
        if (overrides.Remove(key, out var previous))
        {
            reservedBytes -= previous.Blob.ReservedBytes;
            previous.Blob.Dispose();
        }
        if (part is null) return;
        overrides[key] = part with { Blob = part.Blob.Retain() };
        reservedBytes += part.Blob.ReservedBytes;
        if (reservedBytes > OcsBlobBudget.MaxRoomBytes) throw new OcsCapacityException();
    }

    internal string HostName(string key)
    {
        if (shadowedNames.Contains(key))
            throw new InvalidDataException("A PowerPoint update used a shadowed package name.");
        return wireToHost.GetValueOrDefault(key, key);
    }

    internal IEnumerable<string> AliasedParts => wireToHost.Keys.Where(key => !IsMetadata(key));

    internal bool RemovePartAlias(string key)
    {
        if (IsMetadata(key) || !wireToHost.Remove(key, out var host)) return false;
        shadowedNames.Remove(host);
        // The relationship alias follows its source part, even before a .rels exists.
        wireToHost.Remove(OcsPresentationNames.RelationshipsPath(key));
        shadowedNames.Remove(OcsPresentationNames.RelationshipsPath(host));
        return true;
    }

    public void Dispose()
    {
        foreach (var part in overrides.Values) part.Blob.Dispose();
        overrides.Clear();
    }

    internal Edit BeginEdit(bool membershipChanged) => new(this, membershipChanged);

    // Stage both views while the room is locked. Only install new wire bytes
    // after the graph-aware publication has returned its committed receipt.
    internal sealed class Edit(OcsPresentation owner, bool membershipChanged) : IDisposable
    {
        private readonly Dictionary<string, OcsStoredPart?> incoming = new(StringComparer.Ordinal);
        private readonly List<OcsBlob> generated = [];
        private Dictionary<string, OcsStoredPart>? knownMetadata;
        private int reserved = owner.reservedBytes;
        private long expanded;

        // A new slide can reuse another slide's wire relationships without
        // transmitting the same blob again. Only reuse verified room bytes.
        internal OcsBlob? FindMetadata(OcsValue value, OcsZipAttributes attributes)
        {
            if (knownMetadata is null)
            {
                knownMetadata = new(StringComparer.Ordinal);
                foreach (var part in owner.overrides.Values)
                    knownMetadata.TryAdd(part.Value.BlobReference, part);
            }
            return knownMetadata.TryGetValue(value.BlobReference, out var source) &&
                OcsZipAttributes.Decode(source.Value.Attributes, allowMergeHash: true) == attributes
                ? source.Blob : null;
        }

        internal void Record(string key, OcsStoredPart? part)
        {
            if (key == Manifest && part is null) throw new InvalidDataException("Missing PowerPoint content types.");
            expanded += part?.ExpandedBytes ?? 0;
            if (expanded > OcsBlobBudget.MaxExpandedBytes) throw new OcsCapacityException();
            incoming.Add(key, part);
        }

        internal async ValueTask PrepareAsync(ChunkMapStream parent,
            Dictionary<string, CompressedPackagePart?> changes, CancellationToken ct)
        {
            foreach (var (key, part) in incoming)
            {
                ct.ThrowIfCancellationRequested();
                reserved -= owner.GetOverride(key)?.Blob.ReservedBytes ?? 0;
                reserved += part?.Blob.ReservedBytes ?? 0;
                if (part is null || key == Manifest) continue;
                using var input = OcsPartBuffer.Open(part, ct);
                using var output = new OcsPartBuffer(owner.pages);
                if (OcsPresentationNames.Rewrite(key, input, output, owner.wireToHost, ct))
                    Replace(owner.HostName(key), output.Finish(), changes);
            }
            if (reserved > OcsBlobBudget.MaxRoomBytes) throw new OcsCapacityException();
            if (!incoming.TryGetValue(Manifest, out var uploaded) && !membershipChanged) return;

            var index = parent.ZipIndex!;
            var names = index.Entries.Select(e => e.FullName).ToHashSet(StringComparer.Ordinal);
            foreach (var (path, value) in changes)
            {
                if (value is null) names.Remove(path);
                else names.Add(path);
            }

            var manifest = index.Entries.Single(e => e.FullName == Manifest);
            using var original = await OcsPartBuffer.ReadAsync(parent, manifest, owner.pages, ct);
            using var previous = OcsPartBuffer.Open(original, manifest);
            using var wire = uploaded is null ? null : OcsPartBuffer.Open(uploaded, ct);
            using var host = new OcsPartBuffer(owner.pages);
            OcsPresentationContentTypes.WriteHost(previous, wire, host, names, owner.wireToHost, ct);
            Replace(Manifest, host.Finish(), changes);
        }

        private void Replace(string name, OcsStoredPart part, Dictionary<string, CompressedPackagePart?> changes)
        {
            generated.Add(part.Blob);
            var attributes = OcsZipAttributes.Decode(part.Value.Attributes);
            changes[name] = new(attributes.Method, part.Blob.Blocks, attributes.Crc32, part.ExpandedBytes);
        }

        internal void Commit()
        {
            // One update can remove a source and reuse its bytes under a new name.
            foreach (var part in incoming.Values) part?.Blob.Retain();
            foreach (var (key, part) in incoming)
            {
                if (owner.overrides.Remove(key, out var old)) old.Blob.Dispose();
                if (part is not null) owner.overrides.Add(key, part);
            }
            owner.reservedBytes = reserved;
        }

        public void Dispose()
        {
            foreach (var blob in generated) blob.Dispose();
        }
    }
}
