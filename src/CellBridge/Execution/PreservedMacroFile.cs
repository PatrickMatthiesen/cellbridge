using System.Security.Cryptography;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>Only a validated Office rewrite with different VBA-owned bytes needs a new package.</summary>
internal sealed record PreservedMacroFile(
    FileStream? Content,
    IndexedPartitionSavePreparer.ValidatedWholeFile? File,
    MacroPackagePreservation.PreservedDeltaPlan? DeltaPlan = null)
    : IAsyncDisposable
{
    public ValueTask DisposeAsync() => Content is null ? ValueTask.CompletedTask : Content.DisposeAsync();

    internal static async ValueTask<PreservedMacroFile?> PrepareAsync(SavePreparationRead preparation, Stream candidate,
        ValidatedMacroPackage? after, bool packageChanged, IIndexedSaveSource source, IContentStore content,
        StorageLimits limits, CancellationToken ct, ValidatedZipIndex? candidateIndex = null,
        OfficePackageValidation.ValidatedDocumentResult? wholeCandidate = null)
    {
        var before = preparation.CurrentZipIndex?.MacroPackage;
        if (before is null || after is null || before.ReadOnly || after.ReadOnly ||
            before.Extension != after.Extension || before.VbaEnvelopeSha256 == after.VbaEnvelopeSha256)
        {
            MacroPackageValidation.RequireUnchanged(before, after, packageChanged);
            return null;
        }

        // Resolve the original from the same fenced bindings as the incoming edit. Never use
        // proposed objects to supply the project that will be copied into the published file.
        var head = preparation.Control.Head;
        var map = await IndexedDocumentGraph.LoadPackageChunkMapAsync(head.Package.Root, preparation.Partition.Bindings,
            source, limits, ct);
        if (map.TotalLength != head.Package.Length || map.PackageDigest != head.Package.PackageDigest)
            throw new StorageCorruptionException("The selected graph disagrees with the stored macro-enabled package.");
        await using var original = new ChunkMapStream(map, content, limits.MaxObjectBytes);
        long maximum = Math.Min(limits.MaxDocumentBytes, Array.MaxLength);

        // Delta saves backed by a ChunkMapStream plan raw segments so untouched media chunks
        // are reused directly by their existing graph leaves without reading or rewriting them.
        if (candidate is ChunkMapStream candidateChunks && candidateIndex is not null)
        {
            var plan = await MacroPackagePreservation.PlanDeltaAsync(original, candidateChunks,
                preparation.CurrentZipIndex, candidateIndex, before, after, maximum, ct);
            return plan is null ? null : new PreservedMacroFile(null, null, plan);
        }

        var output = CellBridgeDocumentService.OpenSaveStagingStream();
        try
        {
            if (await MacroPackagePreservation.PreserveAsync(original, candidate, output, before, after, maximum, ct,
                preparation.CurrentZipIndex, candidateIndex, wholeCandidate))
            {
                StorageLimits.Check("document bytes", output.Length, maximum);
                output.Position = 0;
                var validated = await OfficePackageValidation.ValidateWholeFileAsync(output, head.Path, maximum, ct);
                output.Position = 0;
                var digest = Convert.ToHexStringLower(await SHA256.HashDataAsync(output, ct));
                output.Position = 0;
                return new(output, new(head.Path, output.Length, digest, validated));
            }
        }
        catch
        {
            await output.DisposeAsync();
            throw;
        }
        await output.DisposeAsync();
        return null;
    }
}
