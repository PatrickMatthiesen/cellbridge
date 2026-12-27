using System.Collections.Immutable;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

public sealed record WholeFileSaveResult(DocumentRevisionRecord Revision, bool IsReplay);
public sealed class WholeFileSaveConflictException(string message) : InvalidOperationException(message);

public sealed partial class CellBridgeDocumentService
{
    /// <summary>Stages a complete package as a canonical graph and atomically publishes its typed receipt and outbox.</summary>
    public async ValueTask<WholeFileSaveResult> SaveWholeFileAsync(Guid resourceId, Stream content,
        string operationKey, CellBridgeActor actor, string? hostLockToken = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(content);
        ArgumentNullException.ThrowIfNull(actor);
        ArgumentException.ThrowIfNullOrWhiteSpace(operationKey);
        if (operationKey.Length > 256) throw new ArgumentException("The save key exceeds 256 characters.", nameof(operationKey));
        if (hostLockToken is not null && (string.IsNullOrWhiteSpace(hostLockToken) || hostLockToken.Length > 1024))
            throw new ArgumentException("A host lock token must contain 1 to 1024 characters.", nameof(hostLockToken));

        var before = await provider.Documents.ReadControlAsync(resourceId, cancellationToken) ?? throw MissingDocument();
        actor = await AuthorizeActorAsync(actor, before.Head, DocumentAccess.Write, cancellationToken, fresh: true);
        Demand(actor, before.Head, DocumentAccess.Write);
        var identity = new SaveOperationIdentity(before.Head.LifecycleGeneration, SaveOperationFamily.WholeFile, 0, operationKey);
        var prior = await provider.Documents.ReadReceiptAsync(resourceId, identity, cancellationToken) ?? throw MissingDocument();
        if (prior.Receipt is null && DocumentControlReducer.ValidateWholeFile(before, Admission(actor, before.Head), hostLockToken) is { } lockError)
            throw new DocumentOperationLockException(lockError);

        await using var staged = OpenSaveStagingStream();
        var (length, sha256) = await DocumentStagingContent.CopyAndHashAsync(content, staged,
            "document bytes", Math.Min(provider.Limits.MaxDocumentBytes, Array.MaxLength), cancellationToken);
        var lockDigest = hostLockToken is null ? "none" : Convert.ToHexStringLower(SHA256.HashData(Encoding.UTF8.GetBytes(hostLockToken)));
        var digest = Convert.ToHexStringLower(SHA256.HashData(Encoding.UTF8.GetBytes(
            string.Create(CultureInfo.InvariantCulture, $"{length}:{sha256}:{lockDigest}"))));
        if (await ReplayAsync(cancellationToken) is { } replay) return replay;

        StorageLimits.Check("whole-file save receipts", before.Head.Counters.WholeFileSaveReceipts + 1L, provider.Limits.MaxWholeFileSaveReceipts);
        staged.Position = 0;
        var validatedDoc = await OfficePackageValidation.ValidateWholeFileAsync(staged, before.Head.Path, provider.Limits.MaxDocumentBytes, cancellationToken);
        using var stagingContent = new DocumentStagingContent(provider.Documents, provider.Content, Admission(actor, before.Head), provider.Limits);
        bool unchanged = false;
        if (before.Head.Package.Length == length)
        {
            if (before.Head.Package.ContentSha256 is { } existingFlat)
                unchanged = existingFlat == sha256;
            else
            {
                await using var currentStream = await provider.OpenSelectedPackageAsync(before.Head, before.Head.Package, cancellationToken);
                staged.Position = 0;
                unchanged = await StreamsEqualAsync(currentStream, staged, cancellationToken);
            }
        }
        PreparedDocumentPublication publication;
        if (unchanged)
        {
            publication = new(resourceId, Admission(actor, before.Head),
                new(before.Head.LifecycleGeneration, before.Head.AuthorityGeneration, before.Coordination.Generation,
                    before.Head.StateVersion, before.Head.ContentVersion, []),
                new(identity, digest, actor.Identity.Subject, before.Head.ContentVersion, before.Head.LatestRevisionNumber, null, null), [])
            { HostLockToken = hostLockToken };
        }
        else
        {
            var file = before.Partitions.Single(p => p.Kind == 0);
            var cell = IndexedDocumentGraph.Restore(before.Head.Package.Root.Cell);
            ExGuid Fresh() => new(1, Guid.NewGuid());
            var graphIdentity = new StorageManifestBuilder.StableIdentity(Fresh(), Fresh(), Fresh(), Fresh(),
                Fresh(), Fresh(), Fresh(), cell, Guid.NewGuid());
            var imported = await FileContentPartitionBuilder.BuildChunkedQueryChangesResponseAsync(
                1, staged, graphIdentity, file.Knowledge, validatedDoc.ChunkBoundaries, cancellationToken);
            var index = ((QueryChangesSubResponseData)imported.SubResponses[0].Data!).StorageIndexExtendedGuid;
            var package = imported.DataElementPackage!;
            var scope = new IndexedGraphScope(resourceId, before.Head.LifecycleGeneration, 0);
            var keys = IndexedDocumentGraph.ReadMetadata(scope,
                package.DataElements.Single(element => element.DataElementExtendedGuid.Equals(index))).Mappings.Select(m => m.Key).ToImmutableArray();
            var preparation = await provider.Documents.PrepareSaveAsync(resourceId,
                new(0, identity, keys) { IncludeBindings = true }, cancellationToken) ?? throw MissingDocument();
            if (preparation.Control.Head.StateVersion != before.Head.StateVersion)
            {
                if (await ReplayAsync(cancellationToken) is { } acceptedRetry) return acceptedRetry;
                Demand(actor, preparation.Control.Head, DocumentAccess.Write);
                throw new WholeFileSaveConflictException("The document changed while preparing the whole-file save.");
            }
            if (OfficeDocumentFormat.ForPath(before.Head.Path)?.MacroEnabled == true)
            {
                if (preparation.CurrentZipIndex is null && before.Head.Package.ZipIndexSha256 is not null)
                    throw new StorageCorruptionException("The current package is missing its ZIP validation index.");
                preparation.CurrentZipIndex?.ValidateFor(before.Head.Package, provider.Limits.MaxDocumentBytes);
                MacroPackageValidation.RequireUnchanged(preparation.CurrentZipIndex?.MacroPackage,
                    validatedDoc.MacroPackage, packageChanged: true);
            }
            var operation = new FsshttpbCellSubRequest(RequestTypes.PutChanges)
            { RequestId = 1, Data = new PutChangesSubRequestData { StorageIndex = index } };
            var admission = Admission(actor, before.Head);
            IndexedPreparedSave prepared;
            try
            {
                prepared = await IndexedPartitionSavePreparer.PrepareWholeFileAsync(preparation, operation, package,
                    admission, provider.Documents,
                    stagingContent, provider.Limits,
                    cancellationToken, new DocumentWriteContext(identity, digest, hostLockToken),
                    new(before.Head.Path, length, sha256, validatedDoc));
            }
            catch (StagingAdmissionChangedException)
            {
                if (await ReplayAsync(cancellationToken) is { } acceptedRetry) return acceptedRetry;
                throw new WholeFileSaveConflictException("The document changed while admitting whole-file content.");
            }
            if (prepared.ErrorCode is { } error)
            {
                if (error == "FileUnauthorizedAccess") throw new UnauthorizedAccessException("Write access denied.");
                throw new DocumentOperationLockException(error);
            }
            publication = prepared.Publication ?? throw new WholeFileSaveConflictException("The whole-file graph could not be prepared.");
            if (publication.Package is not { } descriptor || descriptor.Length != length || descriptor.ContentSha256 != sha256)
                throw new StorageCorruptionException("The prepared graph does not reproduce the supplied package.");
        }

        PublicationResult result;
        try { result = await stagingContent.PublishAsync(publication, cancellationToken); }
        catch (Exception error) when (error is StorageUnavailableException || error is OperationCanceledException && cancellationToken.IsCancellationRequested)
        {
            if (await ReplayAsync(CancellationToken.None) is { } accepted) return accepted;
            throw;
        }
        if (result.Status == PublicationStatus.Replay)
            return await ReplayAsync(cancellationToken) ?? throw new StorageCorruptionException("An accepted whole-file receipt is missing.");
        if (result.Status == PublicationStatus.Reprepare)
        {
            if (await ReplayAsync(cancellationToken) is { } acceptedRetry) return acceptedRetry;
            throw new WholeFileSaveConflictException("The document changed while preparing the whole-file save.");
        }
        if (result.Status == PublicationStatus.ProtocolError)
        {
            if (result.ErrorCode == "FileUnauthorizedAccess") throw new UnauthorizedAccessException("Write access denied.");
            if (result.ErrorCode is "CoherencyFailure" or "InvalidRequest") throw new WholeFileSaveConflictException(result.ErrorMessage ?? "The whole-file save conflicts with current state.");
            throw new DocumentOperationLockException(result.ErrorCode ?? "CellRequestFail");
        }
        var selected = await provider.Documents.ReadRevisionAsync(resourceId, result.Receipt!.RevisionNumber, cancellationToken) ?? throw MissingDocument();
        var revision = selected.Revision ?? throw new StorageCorruptionException("The accepted whole-file revision is missing.");
        actor = await AuthorizeActorAsync(actor, selected.Current, DocumentAccess.Write, cancellationToken);
        Demand(actor, selected.Current, DocumentAccess.Write);
        return new(revision, false);

        async ValueTask<WholeFileSaveResult?> ReplayAsync(CancellationToken ct)
        {
            var readReceipt = await provider.Documents.ReadReceiptAsync(resourceId, identity, ct) ?? throw MissingDocument();
            actor = await AuthorizeActorAsync(actor, readReceipt.Current, DocumentAccess.Write, ct);
            Demand(actor, readReceipt.Current, DocumentAccess.Write);
            if (readReceipt.Current.LifecycleGeneration != before.Head.LifecycleGeneration)
                throw new WholeFileSaveConflictException("The document lifecycle changed while preparing the whole-file save.");
            if (readReceipt.Receipt is not { } receipt) return null;
            if (receipt.OwnerSubject != actor.Identity.Subject || receipt.Digest != digest)
                throw new WholeFileSaveConflictException("The whole-file save key was reused by another actor or with different content or lock authority.");
            var selection = await provider.Documents.ReadRevisionAsync(resourceId, receipt.RevisionNumber, ct) ?? throw MissingDocument();
            var accepted = selection.Revision ?? throw new StorageCorruptionException("The accepted whole-file revision is missing.");
            var current = await provider.Documents.ReadReceiptAsync(resourceId, identity, ct) ?? throw MissingDocument();
            actor = await AuthorizeActorAsync(actor, current.Current, DocumentAccess.Write, ct);
            Demand(actor, current.Current, DocumentAccess.Write);
            if (current.Current.LifecycleGeneration != before.Head.LifecycleGeneration || current.Receipt != receipt)
                throw new WholeFileSaveConflictException("The accepted whole-file save changed during response preparation.");
            return new(accepted, true);
        }
    }

    private static async ValueTask<bool> StreamsEqualAsync(Stream first, Stream second, CancellationToken ct)
    {
        var a = new byte[64 * 1024];
        var b = new byte[64 * 1024];
        while (true)
        {
            int ra = await ReadFullAsync(first, a, ct);
            int rb = await ReadFullAsync(second, b, ct);
            if (ra != rb || !a.AsSpan(0, ra).SequenceEqual(b.AsSpan(0, rb)))
                return false;
            if (ra == 0)
                return true;
        }

        static async ValueTask<int> ReadFullAsync(Stream stream, byte[] buffer, CancellationToken ct)
        {
            int total = 0;
            while (total < buffer.Length)
            {
                int n = await stream.ReadAsync(buffer.AsMemory(total), ct);
                if (n == 0) break;
                total += n;
            }
            return total;
        }
    }
}
