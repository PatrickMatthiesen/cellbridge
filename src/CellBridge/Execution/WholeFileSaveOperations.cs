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
    public ValueTask<WholeFileSaveResult> SaveWholeFileAsync(Guid resourceId, Stream content,
        string operationKey, CellBridgeActor actor, string? hostLockToken = null,
        CancellationToken cancellationToken = default) =>
        SaveWholeFileCoreAsync(resourceId, content, operationKey, actor, null, hostLockToken, cancellationToken);

    /// <summary>Saves against the specified lifecycle and application revision, or replays an exact accepted retry.</summary>
    /// <remarks>UTF-8 .md and .txt notes accept conditional writes without acquiring a lease when no lock is active.</remarks>
    public ValueTask<WholeFileSaveResult> SaveWholeFileIfCurrentAsync(Guid resourceId, Stream content,
        string operationKey, CellBridgeActor actor, long expectedLifecycleGeneration, ulong expectedRevision,
        string? hostLockToken = null, CancellationToken cancellationToken = default) =>
        SaveWholeFileCoreAsync(resourceId, content, operationKey, actor, (expectedLifecycleGeneration, expectedRevision),
            hostLockToken, cancellationToken);

    internal ValueTask<WholeFileSaveResult> RestoreNoteIfCurrentAsync(Guid resourceId, ulong sourceRevision,
        Guid operationId, CellBridgeActor actor, long expectedLifecycleGeneration, ulong expectedRevision,
        Func<CancellationToken, ValueTask<Stream>> openSource, CancellationToken cancellationToken)
    {
        // The source is immutable within this lifecycle, so the restore request
        // can be matched even if retention has since removed its source bytes.
        var digestInput = string.Create(CultureInfo.InvariantCulture,
            $"note-restore:{expectedLifecycleGeneration}:{expectedRevision}:{sourceRevision}");
        var digest = Convert.ToHexStringLower(SHA256.HashData(Encoding.UTF8.GetBytes(digestInput)));
        return SaveWholeFileCoreAsync(resourceId, null, $"notes:restore:{operationId:D}", actor,
            (expectedLifecycleGeneration, expectedRevision), null, cancellationToken, restore: new(digest, openSource));
    }

    internal static long WholeFileLimit(string path, StorageLimits limits) =>
        OfficeDocumentFormat.ForPath(path) is not null
            ? limits.MaxDocumentBytes : Math.Min(limits.MaxDocumentBytes, Array.MaxLength);

    private sealed record VerifiedUpload(FileStream Content, string Sha256);

    private sealed record NoteRestore(string Digest, Func<CancellationToken, ValueTask<Stream>> OpenSource);

    private async ValueTask<WholeFileSaveResult> SaveWholeFileCoreAsync(Guid resourceId, Stream? content,
        string operationKey, CellBridgeActor actor, (long Lifecycle, ulong Revision)? expected, string? hostLockToken,
        CancellationToken cancellationToken, OneNoteWrite? online = null, NoteRestore? restore = null,
        VerifiedUpload? verified = null, ResumableFileTransfer? transfer = null)
    {
        if (restore is null && online is null && transfer is null) ArgumentNullException.ThrowIfNull(content);
        ArgumentNullException.ThrowIfNull(actor);
        ArgumentException.ThrowIfNullOrWhiteSpace(operationKey);
        if (operationKey.Length > 256) throw new ArgumentException("The save key exceeds 256 characters.", nameof(operationKey));
        if (hostLockToken is not null && (string.IsNullOrWhiteSpace(hostLockToken) || hostLockToken.Length > 1024))
            throw new ArgumentException("A host lock token must contain 1 to 1024 characters.", nameof(hostLockToken));

        var before = await provider.Documents.ReadControlAsync(resourceId, cancellationToken) ?? throw TargetChangedOrMissing();
        actor = await AuthorizeActorAsync(actor, before.Head, DocumentAccess.Write, cancellationToken, fresh: true);
        Demand(actor, before.Head, DocumentAccess.Write);
        if (before.Head.Package.IsOneNoteOnline != (online is not null))
            throw new InvalidOperationException("Online OneNote files require native cell updates.");
        if (online is not null && before.Coordination.Generation != online.Coordination)
            throw new WholeFileSaveConflictException("The selected notebook file lock changed.");
        if (expected is { } target && before.Head.LifecycleGeneration != target.Lifecycle)
            throw new WholeFileSaveConflictException("The selected document lifecycle changed.");
        RequireNoteFormat(before.Head);
        var identity = new SaveOperationIdentity(before.Head.LifecycleGeneration, SaveOperationFamily.WholeFile, 0, operationKey);
        var prior = await provider.Documents.ReadReceiptAsync(resourceId, identity, cancellationToken) ?? throw TargetChangedOrMissing();
        string? digest = restore?.Digest ?? online?.Digest;
        Stream? source = null;
        if (restore is not null)
        {
            if (await ReplayAsync(cancellationToken, prior, requireExpected: false) is { } accepted) return accepted;
            try { source = await restore.OpenSource(cancellationToken); }
            catch (KeyNotFoundException)
            {
                // A concurrent retry can publish and prune the source after the initial receipt lookup.
                if (await ReplayAsync(cancellationToken, requireExpected: false) is { } raced) return raced;
                throw;
            }
        }
        await using var restoreContent = source;
        var limit = WholeFileLimit(before.Head.Path, provider.Limits);
        var rooms = actor.CollaborationScope is null ? provider.Documents as ICollaborationRepository : null;
        if (prior.Receipt is null)
        {
            RequireExpected(before.Head);
            RequireExpected(prior.Current);
            if (DocumentControlReducer.ValidateWholeFile(before, Admission(actor, before.Head), hostLockToken,
                expected?.Revision) is { } lockError)
                throw new DocumentOperationLockException(lockError);
            // Ordinary saves compare the staged bytes first. An unchanged save can
            // record a receipt without replacing the pending room's base package.
            if (transfer is not null && verified is null && online is null && restore is null)
                await IndexedPartitionSavePreparer.CheckPendingAsync(rooms, resourceId, cancellationToken);
        }

        if (transfer is not null)
        {
            // An accepted retry needs no transport. On a fresh upload, check the lock,
            // actor and selected version again after the potentially long transfer.
            var version = expected!.Value;
            var checkpoint = transfer.Bind(limit,
                ["save", actor.Identity.Subject, operationKey, resourceId.ToString("N"),
                    FormattableString.Invariant($"{version.Lifecycle}/{version.Revision}")], logger);
            if (prior.Receipt is not null)
            {
                digest = SaveDigest(transfer.Length, checkpoint.Sha256);
                if (await ReplayAsync(cancellationToken, prior) is { } accepted)
                {
                    checkpoint.TryCleanup();
                    return accepted;
                }
            }
            return await checkpoint.ReceiveAsync(
                (file, hash) => SaveWholeFileCoreAsync(resourceId, file, operationKey, actor,
                    expected, hostLockToken, cancellationToken, verified: new(file, hash)), cancellationToken);
        }

        await using var owned = online is null && verified is null ? OpenSaveStagingStream() : null;
        var staged = verified?.Content ?? owned;
        long length;
        string? sha256;
        if (online is not null)
        {
            length = online.Plan?.TotalLength ?? before.Head.Package.Length;
            StorageLimits.Check("document bytes", length, Math.Min(provider.Limits.MaxDocumentBytes, Array.MaxLength));
            sha256 = null;
        }
        else
        {
            if (verified is not null)
            {
                length = verified.Content.Length;
                StorageLimits.Check("document bytes", length, limit);
                sha256 = verified.Sha256;
            }
            else (length, sha256) = await DocumentStagingContent.CopyAndHashAsync(restoreContent ?? content!, staged!,
                "document bytes", limit, cancellationToken);
        }
        // A native upload has client-chosen identities. Its generated merged
        // index and server serials may differ across concurrent retries.
        digest ??= SaveDigest(length, sha256);
        if (await ReplayAsync(cancellationToken) is { } replay) return replay;

        StorageLimits.Check("whole-file save receipts", before.Head.Counters.WholeFileSaveReceipts + 1L, provider.Limits.MaxWholeFileSaveReceipts);
        var hostExtension = HostFileValidation.ExtensionForPath(before.Head.Path);
        OfficePackageValidation.ValidatedDocumentResult? validatedDoc = null;
        if (staged is not null)
        {
            staged.Position = 0;
            if (hostExtension is null)
            {
                validatedDoc = await OfficePackageValidation.ValidateWholeFileAsync(staged, before.Head.Path,
                    provider.Limits.MaxDocumentBytes, cancellationToken,
                    CollectOfficeCollaborationIdsFor(before.Head.Path) && sha256 != before.Head.Package.ContentSha256);
            }
            else if (before.Head.Package.IsOneNoteOnline)
                await OneNoteOnlinePackage.ReadAsync(staged, hostExtension, provider.Limits, cancellationToken);
            else
                await HostFileValidation.ValidateAsync(staged, hostExtension, provider.Limits.MaxDocumentBytes, cancellationToken);
        }
        using var stagingContent = new DocumentStagingContent(provider.Documents, provider.Content, Admission(actor, before.Head), provider.Limits);
        bool unchanged = online is { Plan: null };
        if (staged is not null && before.Head.Package.Length == length && before.Head.Package.HostFileExtension == hostExtension)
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
                    before.Head.StateVersion, before.Head.ContentVersion, []) { ExpectedRevisionNumber = expected?.Revision },
                new(identity, digest, actor.Identity.Subject, before.Head.ContentVersion, before.Head.LatestRevisionNumber, null, null), [])
            { HostLockToken = hostLockToken };
        }
        else
        {
            var file = before.Partitions.Single(p => p.Kind == 0);
            var graph = new WholeFileGraph(before.Head.Package.Root.Cell);
            var preparation = await provider.Documents.PrepareSaveAsync(resourceId,
                new(0, identity, graph.MappingKeys) { IncludeBindings = true }, cancellationToken) ?? throw TargetChangedOrMissing();
            if (preparation.Control.Head.StateVersion != before.Head.StateVersion ||
                expected is { } selectedVersion && (preparation.Control.Head.LifecycleGeneration != selectedVersion.Lifecycle ||
                    preparation.Control.Head.LatestRevisionNumber != selectedVersion.Revision))
            {
                if (await ReplayAsync(cancellationToken) is { } acceptedRetry) return acceptedRetry;
                Demand(actor, preparation.Control.Head, DocumentAccess.Write);
                throw new WholeFileSaveConflictException("The document changed while preparing the whole-file save.");
            }
            bool macro = OfficeDocumentFormat.ForPath(before.Head.Path)?.MacroEnabled == true;
            if (macro)
            {
                if (preparation.CurrentZipIndex is null && before.Head.Package.ZipIndexSha256 is not null)
                    throw new StorageCorruptionException("The current package is missing its ZIP validation index.");
                preparation.CurrentZipIndex?.ValidateFor(before.Head.Package, provider.Limits.MaxDocumentBytes);
            }
            // The receipt identifies the submitted bytes. Only the graph and its validation
            // index describe the normalized bytes that readers will receive.
            await using var preserved = macro
                ? await PreservedMacroFile.PrepareAsync(preparation, staged!, validatedDoc?.MacroPackage,
                    true, provider.Documents, stagingContent, provider.Limits, cancellationToken, wholeCandidate: validatedDoc)
                : null;
            IndexedPartitionSavePreparer.ValidatedWholeFile selectedFile;
            var admission = Admission(actor, before.Head);
            IndexedPreparedSave prepared;
            try
            {
                FsshttpbCellSubRequest operation;
                DataElementPackage package;
                if (online is { PreviousChunks: { } prevChunks, Plan: { } deltaPlan })
                {
                    (operation, package, var packageDigest) = await graph.BuildFromOneNoteDeltaAsync(
                        1, prevChunks, deltaPlan, cancellationToken);
                    selectedFile = new(before.Head.Path, deltaPlan.TotalLength, Sha256: null, ValidatedZip: null, PackageDigest: packageDigest);
                }
                else
                {
                    selectedFile = preserved?.File ?? new IndexedPartitionSavePreparer.ValidatedWholeFile(
                        before.Head.Path, length, sha256, validatedDoc);
                    var stream = preserved?.Content ?? staged!;
                    if (selectedFile.Length > PendingSaveContent.MaxBytes && selectedFile.ValidatedZip is not null)
                    {
                        var scope = new IndexedGraphScope(resourceId, before.Head.LifecycleGeneration, 0);
                        selectedFile = selectedFile with
                        {
                            Streamed = new(scope, stagingContent, provider.Limits, stream, creating: false),
                        };
                    }
                    (operation, package) = await graph.BuildAsync(1, stream, file.Knowledge,
                        selectedFile, cancellationToken);
                }
                prepared = await IndexedPartitionSavePreparer.PrepareWholeFileAsync(preparation, operation, package,
                    admission, provider.Documents,
                    stagingContent, provider.Limits,
                    cancellationToken, new DocumentWriteContext(identity, digest, hostLockToken) { ExpectedRevisionNumber = expected?.Revision },
                    selectedFile with { CheckPendingRoom = rooms is not null });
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
            if (publication.Package is not { } descriptor || descriptor.Length != selectedFile.Length ||
                (selectedFile.Sha256 is not null ? descriptor.ContentSha256 != selectedFile.Sha256 : descriptor.PackageDigest != selectedFile.PackageDigest))
                throw new StorageCorruptionException("The prepared graph does not reproduce the selected package.");
        }

        PublicationResult result;
        try { result = await PublishWithCollaborationFenceAsync(before.Head, actor, stagingContent, publication, cancellationToken); }
        catch (Exception error) when (error is StorageUnavailableException || error is OperationCanceledException && cancellationToken.IsCancellationRequested)
        {
            if (await ReplayAsync(CancellationToken.None) is not { } accepted) throw;
            NotifyFilePublished(publication, accepted.Revision.Package, accepted.Revision.ContentVersion,
                accepted.Revision.RevisionNumber);
            return accepted;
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
            RequireExpected(result.Current);
            if (result.ErrorCode == "FileUnauthorizedAccess") throw new UnauthorizedAccessException("Write access denied.");
            if (result.ErrorCode is "CoherencyFailure" or "InvalidRequest") throw new WholeFileSaveConflictException(result.ErrorMessage ?? "The whole-file save conflicts with current state.");
            throw new DocumentOperationLockException(result.ErrorCode ?? "CellRequestFail");
        }
        var selected = await provider.Documents.ReadRevisionAsync(resourceId, result.Receipt!.RevisionNumber, cancellationToken) ?? throw MissingDocument();
        var revision = selected.Revision ?? throw new StorageCorruptionException("The accepted whole-file revision is missing.");
        actor = await AuthorizeActorAsync(actor, selected.Current, DocumentAccess.Write, cancellationToken);
        Demand(actor, selected.Current, DocumentAccess.Write);
        return new(revision, false);

        string SaveDigest(long length, string? sha256)
        {
            var lockDigest = hostLockToken is null ? "none" : Convert.ToHexStringLower(SHA256.HashData(Encoding.UTF8.GetBytes(hostLockToken)));
            var digestInput = expected is { } version
                ? string.Create(CultureInfo.InvariantCulture, $"conditional:{version.Lifecycle}:{version.Revision}:{length}:{sha256}:{lockDigest}")
                : string.Create(CultureInfo.InvariantCulture, $"{length}:{sha256}:{lockDigest}");
            return Convert.ToHexStringLower(SHA256.HashData(Encoding.UTF8.GetBytes(digestInput)));
        }

        void RequireExpected(DocumentHead current)
        {
            if (expected is not { } target) return;
            if (current.IsDeleted || current.LifecycleGeneration != target.Lifecycle)
                throw new WholeFileSaveConflictException("The selected document lifecycle changed.");
            if (current.LatestRevisionNumber != target.Revision)
                throw new WholeFileSaveConflictException("The selected document revision changed.");
        }

        Exception TargetChangedOrMissing() => expected is null ? MissingDocument()
            : new WholeFileSaveConflictException("The selected document is no longer current.");

        void RequireNoteFormat(DocumentHead current)
        {
            if (restore is not null && HostFileValidation.ExtensionForPath(current.Path) is not (".md" or ".txt"))
                throw new WholeFileSaveConflictException("The selected document is no longer a note.");
        }

        async ValueTask<WholeFileSaveResult?> ReplayAsync(CancellationToken ct, SaveReceiptRead? initial = null,
            bool requireExpected = true)
        {
            var readReceipt = initial ?? await provider.Documents.ReadReceiptAsync(resourceId, identity, ct) ?? throw TargetChangedOrMissing();
            actor = await AuthorizeActorAsync(actor, readReceipt.Current, DocumentAccess.Write, ct);
            Demand(actor, readReceipt.Current, DocumentAccess.Write);
            RequireNoteFormat(readReceipt.Current);
            if (readReceipt.Current.LifecycleGeneration != before.Head.LifecycleGeneration)
                throw new WholeFileSaveConflictException("The document lifecycle changed while preparing the whole-file save.");
            if (readReceipt.Receipt is not { } receipt)
            {
                if (requireExpected) RequireExpected(readReceipt.Current);
                return null;
            }
            if (receipt.OwnerSubject != actor.Identity.Subject || receipt.Digest != digest)
                throw new WholeFileSaveConflictException("The whole-file save key was reused by another actor or with different content, lock authority or version expectations.");
            var selection = await provider.Documents.ReadRevisionAsync(resourceId, receipt.RevisionNumber, ct) ?? throw MissingDocument();
            var accepted = selection.Revision ?? throw new StorageCorruptionException("The accepted whole-file revision is missing.");
            var current = await provider.Documents.ReadReceiptAsync(resourceId, identity, ct) ?? throw TargetChangedOrMissing();
            actor = await AuthorizeActorAsync(actor, current.Current, DocumentAccess.Write, ct);
            Demand(actor, current.Current, DocumentAccess.Write);
            RequireNoteFormat(current.Current);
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
