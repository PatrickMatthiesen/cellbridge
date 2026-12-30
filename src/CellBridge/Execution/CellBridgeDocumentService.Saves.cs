using CellBridge.Diagnostics;
using System.Collections.Immutable;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

public sealed partial class CellBridgeDocumentService
{
    private async ValueTask<CellExecution> SaveAsync(DocumentHead initial, DocumentPartitionKind kind,
        FsshttpbCellSubRequest operation, DataElementPackage? package, bool ownsPackage, IReadOnlyDictionary<string, string> attributes,
        CellBridgeActor actor, Func<DataElementPackage?, bool> canAppend, DocumentPackage? expectedPackage,
        DocumentPackage? expectedHostPackage,
        CancellationToken cancellationToken)
    {
        using var timing = CellBridgeMetrics.Measure(CellBridgePhase.SaveTotal);
        var id = initial.ResourceId;
        if (!Access(actor, initial).HasFlag(DocumentAccess.Write)) return Wrap(CellBridgeAuthorization.Denied(operation), initial);
        if (kind == DocumentPartitionKind.FileContents && initial.Package.IsOneNoteOnline)
            return await SaveOneNoteAsync(initial, operation, package, ownsPackage, attributes, actor, expectedPackage,
                cancellationToken);
        if (kind is not (DocumentPartitionKind.FileContents or DocumentPartitionKind.Metadata) ||
            operation.Data is not PutChangesSubRequestData put || package is null || put.StorageIndex.IsNull ||
            (put.Flags & ~0x79) != 0 || (put.AdditionalFlagsBits & 0x38) != 0 ||
            kind == DocumentPartitionKind.Metadata && CellSubRequestDataValidation.TryGetBoolean(attributes, "Coalesce", out var coalesce) && coalesce)
            return Wrap(Failure(operation.RequestId, CellErrorCode.RequestNotSupported, "Only file and application metadata uploads are supported."), initial);
        // Public execution retains caller-owned buffers. Snapshot them before computing the retry identity.
        IndexedPartitionSavePreparer.OwnedRequest owned;
        var requestId = operation.RequestId;
        SaveOperationIdentity identity;
        string digest;
        ImmutableArray<IndexedMappingKey> keys;
        SaveGraphReadRequest graphRequest;
        try
        {
            owned = new(new(id, initial.LifecycleGeneration, (int)kind), requestId, put, package, ownsPackage);
            (identity, digest) = owned.Identity;
            (keys, graphRequest) = owned.ReadGraphRequest();
        }
        catch (Exception error) when (error is InvalidDataException or EndOfStreamException or ArgumentException or OverflowException)
        { return Wrap(Failure(requestId, CellErrorCode.InvalidObject, error.Message), initial); }

        CoordinationState? originalCoordination = null;
        for (var attempt = 0; attempt < 4; attempt++)
        {
            SavePreparationRead preparation;
            using (CellBridgeMetrics.Measure(CellBridgePhase.CoherentPrepare))
                preparation = await provider.Documents.PrepareSaveAsync(id,
                    new((int)kind, identity, keys) { IncludeBindings = true, Graph = graphRequest }, cancellationToken) ?? throw MissingDocument();
            var head = preparation.Control.Head;
            var partitionBefore = preparation.Partition.Partition;
            actor = await AuthorizeActorAsync(actor, head, DocumentAccess.Write, cancellationToken);
            if (!Access(actor, head).HasFlag(DocumentAccess.Write)) return Wrap(CellBridgeAuthorization.Denied(operation), head);
            if (head.LifecycleGeneration != initial.LifecycleGeneration || expectedHostPackage is not null &&
                (expectedHostPackage.ResourceId != head.ResourceId || expectedHostPackage.LifecycleGeneration != head.LifecycleGeneration))
                return Wrap(Failure(requestId, CellErrorCode.CoherencyFailure, "The document lifecycle changed."), head);
            if (expectedPackage is not null && !MatchesPackageRevision(expectedPackage, head))
                return Wrap(Failure(requestId, CellErrorCode.CoherencyFailure, "The selected file version changed."), head);
            // An accepted host save already moved its file index. Replay still checks the receipt and authorization.
            if (preparation.Receipt is not null)
                return await ReplayAsync(partitionBefore, cancellationToken);
            // Publication checks this same partition index under the document guard. A
            // reprepare must still use the host's selected index.
            if (expectedHostPackage is not null && expectedHostPackage.Root.StorageIndex != partitionBefore.StorageIndex)
                return Wrap(Failure(requestId, CellErrorCode.CoherencyFailure, "The selected file version changed."), head);
            if (!MatchesEtag(attributes, head)) return new(new(), head, "CellRequestFail");
            // Retry may move a graph root, but it cannot replace the lease authority
            // observed when this binary operation was admitted.
            if (preparation.Control.Coordination.Generation != initial.CoordinationGeneration)
                return await LostLeaseAsync(head, partitionBefore);
            var admission = Admission(actor, head);
            if (DocumentControlReducer.ValidateWrite(preparation.Control, admission, attributes) is { } writeError)
                return new(new(), head, writeError);
            var sanitized = DocumentControlReducer.ExpireForPublication(preparation.Control).Current.Coordination;
            if (originalCoordination is not null && CoordinationFencing.Capture(originalCoordination with { Generation = 0 },
                sanitized with { Generation = 0 }).Generation != 0) return await LostLeaseAsync(head, partitionBefore);
            originalCoordination ??= sanitized;
            var coordination = preparation.Control.Coordination;
            var now = preparation.Control.UtcNow;
            if (attributes.ContainsKey("ExclusiveLockID") || attributes.ContainsKey("SchemaLockID") ||
                coordination.Exclusive is { } exclusive && exclusive.ExpiresUtc > now ||
                coordination.HostLock is { } host && host.ExpiresUtc > now ||
                coordination.SchemaOwners.Any(lease => lease.ExpiresUtc > now))
            {
                var beforeStaging = await CurrentAsync(id, cancellationToken);
                if (!Access(actor, beforeStaging).HasFlag(DocumentAccess.Write))
                    return Wrap(CellBridgeAuthorization.Denied(operation), beforeStaging);
                if (beforeStaging.CoordinationGeneration != initial.CoordinationGeneration)
                    return await LostLeaseAsync(beforeStaging, partitionBefore);
            }
            using var stagingContent = new DocumentStagingContent(provider.Documents, provider.Content, admission, provider.Limits);
            IndexedPreparedSave prepared;
            try
            {
                prepared = await owned.PrepareAsync(preparation, admission, attributes, provider.Documents,
                    stagingContent, provider.Limits, cancellationToken, canAppend, CollectOfficeCollaborationIdsFor(head.Path));
            }
            catch (StagingAdmissionChangedException) { continue; }
            if (prepared.ErrorCode is { } preparationError) return new(prepared.Response, head, preparationError);
            if (prepared.Publication is not { } publication) return new(prepared.Response, head);
            publication = publication with
            {
                SignalBrowserSave = kind == DocumentPartitionKind.FileContents && expectedPackage is not null,
                Fence = publication.Fence with
                {
                    PreparedCoordination = originalCoordination,
                    ExpectedRevisionNumber = expectedPackage?.RevisionNumber,
                },
            };
            if (!canAppend(prepared.Response.DataElementPackage))
                return Wrap(Failure(requestId, CellErrorCode.RequestNotSupported, "The save response exceeds the combined response budget."), head);
            using var excelEdit = actor.CollaborationScope is null && ExcelCollaboration is { } excel &&
                prepared.OpenWorkbook is { } openWorkbook && preparation.CurrentZipIndex is { } previous &&
                publication.ZipIndex is { } candidate && publication.Revision?.ContentVersion > head.ContentVersion &&
                sanitized.CoauthorClients.Length > 1 && Guid.TryParse(attributes.GetValueOrDefault("ClientID"), out var writer)
                ? await excel.PrepareAsync(preparation.Control, writer, previous, candidate, openWorkbook, cancellationToken)
                : null;
            if (excelEdit is not null)
                publication = publication with { Collaboration = excelEdit.Change, ActiveExcelWriter = excelEdit.ActiveExcelWriter };
            var partitionAfter = publication.Partitions.Single(change => change.After.Kind == (int)kind).After;
            // Only the prepared file graph has the exact knowledge serial that goes
            // into the OCS response. Check it before publishing the file and room.
            if (actor.CollaborationScope is { } scope && !await scope.PrepareResponseAsync(partitionAfter.Knowledge))
                return Wrap(Failure(requestId, CellErrorCode.CoherencyFailure, "The collaboration response could not be prepared."), head);
            PublicationResult result;
            try { result = await PublishWithCollaborationFenceAsync(head, actor, stagingContent, publication, cancellationToken); }
            catch (Exception error) when (error is StorageUnavailableException || error is OperationCanceledException && cancellationToken.IsCancellationRequested)
            {
                var receipt = await provider.Documents.ReadReceiptAsync(id, identity, CancellationToken.None);
                if (receipt?.Receipt is null) throw;
                var recovered = await ReplayAsync(partitionAfter, CancellationToken.None);
                if (!recovered.HasAcceptedSave) throw;
                NotifyFilePublished(publication, recovered.State.Package, receipt.Receipt.ContentVersion,
                    receipt.Receipt.RevisionNumber);
                return recovered with { IsCancelled = error is OperationCanceledException };
            }
            if (result.Status == PublicationStatus.Reprepare) continue;
            if (result.Status == PublicationStatus.Replay)
                return await ReplayAsync(partitionAfter, cancellationToken);
            if (result.Status == PublicationStatus.ProtocolError)
            {
                if (result.ErrorCode is "AccessDenied" or "FileUnauthorizedAccess") return Wrap(CellBridgeAuthorization.Denied(operation), result.Current);
                if (result.ErrorCode == "CoherencyFailure")
                    return Wrap(Failure(requestId, CellErrorCode.CoherencyFailure, result.ErrorMessage ?? "An affected mapping changed."), result.Current);
                return new(new(), result.Current, result.ErrorCode ?? "CellRequestFail");
            }
            return new(prepared.Response, result.Current)
            {
                AcceptedSaves = kind == DocumentPartitionKind.FileContents
                    ? [new(id, result.Current.ContentVersion, result.Current.Package, identity.OperationKey, false)
                        { LifecycleGeneration = result.Current.LifecycleGeneration, FileKnowledge = partitionAfter.Knowledge }] : [],
            };
        }
        return Wrap(Failure(requestId, CellErrorCode.CoherencyFailure, "The document changed while preparing the save."),
            await CurrentAsync(id, cancellationToken));

        async ValueTask<CellExecution> LostLeaseAsync(DocumentHead current, PartitionHead partition)
        {
            // A concurrent copy of this exact operation may already have committed.
            var receipt = await provider.Documents.ReadReceiptAsync(id, identity, cancellationToken);
            return receipt?.Receipt is not null
                ? await ReplayAsync(partition, cancellationToken)
                : new(new(), current, "InvalidCoauthSession");
        }

        ValueTask<CellExecution> ReplayAsync(PartitionHead partition, CancellationToken ct) =>
            RepeatSaveAsync(id, identity, digest, requestId, actor, canAppend,
                expectedHostPackage is not null && expectedPackage is null, partition, ct);
    }

    private async ValueTask<CellExecution> RepeatSaveAsync(Guid id, SaveOperationIdentity identity, string digest,
        ulong requestId, CellBridgeActor actor, Func<DataElementPackage?, bool> canAppend, bool allowMetadataRevision,
        PartitionHead knownPartition, CancellationToken cancellationToken)
    {
        try { return await ReadAsync(cancellationToken); }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
        {
            var result = await ReadAsync(CancellationToken.None);
            if (!result.HasAcceptedSave) throw;
            return result with { IsCancelled = true };
        }

        async ValueTask<CellExecution> ReadAsync(CancellationToken ct)
        {
            var read = await provider.Documents.ReadReceiptAsync(id, identity, ct) ?? throw MissingDocument();
            if (!Access(actor, read.Current).HasFlag(DocumentAccess.Write) || read.Receipt?.OwnerSubject != actor.Identity.Subject)
                return Wrap(CellBridgeAuthorization.Denied(new(RequestTypes.PutChanges) { RequestId = requestId }), read.Current);
            var receipt = read.Receipt;
            if (receipt.Operation != identity || read.Current.LifecycleGeneration != identity.LifecycleGeneration ||
                identity.PartitionKind == 0 && receipt.ContentVersion != read.Current.ContentVersion)
                return Wrap(Failure(requestId, CellErrorCode.CoherencyFailure, "The accepted operation has been superseded."), read.Current);
            if (receipt.Digest != digest)
                return Wrap(Failure(requestId, CellErrorCode.InvalidObject, "The accepted operation key was reused with different data."), read.Current);
            ulong? fileKnowledge = null;
            if (identity.PartitionKind != 0)
            {
                var partition = await provider.Documents.ReadPartitionAsync(id, new(identity.PartitionKind), ct) ?? throw MissingDocument();
                if (partition.Partition.StorageIndex != receipt.AcceptedStorageIndex)
                    return Wrap(Failure(requestId, CellErrorCode.CoherencyFailure, "The accepted partition has been superseded."), partition.Current);
            }
            else
            {
                // The receipt's content version still owns the file root, even after metadata saves.
                // Another writer may have committed the same operation with a different root.
                var storageIndex = read.Current.Package.Root.StorageIndex;
                if (knownPartition.StorageIndex == storageIndex)
                    fileKnowledge = knownPartition.Knowledge;
                else if (await provider.Documents.ReadPartitionAsync(id, new(0) { StorageIndex = storageIndex }, ct) is { } partition &&
                    partition.Current.LifecycleGeneration == identity.LifecycleGeneration && partition.Partition.StorageIndex == storageIndex)
                    fileKnowledge = partition.Partition.Knowledge;
            }
            var bytes = await provider.Content.ReadVerifiedAsync(receipt.Response ?? throw new StorageCorruptionException("Missing accepted response."),
                provider.Limits.MaxObjectBytes, ct);
            FsshttpbResponse response;
            try
            {
                var reader = new BinaryReaderEx(bytes);
                response = FsshttpbResponse.Deserialize(reader);
                if (reader.Remaining != 0 || response.SubResponses.Count != 1 || response.SubResponses[0].Status ||
                    response.SubResponses[0].RequestType != RequestTypes.PutChanges) throw new InvalidDataException("Incomplete successful save response.");
            }
            catch (Exception error) when (error is InvalidDataException or EndOfStreamException or FormatException or ArgumentException or OverflowException)
            { throw new StorageCorruptionException("The accepted response is malformed.", error); }
            var current = await provider.Documents.ReadReceiptAsync(id, identity, ct) ?? throw MissingDocument();
            if (!Access(actor, current.Current).HasFlag(DocumentAccess.Write))
                return Wrap(CellBridgeAuthorization.Denied(new(RequestTypes.PutChanges) { RequestId = requestId }), current.Current);
            if (current.Receipt != receipt || current.Current.LifecycleGeneration != identity.LifecycleGeneration ||
                identity.PartitionKind == 0 && (current.Current.ContentVersion != read.Current.ContentVersion ||
                    (allowMetadataRevision ? current.Current.Package.Root.StorageIndex != read.Current.Package.Root.StorageIndex :
                        current.Current.Package != read.Current.Package)))
                return Wrap(Failure(requestId, CellErrorCode.CoherencyFailure, "The accepted operation changed during response preparation."), current.Current);
            if (identity.PartitionKind != 0)
            {
                var partition = await provider.Documents.ReadPartitionAsync(id, new(identity.PartitionKind), ct) ?? throw MissingDocument();
                if (!Access(actor, partition.Current).HasFlag(DocumentAccess.Write))
                    return Wrap(CellBridgeAuthorization.Denied(new(RequestTypes.PutChanges) { RequestId = requestId }), partition.Current);
                if (partition.Current.LifecycleGeneration != identity.LifecycleGeneration || partition.Partition.StorageIndex != receipt.AcceptedStorageIndex)
                    return Wrap(Failure(requestId, CellErrorCode.CoherencyFailure, "The accepted metadata operation changed during response preparation."), partition.Current);
                current = current with { Current = partition.Current };
            }
            else if (fileKnowledge is null)
            {
                // The second receipt read confirmed that this root is still current.
                // Never acknowledge a recovered file save with the previous root's serial.
                throw new StorageCorruptionException("The accepted file root has no matching partition.");
            }
            if (!canAppend(response.DataElementPackage))
                return Wrap(Failure(requestId, CellErrorCode.RequestNotSupported, "The accepted response exceeds the combined response budget."), current.Current);
            response.SubResponses[0].RequestId = requestId;
            return new(response, current.Current)
            {
                AcceptedSaves = identity.PartitionKind == 0
                    ? [new(id, receipt.ContentVersion, current.Current.Package, identity.OperationKey, true)
                        { LifecycleGeneration = current.Current.LifecycleGeneration, FileKnowledge = fileKnowledge }] : [],
            };
        }
    }
}
