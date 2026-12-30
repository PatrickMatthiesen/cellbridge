using CellBridge.Diagnostics;
using System.Collections.Immutable;
using System.Globalization;
using System.Text;
using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.Shared;

internal sealed partial class RelationalDocumentRepository<TContext> where TContext : DbContext
{
    private ValueTask<T> MutateAsync<T>(Guid id, Func<TContext, RepositoryHeadRow?, DateTime, Task<T>> operation,
        CancellationToken ct, bool measurePublication = false, Func<TContext, Task>? beforeGuard = null,
        Func<T, bool>? shouldCommit = null) =>
        ExecuteWriteAsync(async db =>
        {
            if (beforeGuard is not null) await beforeGuard(db);
            using (measurePublication ? CellBridgeMetrics.Measure(CellBridgePhase.DocumentGuard) : default)
                await database.GuardAsync(db, id, ct);
            using var work = measurePublication ? CellBridgeMetrics.Measure(CellBridgePhase.PublicationWork) : default;
            var row = await HeadRowAsync(db, id, ct);
            return await operation(db, row, await database.ClockAsync(db, ct));
        }, ct, measurePublication, shouldCommit);

    private async ValueTask<T> ExecuteWriteAsync<T>(Func<TContext, Task<T>> operation, CancellationToken ct,
        bool measurePublication = false, Func<T, bool>? shouldCommit = null)
    {
        using var timing = measurePublication ? CellBridgeMetrics.Measure(CellBridgePhase.GuardedPublication) : default;
        try
        {
            await using var db = database.CreateContext();
            Microsoft.EntityFrameworkCore.Storage.IDbContextTransaction openedTransaction;
            using (measurePublication ? CellBridgeMetrics.Measure(CellBridgePhase.PublicationConnectionAndTransaction) : default)
                openedTransaction = await db.Database.BeginTransactionAsync(ct);
            await using var transaction = openedTransaction;
            await database.ConfigureAsync(db, ct);
            var result = await operation(db);
            ct.ThrowIfCancellationRequested();
            if (shouldCommit is not null && !shouldCommit(result)) return result;
            using (measurePublication ? CellBridgeMetrics.Measure(CellBridgePhase.PublicationSaveChanges) : default)
                await db.SaveChangesAsync(ct);
            try
            {
                using var commitTiming = measurePublication ? CellBridgeMetrics.Measure(CellBridgePhase.PublicationCommit) : default;
                await transaction.CommitAsync(CancellationToken.None);
            }
            catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
            catch (IOException error)
            { throw new StorageUnavailableException("The document commit outcome is unknown. Resolve it through its operation receipt before retrying.", error); }
            return result;
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch (Exception error) when (database.IsUniqueViolation(error)) { throw new RepositoryConflictException(error); }
        catch (Exception error) when (database.IsDatabaseException(error))
        { throw new StorageUnavailableException("Document publication failed or its commit outcome is unknown. Resolve it through the operation receipt before retrying.", error); }
    }
    private sealed class RepositoryConflictException(Exception inner) : IOException("A document identity or path was claimed concurrently.", inner);
    private DocumentHead SetHead(RepositoryHeadRow row, DocumentHead head, StorageLimits? operationLimits = null)
    {
        var previous = row.Json.Length == 0 ? 0 : NormalizedDocumentRecovery.CanonicalHeadBytes(Decode<DocumentHead>(row.Json));
        head = head with { Counters = head.Counters with { StoredBytes = checked(head.Counters.StoredBytes +
            NormalizedDocumentRecovery.CanonicalHeadBytes(head) - previous) } };
        CheckCounters(head.Counters, operationLimits);
        row.ResourceId = head.ResourceId; row.PathKey = head.PathKey; row.PathHash = Hash(head.PathKey); row.Lifecycle = head.LifecycleGeneration;
        row.StateVersion = head.StateVersion; row.IsDeleted = head.IsDeleted; row.PendingDeliveries = head.Counters.PendingDeliveries; row.DeliveryBlocked = head.Delivery?.BlockedReason is not null; row.Json = Encode(head);
        return head;
    }
    private void CheckCounters(DocumentCounters counters, StorageLimits? operationLimits = null)
    {
        var effectiveLimits = operationLimits ?? limits;
        StorageLimits.Check("document stored bytes", counters.StoredBytes, effectiveLimits.MaxDocumentStoredBytes);
        StorageLimits.Check("graph bytes", counters.GraphBytes, effectiveLimits.MaxGraphBytes);
        StorageLimits.Check("graph elements", counters.GraphElements, effectiveLimits.MaxGraphElements);
        StorageLimits.Check("history revisions", counters.Revisions, effectiveLimits.MaxHistoryRevisions);
        StorageLimits.Check("save receipts", counters.SaveReceipts, effectiveLimits.MaxSaveReceipts);
        StorageLimits.Check("restore receipts", counters.RestoreReceipts, effectiveLimits.MaxRestoreReceipts);
        StorageLimits.Check("whole-file save receipts", counters.WholeFileSaveReceipts, effectiveLimits.MaxWholeFileSaveReceipts);
        StorageLimits.Check("retired path keys", counters.RetiredPaths, effectiveLimits.MaxRetiredPathKeys);
        StorageLimits.Check("pending external revisions", counters.PendingDeliveries, effectiveLimits.MaxPendingExternalRevisions);
        StorageLimits.Check("pending external bytes", counters.PendingDeliveryBytes, effectiveLimits.MaxPendingExternalBytes);
    }
    private static void ValidatePackage(DocumentHead head, DocumentPackage package)
    {
        if (package.ResourceId != head.ResourceId || package.LifecycleGeneration != head.LifecycleGeneration || package.RevisionNumber == 0 ||
            package.Root.Scope.ResourceId != head.ResourceId || package.Root.Scope.LifecycleGeneration != head.LifecycleGeneration ||
            package.Root.Scope.TargetPartition != 0 || package.ReconstructionVersion != DocumentPackage.CurrentReconstructionVersion ||
            package.Length < 0 || !DocumentPackage.IsValidSha256(package.PackageDigest) ||
            (package.ContentSha256 is not null && !DocumentPackage.IsValidSha256(package.ContentSha256)))
            throw new StorageCorruptionException("Invalid immutable package descriptor.");
    }
    private async Task<long> AddReferencesAsync(TContext db, Guid id, IEnumerable<ContentHandle> handles, CancellationToken ct)
    {
        var unique = ValidateReferenceHandles(handles, ct, requireCanonicalKey: false);
        var keys = unique.Select(handle => handle.Key).ToArray();
        // Use the provider's exact immutable-key reads. A generic EF scan can
        // wait on another atomic publication's unrelated uncommitted inserts.
        var physical = keys.ToDictionary(key => key, _ => (ObjectRow?)null, StringComparer.Ordinal);
        foreach (var batch in keys.Chunk(64))
            foreach (var stored in await database.ObjectsAtKeys(db, batch).TagWith("CellBridge publication prefetch: physical-content").ToArrayAsync(ct))
                physical[stored.ObjectKey] = stored;
        var references = await PrefetchAsync(db, db.Set<RepositoryReferenceRow>().Where(row => row.ResourceId == id), keys,
            batch => row => batch.Contains(row.ObjectKey), row => row.ObjectKey, row => row.ResourceId == id, "references", ct);
        long addedBytes = 0;
        foreach (var handle in unique)
        {
            var stored = physical[handle.Key];
            if (stored is null || stored.Length != handle.Length || stored.Sha256 != handle.Sha256)
                throw new StorageCorruptionException("Publication references missing or inconsistent stored content.");
            var existing = references[handle.Key];
            if (existing is null)
            {
                var added = new RepositoryReferenceRow { ResourceId = id, ObjectKey = handle.Key, Length = handle.Length,
                    Sha256 = handle.Sha256, ReferenceCount = 1 };
                db.Set<RepositoryReferenceRow>().Add(added);
                references[handle.Key] = added;
                addedBytes = checked(addedBytes + handle.Length);
            }
            else
            {
                if (existing.Length != handle.Length || existing.Sha256 != handle.Sha256)
                    throw new StorageCorruptionException("Document content reference metadata changed.");
                if (existing.IsPending) existing.IsPending = false;
                else existing.ReferenceCount = checked(existing.ReferenceCount + 1);
            }
        }
        return addedBytes;
    }
    private ContentHandle[] ValidateReferenceHandles(IEnumerable<ContentHandle> handles, CancellationToken ct, bool requireCanonicalKey = true)
    {
        ArgumentNullException.ThrowIfNull(handles);
        var unique = ContentStoreReader.UniqueHandles(handles).ToArray();
        foreach (var handle in unique)
        {
            ct.ThrowIfCancellationRequested();
            if (handle.Length < 0 || handle.Length > Array.MaxLength || requireCanonicalKey &&
                (handle.Sha256.Length != 64 || handle.Key != handle.Sha256 || handle.Sha256.Any(c => !(c is >= '0' and <= '9' or >= 'a' and <= 'f'))))
                throw new StorageCorruptionException("Invalid content staging descriptor.");
            StorageLimits.Check("object bytes", handle.Length, limits.MaxObjectBytes);
        }
        return unique;
    }
    public ValueTask<bool> ReserveContentAsync(DocumentActorAdmission admission, IReadOnlyCollection<ContentHandle> handles,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(handles);
        if (handles.Count > 64) throw new ArgumentOutOfRangeException(nameof(handles), "A staging reservation accepts at most 64 handles.");
        var unique = ValidateReferenceHandles(handles, cancellationToken);
        return MutateAsync(admission.ResourceId, async (db, row, now) =>
        {
            if (row is null || row.IsDeleted) return false;
            var head = Head(row);
            if (!DocumentControlReducer.Access(head, admission).HasFlag(DocumentAccess.Write)) return false;
            if (limits.RetainLatestRevisions is { } retain && head.Counters.Revisions >= limits.MaxHistoryRevisions)
            {
                var removable = await CountRemovableRevisionsAsync(db, head, retain, cancellationToken);
                StorageLimits.Check("history revisions", head.Counters.Revisions + 1L - removable, limits.MaxHistoryRevisions);
            }
            var references = await PrefetchAsync(db, db.Set<RepositoryReferenceRow>().AsNoTracking().Where(value => value.ResourceId == head.ResourceId),
                unique.Select(handle => handle.Key).ToArray(), batch => value => batch.Contains(value.ObjectKey),
                value => value.ObjectKey, value => value.ResourceId == head.ResourceId, "staging-references", cancellationToken);
            long addedBytes = 0;
            foreach (var handle in unique)
            {
                if (references[handle.Key] is { } existing)
                {
                    if (existing.Length != handle.Length || existing.Sha256 != handle.Sha256)
                        throw new StorageCorruptionException("Document content reference metadata changed.");
                    continue;
                }
                var metadata = NormalizedContentReference.StagingMetadataBytes(handle);
                db.Set<RepositoryReferenceRow>().Add(new() { ResourceId = head.ResourceId, ObjectKey = handle.Key,
                    Length = handle.Length, Sha256 = handle.Sha256, ReferenceCount = 1, IsPending = true, AdmissionBytes = metadata });
                addedBytes = checked(addedBytes + handle.Length + metadata);
            }
            if (addedBytes != 0)
            {
                StorageLimits.Check("document bytes", head.Package.Length, limits.MaxDocumentBytes);
                SetHead(row, head with { Counters = head.Counters with { StoredBytes = checked(head.Counters.StoredBytes + addedBytes) } },
                    limits.AllowExistingHistory(head.Counters.Revisions));
            }
            return true;
        }, cancellationToken);
    }

    // Explicit quiescent maintenance owns this transaction and has validated the inventory.
    internal async Task DiscardPendingReferencesAsync(TContext db, CancellationToken ct)
    {
        var pending = await db.Set<RepositoryReferenceRow>().Where(row => row.IsPending).ToArrayAsync(ct);
        var owners = pending.ToLookup(row => row.ResourceId);
        foreach (var ids in owners.Select(group => group.Key).Chunk(PublicationReadBatchSize))
        {
            var heads = await db.Set<RepositoryHeadRow>().Where(row => ids.Contains(row.ResourceId)).ToArrayAsync(ct);
            if (heads.Length != ids.Length)
                throw new StorageCorruptionException("A pending content reservation has no document owner.");
            foreach (var row in heads)
            {
                var head = Head(row);
                long released = 0;
                foreach (var reference in owners[row.ResourceId]) released = checked(released + reference.Length + reference.AdmissionBytes);
                var remaining = checked(head.Counters.StoredBytes - released);
                if (remaining < 0) throw new StorageCorruptionException("Pending content reservations exceed their owner's stored-byte charge.");
                SetHead(row, head with { Counters = head.Counters with { StoredBytes = remaining } },
                    limits.AllowExistingHistory(head.Counters.Revisions));
            }
        }
        db.Set<RepositoryReferenceRow>().RemoveRange(pending);
    }
    private static async Task<long> AddReceiptAsync(TContext db, Guid id, DocumentOperationReceipt receipt, CancellationToken ct, bool allowOwnerless = false)
    {
        var operation = receipt.Operation;
        if (operation.LifecycleGeneration <= 0 || string.IsNullOrWhiteSpace(operation.OperationKey) ||
            (!allowOwnerless || receipt.OwnerSubject is not null) && string.IsNullOrWhiteSpace(receipt.OwnerSubject) ||
            string.IsNullOrWhiteSpace(receipt.Digest) || !Enum.IsDefined(operation.Family))
            throw new ArgumentException("A receipt requires its complete scoped operation identity and actor.");
        var json = Encode(receipt);
        var row = await db.Set<RepositoryReceiptRow>().FindAsync([id, operation.LifecycleGeneration, (int)operation.Family,
            operation.PartitionKind, Hash(operation.OperationKey)], ct);
        if (row is not null)
        {
            if (row.Json != json) throw new StorageCorruptionException("An immutable operation receipt changed.");
            return 0;
        }
        db.Set<RepositoryReceiptRow>().Add(new() { ResourceId = id, Lifecycle = operation.LifecycleGeneration,
            Family = (int)operation.Family, Partition = operation.PartitionKind, OperationHash = Hash(operation.OperationKey), Json = json });
        return Encoding.UTF8.GetByteCount(json);
    }
    private static async Task<long> AddRevisionAsync(TContext db, DocumentHead head, DocumentRevisionRecord revision, CancellationToken ct)
    {
        if (revision.ResourceId != head.ResourceId || revision.LifecycleGeneration != head.LifecycleGeneration || revision.RevisionNumber == 0 ||
            revision.ContentVersion == 0 || revision.Package is not { Root: not null } || revision.Package.RevisionNumber != revision.RevisionNumber)
            throw new StorageCorruptionException("Application revision identity disagrees with its document.");
        ValidatePackage(head, revision.Package);
        var row = RevisionRow(revision);
        var existing = await db.Set<RepositoryRevisionRow>().FindAsync([head.ResourceId, head.LifecycleGeneration, (decimal)revision.RevisionNumber], ct);
        if (existing is not null)
        {
            if (existing.PackageDigest != row.PackageDigest || existing.PackageIdentityHash != row.PackageIdentityHash || existing.Json != row.Json)
                throw new StorageCorruptionException("An immutable application revision changed.");
            return 0;
        }
        db.Set<RepositoryRevisionRow>().Add(row);
        return Encoding.UTF8.GetByteCount(row.Json);
    }

    private static RepositoryRevisionRow RevisionRow(DocumentRevisionRecord revision) => new()
    {
        ResourceId = revision.ResourceId,
        Lifecycle = revision.LifecycleGeneration,
        RevisionNumber = revision.RevisionNumber,
        PackageDigest = revision.Package.PackageDigest,
        PackageIdentityHash = PackageIdentityHash(revision.Package, revision.ContentVersion),
        Json = Encode(revision),
    };

    // Both schema constraints bind this fingerprint to the canonical revision JSON.
    private static string PackageIdentityHash(DocumentPackage package, uint contentVersion) =>
        Hash(contentVersion.ToString(CultureInfo.InvariantCulture) + ":" + Encode(package));

    private async Task<long> AddPackageIndexAsync(TContext db, DocumentHead head, ValidatedZipIndex? zipIndex, CancellationToken ct)
    {
        if (zipIndex is null) return 0;
        var json = Encode(zipIndex);
        var existing = await db.Set<RepositoryPackageIndexRow>().FindAsync([head.ResourceId, head.LifecycleGeneration, zipIndex.PackageDigest], ct);
        if (existing is not null)
        {
            // Older revisions of the same package may have a different optional
            // set of OCS IDs. Its canonical ZIP validation data is immutable.
            if (existing.Json != json && Decode<ValidatedZipIndex>(existing.Json).ComputeDigest() != zipIndex.ComputeDigest())
                throw new StorageCorruptionException("An immutable package ZIP validation index changed.");
            return 0;
        }
        db.Set<RepositoryPackageIndexRow>().Add(new() { ResourceId = head.ResourceId, Lifecycle = head.LifecycleGeneration,
            PackageDigest = zipIndex.PackageDigest, Json = json });
        return Encoding.UTF8.GetByteCount(json);
    }
    private static async Task<long> WriteControlAsync(TContext db, DocumentControlRead control, CancellationToken ct)
    {
        var id = control.Head.ResourceId;
        long metadata = 0;
        var coordination = await db.Set<RepositoryCoordinationRow>().FindAsync([id], ct);
        var coordinationJson = Encode(control.Coordination);
        metadata = Encoding.UTF8.GetByteCount(coordinationJson) - (coordination is null ? 0 : Encoding.UTF8.GetByteCount(coordination.Json));
        if (coordination is null) db.Set<RepositoryCoordinationRow>().Add(new() { ResourceId = id, Json = coordinationJson });
        else coordination.Json = coordinationJson;
        var existing = await db.Set<RepositoryEditorRow>().Where(row => row.ResourceId == id).ToDictionaryAsync(row => row.ClientId, ct);
        foreach (var editor in control.Editors)
        {
            var json = Encode(editor);
            if (existing.Remove(editor.ClientId, out var row))
            { metadata = checked(metadata + Encoding.UTF8.GetByteCount(json) - Encoding.UTF8.GetByteCount(row.Json)); row.Json = json; row.ExpiresUtc = editor.ExpiresUtc; }
            else
            { metadata = checked(metadata + Encoding.UTF8.GetByteCount(json)); db.Set<RepositoryEditorRow>().Add(new() { ResourceId = id, ClientId = editor.ClientId, ExpiresUtc = editor.ExpiresUtc, Json = json }); }
        }
        metadata = checked(metadata - existing.Values.Sum(row => (long)Encoding.UTF8.GetByteCount(row.Json)));
        db.Set<RepositoryEditorRow>().RemoveRange(existing.Values);
        foreach (var partition in control.Partitions)
        {
            var row = await db.Set<RepositoryPartitionRow>().FindAsync([id, control.Head.LifecycleGeneration, partition.Kind], ct);
            if (row is null) continue;
            var json = Encode(partition);
            metadata = checked(metadata + Encoding.UTF8.GetByteCount(json) - Encoding.UTF8.GetByteCount(row.Json));
            row.Json = json;
        }
        return metadata;
    }
    private static async Task<bool> ClaimPathAsync(TContext db, Guid id, string key, bool allowOwned, CancellationToken ct)
    {
        var hash = Hash(key);
        var claim = await db.Set<RepositoryPathRow>().FindAsync([hash], ct);
        if (claim is not null)
        {
            if (claim.PathKey != key) throw new StorageCorruptionException("A path hash collision was detected.");
            return allowOwned && claim.ResourceId == id;
        }
        db.Set<RepositoryPathRow>().Add(new() { PathHash = hash, PathKey = key, ResourceId = id });
        return true;
    }
    private async Task<DocumentHead> CreateRowsAsync(TContext db, PreparedDocumentCreate create, DateTime now, CancellationToken ct)
    {
        var head = create.Head with { CoordinationGeneration = create.Coordination.Generation,
            ActiveEditors = create.Editors.Count(editor => editor.ExpiresUtc > now),
            NextEditorExpiryUtc = create.Editors.IsEmpty ? null : create.Editors.Min(editor => editor.ExpiresUtc) };
        if (head.ResourceId == Guid.Empty || head.LifecycleGeneration <= 0 || head.StateVersion != 0 || head.IsDeleted || head.LatestRevisionNumber == 0 ||
            head.PrunedThroughRevision != 0 ||
            head.PathKey != StorageIds.PathKey(head.Path) || create.Partitions.Select(p => p.After.Kind).Distinct().Count() != create.Partitions.Length)
            throw new InvalidDataException("Invalid prepared document identity.");
        if (create.InitialRevision.RevisionNumber != head.LatestRevisionNumber || create.InitialRevision.ContentVersion != head.ContentVersion || create.InitialRevision.Package != head.Package)
            throw new InvalidDataException("The initial application revision must describe the current package.");
        if (Encode(create.InitialRevision.Partitions.OrderBy(partition => partition.Kind)) !=
            Encode(create.Partitions.Select(partition => partition.After).Where(partition => partition.Kind != 2).OrderBy(partition => partition.Kind)))
            throw new InvalidDataException("The initial application revision must select the prepared file and metadata partition heads.");
        ValidatePackage(head, head.Package);
        DocumentPublicationRules.ValidateInitialPackage(create, limits.MaxDocumentBytes);
        var row = new RepositoryHeadRow { ResourceId = head.ResourceId, PathKey = head.PathKey, PathHash = Hash(head.PathKey), Json = "" };
        db.Set<RepositoryHeadRow>().Add(row);
        long metadataBytes = Encoding.UTF8.GetByteCount(head.PathKey) + await WriteControlAsync(db, new(head, head.CreatedUtc, create.Coordination, create.Editors, create.Partitions.Select(p => p.After).ToImmutableArray()), ct);
        foreach (var partition in create.Partitions) metadataBytes = checked(metadataBytes + (await WritePartitionAsync(db, head, partition, initial: true, ct)).MetadataBytes);
        metadataBytes = checked(metadataBytes + await AddRevisionAsync(db, head, create.InitialRevision, ct));
        metadataBytes = checked(metadataBytes + await AddPackageIndexAsync(db, head, create.ZipIndex, ct));
        var contentBytes = await AddReferencesAsync(db, head.ResourceId, create.Partitions.SelectMany(p => p.AddedElements).Select(e => e.Payload), ct);
        var counters = new DocumentCounters
        {
            StoredBytes = checked(contentBytes + metadataBytes),
            GraphBytes = create.Partitions.Sum(p => p.After.ElementBytes), GraphElements = create.Partitions.Sum(p => p.After.ElementCount), Revisions = 1,
        };
        CheckCounters(counters);
        head = head with { Counters = counters };
        return SetHead(row, head);
    }
    public async ValueTask<CreateResult> CreateAsync(PreparedDocumentCreate create, CancellationToken cancellationToken = default)
    {
        await ValidatePayloadsAsync(create.Partitions, cancellationToken, initial: true);
        try
        {
            return await MutateAsync(create.Head.ResourceId, async (db, row, now) =>
            {
                if (row is not null) return new CreateResult(false, Head(row));
                if (!await ClaimPathAsync(db, create.Head.ResourceId, create.Head.PathKey, false, cancellationToken)) return new(false, null);
                var head = await CreateRowsAsync(db, create, now, cancellationToken);
                return new CreateResult(true, head);
            }, cancellationToken);
        }
        catch (RepositoryConflictException) { return new(false, await FindAsync(new DocumentIdentity.Path(create.Head.PathKey), cancellationToken)); }
    }
    public ValueTask<ControlResult> ExecuteControlAsync(DocumentControlCommand command, CancellationToken cancellationToken = default) =>
        MutateAsync(command.ResourceId, async (db, row, now) =>
        {
            var head = row is null ? throw new KeyNotFoundException("Document does not exist.") : Head(row);
            var control = await ControlAsync(db, head, cancellationToken, knownNow: now);
            var result = DocumentControlReducer.Apply(control, command, limits);
            if (result.Changed)
            {
                if (result.Current.Head.ResourceId != head.ResourceId || result.Current.Head.LifecycleGeneration != head.LifecycleGeneration)
                    throw new InvalidOperationException("Control mutations cannot change document identity.");
                var metadata = await WriteControlAsync(db, result.Current, cancellationToken);
                var next = result.Current.Head with { StateVersion = checked(head.StateVersion + 1), Counters = result.Current.Head.Counters with
                    { StoredBytes = checked(head.Counters.StoredBytes + metadata) } };
                next = SetHead(row!, next, limits.AllowExistingHistory(head.Counters.Revisions));
                result = result with { Current = result.Current with { Head = next } };
            }
            return result;
        }, cancellationToken);
    private async Task ValidatePayloadsAsync(IEnumerable<PreparedPartitionPublication> partitions, CancellationToken ct, bool initial = false, IContentStore? provisional = null)
    {
        using var timing = CellBridgeMetrics.Measure(CellBridgePhase.ProviderPayloadValidation);
        await using var db = database.CreateContext();
        var reader = new RepositoryContentReader<TContext>(db, validationContent, limits.MaxObjectBytes, database);
        foreach (var partition in partitions)
        {
            await DocumentPublicationRules.ValidatePartitionPayloadsAsync(partition, provisional ?? reader, limits, ct);
            if (partition.Checkpoint is not { } supplied) continue;
            var scope = partition.EffectiveChanges.Scope;
            var before = initial ? [] : await ReadAsync(async snapshot =>
                await snapshot.Set<RepositoryPartitionRow>().AnyAsync(row => row.ResourceId == scope.ResourceId && row.Lifecycle == scope.LifecycleGeneration &&
                    row.Partition == scope.TargetPartition, ct) ? await BindingsAsync(snapshot, scope, partition.Before.PublicationSequence, ct) : [], ct);
            var checkpoint = IndexedDocumentGraph.Checkpoint(scope, partition.Before.PublicationSequence, before);
            var after = IndexedDocumentGraph.Replay(checkpoint, [partition.EffectiveChanges], partition.After.PublicationSequence,
                new IndexedCheckpointPolicy(int.MaxValue, long.MaxValue));
            var expected = IndexedDocumentGraph.Checkpoint(scope, partition.After.PublicationSequence, after);
            if (Encode(expected) != Encode(supplied)) throw new InvalidDataException("The prepared checkpoint disagrees with its effective changes.");
        }
    }
    public async ValueTask<PublicationResult> PublishAsync(PreparedDocumentPublication publication, CancellationToken cancellationToken = default)
    {
        DocumentPublicationRules.ValidateShape(publication, limits.MaxDocumentBytes);
        await ValidatePayloadsAsync(publication.Partitions, cancellationToken);
        return await PublishCoreAsync(publication, cancellationToken);
    }
    private ValueTask<PublicationResult> PublishCoreAsync(PreparedDocumentPublication publication, CancellationToken cancellationToken,
        Func<TContext, Task>? stageContent = null) =>
        MutateAsync(publication.ResourceId, async (db, row, now) =>
        {
            var head = row is null || row.IsDeleted ? throw new KeyNotFoundException("Document does not exist.") : Head(row);
            var control = await ControlAsync(db, head, cancellationToken, knownNow: now);
            if (DocumentPublicationRules.CheckAuthority(control, publication) is { } denied) return denied;
            var receipt = await ReceiptAsync(db, head.ResourceId, publication.Receipt.Operation, cancellationToken);
            if (receipt is not null) return DocumentPublicationRules.MatchReceipt(head, receipt, publication,
                control.Partitions.SingleOrDefault(partition => partition.Kind == publication.Receipt.Operation.PartitionKind));
            var selectedPartition = control.Partitions.SingleOrDefault(p => p.Kind == publication.Receipt.Operation.PartitionKind);
            var currentMappings = selectedPartition is not null
                ? await CurrentMappingsAsync(db, Scope(head, selectedPartition.Kind), selectedPartition,
                    publication.Fence.ExpectedMappings.Select(expected => expected.Key), cancellationToken)
                : publication.Fence.ExpectedMappings.Select(expected => expected.Key).Distinct().ToDictionary(key => key, _ => (IndexedStorageMapping?)null);
            if (DocumentPublicationRules.CheckFence(control, publication, currentMappings) is { } conflict) return conflict;
            long metadata = 0;
            int addedElements = 0;
            long addedElementBytes = 0;
            foreach (var partition in publication.Partitions)
            {
                var current = control.Partitions.SingleOrDefault(p => p.Kind == partition.Before.Kind);
                if (current is null || current.PublicationSequence != partition.Before.PublicationSequence || current.StorageIndex != partition.Before.StorageIndex)
                    return new PublicationResult(PublicationStatus.Reprepare, head);
            }
            var filePublication = publication.Receipt.ContentVersion != head.ContentVersion;
            if (filePublication && (publication.Receipt.ContentVersion != checked(head.ContentVersion + 1) || publication.Package is null ||
                publication.Revision is null || !publication.Partitions.Any(partition => partition.After.Kind == 0)))
                throw new InvalidOperationException("A file publication must advance the file version and publish its canonical root and application revision.");
            if (!filePublication && publication.Package is { } metadataPackage &&
                metadataPackage with { RevisionNumber = head.Package.RevisionNumber } != head.Package)
                throw new InvalidOperationException("A metadata publication cannot change the selected file root or bytes.");

            var collaboration = publication.Collaboration;
            var room = filePublication || collaboration is not null
                ? await ReadCollaborationStateAsync(db, head.ResourceId, cancellationToken) : null;
            if (collaboration is not null)
            {
                if (!collaboration.Matches(room, head, publication.Receipt.ContentVersion) ||
                    !await WriteCollaborationAsync(db, head.ResourceId, room, collaboration, cancellationToken))
                    return new PublicationResult(PublicationStatus.ProtocolError, head)
                    {
                        ErrorCode = "CoherencyFailure", ErrorMessage = "The collaboration room changed.",
                    };
            }
            else if (room is { Pending: true })
                return new PublicationResult(PublicationStatus.ProtocolError, head)
                {
                    ErrorCode = "CoherencyFailure", ErrorMessage = "The document has pending collaboration edits.",
                };

            var publishedControl = DocumentControlReducer.ApplyPublication(control, publication);
            if (publishedControl.Changed)
                metadata = checked(metadata + await WriteControlAsync(db, publishedControl.Current, cancellationToken));
            foreach (var partition in publication.Partitions)
            {
                var written = await WritePartitionAsync(db, head, partition, false, cancellationToken);
                metadata = checked(metadata + written.MetadataBytes);
                addedElements = checked(addedElements + written.AddedElements);
                addedElementBytes = checked(addedElementBytes + written.AddedElementBytes);
            }
            if (publication.Package is { } package)
            { ValidatePackage(head, package); StorageLimits.Check("document bytes", package.Length, limits.MaxDocumentBytes); }
            if (publication.Revision is { } revision)
            {
                if (revision.RevisionNumber != checked(head.LatestRevisionNumber + 1) || publication.Package != revision.Package)
                    throw new InvalidOperationException("A file publication must append the next immutable application revision.");
                metadata = checked(metadata + await AddRevisionAsync(db, head, revision, cancellationToken));
            }
            else if (publication.Package is not null) throw new InvalidOperationException("A new package requires an application revision.");
            else if (publication.Receipt.RevisionNumber != head.LatestRevisionNumber)
                throw new InvalidDataException("A receipt without a new revision must reference the current revision.");
            else StorageLimits.Check("document bytes", head.Package.Length, limits.MaxDocumentBytes);
            var pruning = await PruneRevisionsAsync(db, head, publication.Revision, cancellationToken);
            metadata = checked(metadata - pruning.MetadataBytes);
            metadata = checked(metadata + await AddPackageIndexAsync(db, head, publication.ZipIndex, cancellationToken));
            metadata = checked(metadata + await AddReceiptAsync(db, head.ResourceId, publication.Receipt, cancellationToken));
            var references = publication.NewDocumentReferences.Concat(publication.Partitions.SelectMany(p => p.AddedElements).Select(e => e.Payload));
            if (publication.Receipt.Response is { } response) references = references.Append(response);
            var contentBytes = await AddReferencesAsync(db, head.ResourceId, references, cancellationToken);
            var counters = DocumentPublicationRules.NextCounters(head.Counters with { Revisions = checked(head.Counters.Revisions - pruning.Count) },
                publication with { CounterChange = publication.CounterChange with { StoredBytes = metadata } },
                contentBytes, addedElements, addedElementBytes);
            var next = publishedControl.Current.Head with { StateVersion = checked(head.StateVersion + 1), ModifiedUtc = filePublication ? publication.RequestedModifiedUtc ?? now : head.ModifiedUtc,
                ContentVersion = publication.Receipt.ContentVersion, Package = publication.Package ?? head.Package,
                LatestRevisionNumber = publication.Revision?.RevisionNumber ?? head.LatestRevisionNumber,
                PrunedThroughRevision = pruning.PrunedThroughRevision,
                Security = filePublication ? head.Security with { ModifiedBy = publication.Admission.Actor } : head.Security, Counters = counters };
            if (head.Delivery is not null && filePublication && (publication.DeliveryOperationId is null || publication.DeliveryOperationId == Guid.Empty))
                throw new InvalidOperationException("A destination-bound file publication requires a stable outbox operation identity.");
            if (publication.DeliveryOperationId is { } deliveryId && head.Delivery is { } binding && filePublication)
            {
                var delivery = new DocumentDelivery(deliveryId, head.ResourceId, head.LifecycleGeneration, binding.NextSequence, next.ContentVersion, next.Package);
                db.Set<RepositoryDeliveryRow>().Add(new() { ResourceId = head.ResourceId, OperationId = deliveryId, Sequence = delivery.Sequence, Json = Encode(delivery) });
                next = next with { Delivery = binding with { NextSequence = checked(binding.NextSequence + 1) }, Counters = next.Counters with
                    { PendingDeliveries = checked(next.Counters.PendingDeliveries + 1), PendingDeliveryBytes = checked(next.Counters.PendingDeliveryBytes + next.Package.Length),
                      StoredBytes = checked(next.Counters.StoredBytes + Encoding.UTF8.GetByteCount(Encode(delivery))) } };
            }
            var operationLimits = publication.Revision is null ? limits.AllowExistingHistory(head.Counters.Revisions) : limits;
            next = SetHead(row!, next, operationLimits);
            if (collaboration is null && room is not null)
                await InvalidateCleanCollaborationAsync(db, head.ResourceId, cancellationToken);
            return new PublicationResult(PublicationStatus.Accepted, next) { Receipt = publication.Receipt };
        }, cancellationToken, measurePublication: true,
            beforeGuard: stageContent,
            shouldCommit: result => result.Status == PublicationStatus.Accepted);
}
