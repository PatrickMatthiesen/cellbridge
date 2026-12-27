using System.Collections.Immutable;
using System.Globalization;
using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.Shared;

internal sealed partial class RelationalDocumentRepository<TContext> where TContext : DbContext
{
    private static IndexedGraphScope RowScope(Guid id, long lifecycle, int partition) => new(id, lifecycle, partition);
    private static ExtendedId ParseElementKey(string key)
    {
        if (key.Length != 40 || !Guid.TryParseExact(key[..32], "N", out var guid) ||
            !uint.TryParse(key[32..], NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var value))
            throw new StorageCorruptionException("Invalid normalized graph identity key.");
        return new(value, guid);
    }
    public ValueTask<NormalizedDocumentSnapshot?> ExportDocumentAsync(Guid resourceId, CancellationToken cancellationToken = default) =>
        ReadAsync(db => ExportDocumentAsync(db, resourceId, cancellationToken), cancellationToken);
    internal async Task<Guid[]> ValidateOfflineInventoryAsync(TContext db, CancellationToken ct)
    {
        await RepositoryInventory.ValidateOwnersAsync(db, ct);
        return await ExportInventoryAsync(db, ct);
    }

    private async Task<Guid[]> ExportInventoryAsync(TContext db, CancellationToken ct,
        ImmutableArray<NormalizedDocumentSnapshot>.Builder? documents = null)
    {
        var ids = await db.Set<RepositoryHeadRow>().AsNoTracking().OrderBy(row => row.ResourceId).Select(row => row.ResourceId).ToArrayAsync(ct);
        if (documents is not null) documents.Capacity = ids.Length;
        foreach (var group in ids.Chunk(32))
        {
            // Keep the provider's GUID order across and within batches.
            var heads = await db.Set<RepositoryHeadRow>().AsNoTracking().Where(row => group.Contains(row.ResourceId))
                .OrderBy(row => row.ResourceId).ToArrayAsync(ct);
            if (heads.Length != group.Length) throw new StorageCorruptionException("A normalized document head is missing.");
            // Bound the number of small graphs held together. A large document is
            // still validated on its own, using the same checks as recovery export.
            const long budget = 8 * 1024 * 1024;
            var batch = new List<DocumentHead>();
            long bytes = 0;
            foreach (var head in heads.Select(Head))
            {
                if (batch.Count != 0 && head.Counters.StoredBytes > budget - bytes)
                {
                    await FlushAsync();
                    batch.Clear();
                    bytes = 0;
                }
                batch.Add(head);
                bytes = checked(bytes + head.Counters.StoredBytes);
            }
            await FlushAsync();

            async Task FlushAsync()
            {
                var snapshots = await ExportBatchAsync(db, batch, ct);
                documents?.AddRange(snapshots);
            }
        }
        return ids;
    }

    private async Task<NormalizedDocumentSnapshot?> ExportDocumentAsync(TContext db, Guid id, CancellationToken ct)
    {
        var head = await HeadAsync(db, id, ct);
        return head is null ? null : (await ExportBatchAsync(db, [head], ct)).Single();
    }

    private async Task<NormalizedDocumentSnapshot[]> ExportBatchAsync(TContext db, IReadOnlyList<DocumentHead> heads, CancellationToken ct)
    {
        var ids = heads.Select(head => head.ResourceId).ToArray();
        IQueryable<T> Rows<T>() where T : class => db.Set<T>().AsNoTracking()
            .Where(row => ids.Contains(EF.Property<Guid>(row, "ResourceId")));
        async Task<ILookup<Guid, T>> GroupAsync<T>(IQueryable<T> query, Func<T, Guid> owner) =>
            (await query.ToArrayAsync(ct)).ToLookup(owner);
        async Task<ILookup<Guid, string>> JsonAsync<T>(IQueryable<T> query) where T : class =>
            (await query.Select(row => new { Id = EF.Property<Guid>(row, "ResourceId"), Json = EF.Property<string>(row, "Json") })
                .ToArrayAsync(ct)).ToLookup(row => row.Id, row => row.Json);

        var partitionsById = await GroupAsync(Rows<RepositoryPartitionRow>().OrderBy(row => row.Partition), row => row.ResourceId);
        var controls = new List<DocumentControlRead>(heads.Count);
        if (heads.Count == 1)
        {
            var head = heads[0];
            var current = partitionsById[head.ResourceId].Where(row => row.Lifecycle == head.LifecycleGeneration).ToArray();
            controls.Add(await ControlAsync(db, head, ct, current));
        }
        else
        {
            var coordination = await JsonAsync(Rows<RepositoryCoordinationRow>());
            var editors = await JsonAsync(Rows<RepositoryEditorRow>().OrderBy(row => row.ClientId));
            var now = await database.ClockAsync(db, ct);
            foreach (var head in heads)
            {
                var id = head.ResourceId;
                var rows = coordination[id].Select(json => new RepositoryControlRow { Kind = 1, Json = json })
                    .Concat(editors[id].Select(json => new RepositoryControlRow { Kind = 2, Json = json })).ToArray();
                var current = partitionsById[id].Where(row => row.Lifecycle == head.LifecycleGeneration).ToArray();
                controls.Add(await ControlAsync(db, head, ct, current, now, rows));
            }
        }
        var elementsById = await GroupAsync(Rows<RepositoryElementRow>(), row => row.ResourceId);
        var visibilityById = await GroupAsync(Rows<RepositoryVisibilityRow>(), row => row.ResourceId);
        var graphById = await GroupAsync(Rows<RepositoryGraphRow>(), row => row.ResourceId);
        var intervalsById = await GroupAsync(Rows<RepositoryMappingIntervalRow>(), row => row.ResourceId);
        var rootsById = await GroupAsync(Rows<RepositoryMappingRootRow>(), row => row.ResourceId);
        var claimsById = await JsonAsync(Rows<RepositoryMappingClaimRow>());
        var bindingsById = await JsonAsync(Rows<RepositoryBindingRow>());
        var headersById = await GroupAsync(Rows<RepositoryDeltaRow>(), row => row.ResourceId);
        var changesById = await GroupAsync(Rows<RepositoryBindingChangeRow>(), row => row.ResourceId);
        var checkpointsById = await GroupAsync(Rows<RepositoryCheckpointRow>(), row => row.ResourceId);
        var revisionsById = await JsonAsync(Rows<RepositoryRevisionRow>().OrderBy(row => row.RevisionNumber));
        var receiptsById = await JsonAsync(Rows<RepositoryReceiptRow>());
        var deliveriesById = await JsonAsync(Rows<RepositoryDeliveryRow>().OrderBy(row => row.Sequence));
        var pathsById = (await Rows<RepositoryPathRow>().OrderBy(row => row.PathKey).Select(row => new { row.ResourceId, row.PathKey })
            .ToArrayAsync(ct)).ToLookup(row => row.ResourceId, row => row.PathKey);
        var referencesById = await GroupAsync(Rows<RepositoryReferenceRow>(), row => row.ResourceId);
        var mappingsById = await GroupAsync(Rows<RepositoryMappingRow>(), row => row.ResourceId);
        return controls.Select(Project).ToArray();

        NormalizedDocumentSnapshot Project(DocumentControlRead control)
        {
            ct.ThrowIfCancellationRequested();
            var head = control.Head;
            var id = head.ResourceId;
            var graph = graphById[id];
            var intervals = intervalsById[id];
            var headers = headersById[id];
            var changes = changesById[id];
            var actualMappings = mappingsById[id];
            if (graph.Any(row => row.Kind is not ("revision" or "object" or "cell" or "manifest")))
                throw new StorageCorruptionException("Unknown normalized immutable graph record kind.");
            foreach (var row in graph)
            {
                var scope = RowScope(id, row.Lifecycle, row.Partition);
                var valid = row.Kind switch
                {
                    "revision" => Decode<IndexedRevisionManifest>(row.Json) is { } revision && revision.Scope == scope && ElementKey(revision.ElementId) == row.OwnerKey && row.RecordKey == "",
                    "object" => Decode<IndexedObjectDefinition>(row.Json) is { } obj && obj.Scope == scope && ElementKey(obj.GroupElement) == row.OwnerKey && obj.Ordinal.ToString("D10") == row.RecordKey,
                    "cell" => Decode<IndexedCellManifest>(row.Json) is { } cell && cell.Scope == scope && ElementKey(cell.ElementId) == row.OwnerKey && row.RecordKey == "",
                    "manifest" => Decode<IndexedStorageManifest>(row.Json) is { } manifest && manifest.Scope == scope && ElementKey(manifest.ElementId) == row.OwnerKey && row.RecordKey == "",
                    _ => false,
                };
                if (!valid) throw new StorageCorruptionException("An indexed graph row disagrees with its recovery identity.");
            }
            foreach (var row in intervals)
            {
                var mapping = Decode<IndexedStorageMapping>(row.Json);
                if (mapping.Scope != RowScope(id, row.Lifecycle, row.Partition) || RecordKey(mapping.Key) != row.MappingKey)
                    throw new StorageCorruptionException("A mapping interval disagrees with its recovery identity.");
            }
            var changesBySequence = changes.ToLookup(row => (row.Lifecycle, row.Partition, row.Sequence));
            var deltaRecords = ImmutableArray.CreateBuilder<IndexedBindingDelta>();
            foreach (var header in headers)
            {
                var selected = changesBySequence[(header.Lifecycle, header.Partition, header.Sequence)].Select(row => Decode<IndexedBindingChange>(row.Json));
                var ordered = selected.OrderBy(change => change.Key.Cell.LongId.Guid).ThenBy(change => change.Key.Cell.LongId.Value)
                    .ThenBy(change => change.Key.Cell.ShortId.Guid).ThenBy(change => change.Key.Cell.ShortId.Value)
                    .ThenBy(change => change.Key.ObjectId.Guid).ThenBy(change => change.Key.ObjectId.Value).ThenBy(change => change.Key.ObjectPartitionId).ToImmutableArray();
                if (ordered.Length != header.ChangeCount) throw new StorageCorruptionException("Recovery found an incomplete binding delta.");
                deltaRecords.Add(new(RowScope(id, header.Lifecycle, header.Partition), header.PreviousSequence, header.Sequence, ordered, header.EncodedBytes));
            }
            var headerKeys = headers.Select(header => (header.Lifecycle, header.Partition, header.Sequence)).ToHashSet();
            if (changes.Any(change => !headerKeys.Contains((change.Lifecycle, change.Partition, change.Sequence))))
                throw new StorageCorruptionException("Recovery found orphan binding changes.");
            var checkpointRecords = ImmutableArray.CreateBuilder<IndexedGraphCheckpoint>();
            foreach (var group in checkpointsById[id].GroupBy(row => (row.Lifecycle, row.Partition, row.Sequence)))
            {
                if (group.Count(row => row.BindingKey == "" && row.Json == "null") != 1) throw new StorageCorruptionException("A recovery checkpoint marker is absent or duplicated.");
                checkpointRecords.Add(IndexedDocumentGraph.Checkpoint(RowScope(id, group.Key.Lifecycle, group.Key.Partition), group.Key.Sequence,
                    group.Where(row => row.BindingKey != "").Select(row => Decode<IndexedObjectBinding>(row.Json))));
            }
            var snapshot = new NormalizedDocumentSnapshot(control,
                partitionsById[id].Select(row => new NormalizedPartitionRoot(Decode<PartitionHead>(row.Json), new(row.CheckpointSequence, row.ReplayChanges, row.ReplayBytes))).ToImmutableArray(),
                elementsById[id].Select(row => new ScopedGraphElement(RowScope(id, row.Lifecycle, row.Partition), Decode<GraphElementState>(row.Json))).ToImmutableArray(),
                visibilityById[id].Select(row => new NormalizedElementVisibility(RowScope(id, row.Lifecycle, row.Partition), ParseElementKey(row.ElementKey), row.StartSequence, row.EndSequence)).ToImmutableArray(),
                graph.Where(row => row.Kind == "revision").Select(row => Decode<IndexedRevisionManifest>(row.Json)).ToImmutableArray(),
                graph.Where(row => row.Kind == "object").Select(row => Decode<IndexedObjectDefinition>(row.Json)).ToImmutableArray(),
                graph.Where(row => row.Kind == "cell").Select(row => Decode<IndexedCellManifest>(row.Json)).ToImmutableArray(),
                graph.Where(row => row.Kind == "manifest").Select(row => Decode<IndexedStorageManifest>(row.Json)).ToImmutableArray(),
                intervals.Select(row => new NormalizedMappingInterval(Decode<IndexedStorageMapping>(row.Json), row.StartSequence, row.EndSequence)).ToImmutableArray(),
                rootsById[id].Select(row => new NormalizedMappingRoot(RowScope(id, row.Lifecycle, row.Partition), ParseElementKey(row.IndexKey), new(row.SerialGuid, (ulong)row.SerialValue), row.Sequence) { Head = Decode<PartitionHead>(row.Json) }).ToImmutableArray(),
                claimsById[id].Select(Decode<IndexedStorageMapping>).ToImmutableArray(), bindingsById[id].Select(Decode<IndexedObjectBinding>).ToImmutableArray(), deltaRecords.ToImmutable(), checkpointRecords.ToImmutable(),
                revisionsById[id].Select(Decode<DocumentRevisionRecord>).ToImmutableArray(), receiptsById[id].Select(Decode<DocumentOperationReceipt>).ToImmutableArray(),
                deliveriesById[id].Select(Decode<DocumentDelivery>).ToImmutableArray(), pathsById[id].ToImmutableArray(), referencesById[id].Select(row => new NormalizedContentReference(new(row.ObjectKey, row.Length, row.Sha256), row.ReferenceCount)
                    { IsPending = row.IsPending, AdmissionBytes = row.AdmissionBytes }).ToImmutableArray());
            NormalizedDocumentRecovery.Validate(snapshot, limits.AllowExistingHistory(head.Counters.Revisions), checkpointPolicy);
            var expectedMappings = intervals.Where(interval => interval.EndSequence is null).ToDictionary(interval => (interval.Lifecycle, interval.Partition, interval.MappingKey));
            if (actualMappings.Count() != expectedMappings.Count || actualMappings.Any(row => !expectedMappings.TryGetValue((row.Lifecycle, row.Partition, row.MappingKey), out var interval) ||
                interval.StartSequence != row.StartSequence || interval.Json != row.Json))
                throw new StorageCorruptionException("Current mapping rows disagree with immutable recovery intervals.");
            return snapshot;
        }
    }
    public ValueTask CheckRecoveryAsync(CancellationToken cancellationToken = default) => CheckHealthAsync(cancellationToken);
    public ValueTask<ProviderSnapshot> CaptureRecoveryAsync(CancellationToken cancellationToken = default) => ReadAsync(async db =>
    {
        var documents = ImmutableArray.CreateBuilder<NormalizedDocumentSnapshot>();
        await ExportInventoryAsync(db, cancellationToken, documents);
        var receipts = await db.Set<RecoveryReceiptRow>().AsNoTracking().OrderBy(row => row.OperationId).Select(row => row.ReceiptJson).ToArrayAsync(cancellationToken);
        return new ProviderSnapshot(documents.MoveToImmutable(), receipts.Select(Decode<RecoveryReceipt>).ToImmutableArray());
    }, cancellationToken);
    public ValueTask<RecoveryReceipt?> FindRecoveryReceiptAsync(Guid operationId, CancellationToken cancellationToken = default) => ReadAsync(async db =>
    {
        var json = await db.Set<RecoveryReceiptRow>().AsNoTracking().Where(row => row.OperationId == operationId).Select(row => row.ReceiptJson).SingleOrDefaultAsync(cancellationToken);
        var receipt = json is null ? null : Decode<RecoveryReceipt>(json);
        if (receipt is not null && receipt.OperationId != operationId) throw new StorageCorruptionException("Recovery receipt identity disagrees with its ledger key.");
        return receipt;
    }, cancellationToken);
    public async ValueTask<RecoveryReceipt> ImportRecoveryAsync(ProviderSnapshot snapshot, RecoveryReceipt receipt, CancellationToken cancellationToken = default)
    {
        if (snapshot.Snapshots.IsDefault || snapshot.Receipts.IsDefault || receipt.OperationId == Guid.Empty || string.IsNullOrEmpty(receipt.Fingerprint) ||
            snapshot.Snapshots.Select(document => document.Current.Head.ResourceId).Distinct().Count() != snapshot.Snapshots.Length ||
            snapshot.Receipts.Select(value => value.OperationId).Distinct().Count() != snapshot.Receipts.Length ||
            snapshot.Receipts.Any(value => value.OperationId == receipt.OperationId) || snapshot.Receipts.Length >= 1000 ||
            receipt.Documents != snapshot.Snapshots.Length || receipt.Snapshots != snapshot.Snapshots.Length)
            throw new StorageCorruptionException("Invalid normalized provider recovery identity, counts or receipt ledger.");
        foreach (var document in snapshot.Snapshots) NormalizedDocumentRecovery.Validate(document, limits, checkpointPolicy);
        var claimed = new HashSet<string>(StringComparer.Ordinal);
        foreach (var document in snapshot.Snapshots)
            foreach (var path in document.PathClaims)
                if (!claimed.Add(path)) throw new StorageCorruptionException("Recovery documents claim the same filename.");
        if (await FindRecoveryReceiptAsync(receipt.OperationId, cancellationToken) is { } accepted)
        { ProviderRecovery.CheckReceipt(accepted, receipt); return accepted; }
        await using (var verification = database.CreateContext())
        {
            var content = new RepositoryContentReader<TContext>(verification, validationContent, limits.MaxObjectBytes, database);
            await using var verified = await RecoveryContentSpool.CreateAsync(content,
                snapshot.Snapshots.SelectMany(document => document.ContentReferences).Where(value => !value.IsPending).Select(value => value.Handle),
                limits.MaxObjectBytes, cancellationToken);
            foreach (var document in snapshot.Snapshots) await ValidatePhysicalSnapshotAsync(document, verified, cancellationToken);
        }
        try
        {
            await using var db = database.CreateContext();
            await using var transaction = await db.Database.BeginTransactionAsync(cancellationToken);
            await database.ConfigureAsync(db, cancellationToken);
            await database.RecoveryGuardAsync(db, cancellationToken);
            var previous = await db.Set<RecoveryReceiptRow>().SingleOrDefaultAsync(row => row.OperationId == receipt.OperationId, cancellationToken);
            if (previous is not null)
            { var replay = Decode<RecoveryReceipt>(previous.ReceiptJson); ProviderRecovery.CheckReceipt(replay, receipt); return replay; }
            ProviderRecovery.CheckAdmission(snapshot with { Receipts = snapshot.Receipts.Add(receipt) }, limits, await database.ClockAsync(db, cancellationToken));
            if (await db.Set<RepositoryHeadRow>().AnyAsync(cancellationToken) || await db.Set<RecoveryReceiptRow>().AnyAsync(cancellationToken))
                throw new RecoveryConflictException("Recovery requires an empty normalized document namespace and receipt ledger.");
            var batch = new RecoveryImportBatch(db);
            foreach (var document in snapshot.Snapshots)
                foreach (var row in ImportRows(document)) await batch.AddAsync(row, cancellationToken);
            // All document batches and the ledger share this transaction. Intermediate
            // saves release tracked objects, never the namespace's atomic commit.
            foreach (var retained in snapshot.Receipts.Append(receipt))
                await batch.AddAsync(new RecoveryReceiptRow { OperationId = retained.OperationId, ReceiptJson = Encode(retained) }, cancellationToken);
            await batch.FlushAsync(cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            try { await transaction.CommitAsync(CancellationToken.None); }
            catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) { throw; }
            catch (IOException error)
            { throw new StorageUnavailableException("The recovery commit outcome is unknown. Resolve it through its recovery receipt before retrying.", error); }
            return receipt;
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) { throw; }
        catch (Exception error) when (database.IsUniqueViolation(error))
        { throw new RecoveryConflictException("A document identity or filename was claimed during recovery. No normalized state was imported."); }
        catch (Exception error) when (database.IsDatabaseException(error))
        { throw new StorageUnavailableException("Recovery publication failed or its commit outcome is unknown. Resolve the operation through its recovery receipt.", error); }
    }
    private async Task ValidatePhysicalSnapshotAsync(NormalizedDocumentSnapshot snapshot, IContentStore content, CancellationToken ct)
    {
        var id = snapshot.Current.Head.ResourceId;
        var lifecycle = snapshot.Current.Head.LifecycleGeneration;
        var elements = snapshot.Elements.ToDictionary(value => (value.Scope, value.Element.Id), value => value.Element);
        foreach (var partition in snapshot.Partitions)
        {
            var scope = new IndexedGraphScope(id, lifecycle, partition.Head.Kind);
            var before = partition.Head with { PublicationSequence = 0 };
            var after = partition.Head with { PublicationSequence = 1 };
            var projection = new PreparedPartitionPublication(before, after, snapshot.Elements.Where(value => value.Scope == scope).Select(value => value.Element).ToImmutableArray(),
                [], [], snapshot.GraphRevisions.Where(value => value.Scope == scope).ToImmutableArray(), snapshot.Objects.Where(value => value.Scope == scope).ToImmutableArray(),
                new(scope, 0, 1, [], 2))
            { Cells = snapshot.Cells.Where(value => value.Scope == scope).ToImmutableArray(), StorageManifests = snapshot.StorageManifests.Where(value => value.Scope == scope).ToImmutableArray() };
            await DocumentPublicationRules.ValidatePartitionPayloadsAsync(projection, content, limits, ct);
        }
        var reader = new GraphDocumentPackageReader((package, token) =>
        {
            var root = snapshot.MappingRoots.Single(value => value.Scope == package.Root.Scope && value.Id == package.Root.StorageIndex);
            var checkpoint = snapshot.Checkpoints.Where(value => value.Scope == root.Scope && value.Sequence <= root.Sequence).OrderByDescending(value => value.Sequence).First();
            var tail = snapshot.BindingDeltas.Where(value => value.Scope == root.Scope && value.Sequence > checkpoint.Sequence && value.Sequence <= root.Sequence).OrderBy(value => value.Sequence);
            IReadOnlyList<IndexedObjectBinding> bindings = IndexedDocumentGraph.Replay(checkpoint, tail, root.Sequence, checkpointPolicy);
            return ValueTask.FromResult(bindings);
        }, async (scope, elementId, token) =>
        {
            if (!elements.TryGetValue((scope, elementId), out var element)) throw new StorageCorruptionException("A recovered package references absent immutable metadata.");
            return new CellBridge.FssHttpB.DataElement((CellBridge.FssHttpB.DataElementType)element.Type, IndexedDocumentGraph.Restore(element.Id),
                new(element.Serial.Guid, element.Serial.Value)) { Data = await content.ReadVerifiedAsync(element.Payload, limits.MaxObjectBytes, token) };
        }, limits.MaxDocumentBytes);
        foreach (var package in snapshot.ApplicationRevisions.Select(value => value.Package).Append(snapshot.Current.Head.Package)
            .Concat(snapshot.Deliveries.Select(value => value.Package)).Distinct())
        { await using var verified = await reader.OpenReadAsync(package, ct); }
    }
    // Recovery has validated every immutable identity and owns an empty namespace.
    // Direct construction avoids ordinary publication's read-before-insert queries;
    // database constraints still reject conflicting or orphaned preexisting rows.
    private static IEnumerable<object> ImportRows(NormalizedDocumentSnapshot snapshot)
    {
        var head = snapshot.Current.Head; var id = head.ResourceId;
        yield return new RepositoryHeadRow { ResourceId = id, PathKey = head.PathKey, PathHash = Hash(head.PathKey), Lifecycle = head.LifecycleGeneration,
            StateVersion = head.StateVersion, IsDeleted = head.IsDeleted, PendingDeliveries = head.Counters.PendingDeliveries, DeliveryBlocked = head.Delivery?.BlockedReason is not null, Json = Encode(head) };
        yield return new RepositoryCoordinationRow { ResourceId = id, Json = Encode(snapshot.Current.Coordination) };
        foreach (var editor in snapshot.Current.Editors) yield return new RepositoryEditorRow { ResourceId = id, ClientId = editor.ClientId, ExpiresUtc = editor.ExpiresUtc, Json = Encode(editor) };
        foreach (var partition in snapshot.Partitions) yield return new RepositoryPartitionRow { ResourceId = id, Lifecycle = head.LifecycleGeneration,
            Partition = partition.Head.Kind, Sequence = partition.Head.PublicationSequence, CheckpointSequence = partition.ReplayPosition.CheckpointSequence,
            ReplayChanges = partition.ReplayPosition.Changes, ReplayBytes = partition.ReplayPosition.Bytes, Json = Encode(partition.Head) };
        foreach (var value in snapshot.Elements) yield return new RepositoryElementRow { ResourceId = id, Lifecycle = value.Scope.LifecycleGeneration,
            Partition = value.Scope.TargetPartition, ElementKey = ElementKey(value.Element.Id), SerialGuid = value.Element.Serial.Guid, SerialValue = value.Element.Serial.Value, Json = Encode(value.Element) };
        foreach (var value in snapshot.Visibility) yield return new RepositoryVisibilityRow { ResourceId = id, Lifecycle = value.Scope.LifecycleGeneration,
            Partition = value.Scope.TargetPartition, ElementKey = ElementKey(value.Element), StartSequence = value.StartSequence, EndSequence = value.EndSequence };
        foreach (var value in snapshot.GraphRevisions) yield return Graph(value.Scope, "revision", ElementKey(value.ElementId), "", Encode(value));
        foreach (var value in snapshot.Objects) yield return Graph(value.Scope, "object", ElementKey(value.GroupElement), value.Ordinal.ToString("D10"), Encode(value));
        foreach (var value in snapshot.Cells) yield return Graph(value.Scope, "cell", ElementKey(value.ElementId), "", Encode(value));
        foreach (var value in snapshot.StorageManifests) yield return Graph(value.Scope, "manifest", ElementKey(value.ElementId), "", Encode(value));
        foreach (var value in snapshot.MappingIntervals)
        {
            var mapping = value.Mapping; var json = Encode(mapping);
            yield return new RepositoryMappingIntervalRow { ResourceId = id, Lifecycle = mapping.Scope.LifecycleGeneration, Partition = mapping.Scope.TargetPartition,
                MappingKey = RecordKey(mapping.Key), StartSequence = value.StartSequence, EndSequence = value.EndSequence, Json = json };
            if (value.EndSequence is null) yield return new RepositoryMappingRow { ResourceId = id, Lifecycle = mapping.Scope.LifecycleGeneration,
                Partition = mapping.Scope.TargetPartition, MappingKey = RecordKey(mapping.Key), StartSequence = value.StartSequence, Json = json };
        }
        foreach (var value in snapshot.MappingRoots) yield return new RepositoryMappingRootRow { ResourceId = id, Lifecycle = value.Scope.LifecycleGeneration,
            Partition = value.Scope.TargetPartition, IndexKey = ElementKey(value.Id), Sequence = value.Sequence, SerialGuid = value.Serial.Guid, SerialValue = value.Serial.Value, Json = Encode(value.Head) };
        foreach (var value in snapshot.MappingClaims) yield return new RepositoryMappingClaimRow { ResourceId = id, Lifecycle = value.Scope.LifecycleGeneration,
            Partition = value.Scope.TargetPartition, SerialGuid = value.Serial.Guid, SerialValue = value.Serial.Value, Json = Encode(value) };
        foreach (var value in snapshot.CurrentBindings) yield return new RepositoryBindingRow { ResourceId = id, Lifecycle = value.Key.Scope.LifecycleGeneration,
            Partition = value.Key.Scope.TargetPartition, BindingKey = RecordKey(value.Key), Json = Encode(value) };
        foreach (var delta in snapshot.BindingDeltas)
        {
            yield return new RepositoryDeltaRow { ResourceId = id, Lifecycle = delta.Scope.LifecycleGeneration, Partition = delta.Scope.TargetPartition,
                Sequence = delta.Sequence, PreviousSequence = delta.PreviousSequence, ChangeCount = delta.Changes.Length, EncodedBytes = delta.EncodedBytes };
            foreach (var value in delta.Changes) yield return new RepositoryBindingChangeRow { ResourceId = id, Lifecycle = delta.Scope.LifecycleGeneration,
                Partition = delta.Scope.TargetPartition, Sequence = delta.Sequence, BindingKey = RecordKey(value.Key), Json = Encode(value) };
        }
        foreach (var checkpoint in snapshot.Checkpoints)
        {
            yield return new RepositoryCheckpointRow { ResourceId = id, Lifecycle = checkpoint.Scope.LifecycleGeneration,
                Partition = checkpoint.Scope.TargetPartition, Sequence = checkpoint.Sequence, BindingKey = "", Json = "null" };
            foreach (var value in checkpoint.Bindings) yield return new RepositoryCheckpointRow { ResourceId = id, Lifecycle = checkpoint.Scope.LifecycleGeneration,
                Partition = checkpoint.Scope.TargetPartition, Sequence = checkpoint.Sequence, BindingKey = RecordKey(value.Key), Json = Encode(value) };
        }
        foreach (var value in snapshot.ApplicationRevisions)
        {
            if (value.Package.RevisionNumber != value.RevisionNumber)
                throw new StorageCorruptionException("Application revision identity disagrees with its package.");
            yield return new RepositoryRevisionRow { ResourceId = id, Lifecycle = head.LifecycleGeneration,
                RevisionNumber = value.RevisionNumber, Json = Encode(value) };
        }
        foreach (var value in snapshot.Receipts)
        {
            if (string.IsNullOrWhiteSpace(value.Operation.OperationKey))
                throw new StorageCorruptionException("A recovery receipt requires its scoped operation key.");
            yield return new RepositoryReceiptRow { ResourceId = id, Lifecycle = value.Operation.LifecycleGeneration,
                Family = (int)value.Operation.Family, Partition = value.Operation.PartitionKind, OperationHash = Hash(value.Operation.OperationKey), Json = Encode(value) };
        }
        foreach (var value in snapshot.Deliveries) yield return new RepositoryDeliveryRow { ResourceId = id, OperationId = value.OperationId, Sequence = value.Sequence, Json = Encode(value) };
        foreach (var path in snapshot.PathClaims) yield return new RepositoryPathRow { ResourceId = id, PathHash = Hash(path), PathKey = path };
        foreach (var value in snapshot.ContentReferences) yield return new RepositoryReferenceRow { ResourceId = id, ObjectKey = value.Handle.Key,
            Length = value.Handle.Length, Sha256 = value.Handle.Sha256, ReferenceCount = value.ReferenceCount,
            IsPending = value.IsPending, AdmissionBytes = value.AdmissionBytes };

        static RepositoryGraphRow Graph(IndexedGraphScope scope, string kind, string owner, string key, string json) => new()
        { ResourceId = scope.ResourceId, Lifecycle = scope.LifecycleGeneration, Partition = scope.TargetPartition, Kind = kind, OwnerKey = owner, RecordKey = key, Json = json };
    }
}
