using System.Data.Common;
using System.Text;
using System.Text.Json.Nodes;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;
using Microsoft.EntityFrameworkCore.Infrastructure;

#if CELLBRIDGE_SQLSERVER
namespace CellBridge.Lists.SqlServer;

public sealed partial class SqlServerListEngine : IListRecordBatchMutations
#else
namespace CellBridge.Lists.PostgreSql;

public sealed partial class PostgreSqlListEngine : IListRecordBatchMutations
#endif
{
    public Task<ListRecordBatchResult> ApplyRecordBatchAsync(ListActor actor, Guid workspaceId, Guid listId,
        ListRecordBatchRequest request, CancellationToken ct = default) =>
        _engine.ApplyRecordBatchAsync(actor, workspaceId, listId, request, ct);
}

internal sealed partial class EfListEngine : IListRecordBatchMutations
{
    public async Task<ListRecordBatchResult> ApplyRecordBatchAsync(ListActor actor, Guid workspaceId, Guid listId,
        ListRecordBatchRequest request, CancellationToken ct = default)
    {
        ValidateActor(actor);
        ArgumentNullException.ThrowIfNull(request);
        if (listId == Guid.Empty) throw Validation("A list ID is required.");
        ListValidation.ValidateRecordBatch(request, _limits);
        var operations = request.Operations.Select(operation => operation with
        {
            Changes = operation.Changes?.Select(change => change with { Value = change.Value?.DeepClone() }).ToArray()
        }).ToArray();
        var patches = operations.Where(operation => operation.Operation == ListRecordBatchOperationKind.Patch).ToArray();
        var referenceFields = patches.SelectMany(operation => operation.Changes!)
            .Where(change => !change.Remove && change.Value is not null).Select(change => change.FieldId).ToHashSet();
        var access = patches.Length == 0 ? ListAccess.Write : ListAccess.Read | ListAccess.Write;
        var authorization = patches.Length == 0
            ? await AuthorizeOperationAsync(actor, workspaceId, [(listId, ListAuthorizationAction.Write)], ct)
            : await AuthorizeForListWithReferencesAsync(actor, workspaceId, listId,
                [ListAuthorizationAction.Read, ListAuthorizationAction.Write], referenceFields, ct);

        // A later operation can take record and reference locks after an earlier
        // one takes the quota lock. Exclude other workspace operations before
        // taking any of those locks to avoid reversing their usual lock order.
        return await InTransactionAsync(workspaceId, exclusiveAuthorization: true, authorization,
            async (db, connection, transaction) =>
            {
                // Save interceptors may replace patch values. Keep their established
                // per-operation publication callbacks and validation.
                if (db.GetService<IInterceptors>().Aggregate<ISaveChangesInterceptor>() is not null)
                    return await ApplyRecordBatchWithInterceptorsAsync(db, connection, transaction,
                        actor, workspaceId, listId, request, operations, access, authorization, ct);

                return await ApplyRecordBatchBatchedAsync(db, connection, transaction,
                    actor, workspaceId, listId, request, operations, access, authorization, ct);
            }, ct, mutation: true);
    }

    private async Task<ListRecordBatchResult> ApplyRecordBatchBatchedAsync(ListDbContext db,
        DbConnection connection, DbTransaction transaction, ListActor actor, Guid workspaceId, Guid listId,
        ListRecordBatchRequest request, ListRecordBatchOperation[] operations, ListAccess access,
        OperationAuthorization? authorization, CancellationToken ct)
    {
        var definition = await ReadListDefinitionAsync(db, connection, transaction, workspaceId, listId,
            actor.Subject, access, ct, authorization);
        if (definition.SchemaVersion != request.SchemaVersion)
            throw Conflict("The current schema version is required.");

        // On SQL Server, host-authorized reads take a shared list lock instead of
        // the workspace lock. Upgrade to the exclusive list lock after admission
        // so no concurrent reader observes partially applied batch rows.
        if (RequiresPublicationReadback)
            await _locks.ListExclusiveAsync(db, workspaceId, listId, ct);

        var quotaState = await _locks.LockedQuota(db, workspaceId)
            .Select(row => new
            {
                Workspace = row,
                Now = ListDbContext.ClockTimestamp()
            }).SingleOrDefaultAsync(ct) ?? throw NotFound();
        var workspace = quotaState.Workspace;
        var now = quotaState.Now;

        var recordIds = operations.Select(operation => operation.RecordId).ToArray();
        var recordRows = await db.Records
            .Where(row => row.WorkspaceId == workspaceId && row.ListId == listId && recordIds.Contains(row.RecordId))
            .ToDictionaryAsync(row => row.RecordId, ct);

        var referenceFieldIds = definition.Fields
            .Where(field => field.Type == ListFieldType.Reference)
            .Select(field => field.Id).ToHashSet();

        // Prepare each operation in exact request order to preserve error precedence
        // while collecting all JSON sizes, reference targets, and edge IDs for batched queries.
        var prepared = new List<PreparedBatchOperation>(operations.Length);
        ListException? preparationFailure = null;
        var uniqueFields = definition.Fields.Where(field => field.Unique).ToArray();
        var patchJsons = new List<string>();
        var patchJsonOpIndices = new List<int>();
        var allAssignedReferences = new List<ReferenceAssignment>();
        var sourceRefRecordIds = new HashSet<Guid>();
        var deletedRecordIds = new List<Guid>();
        var pruneCandidateIds = new List<Guid>();
        long maxPruneCutoff = 0;

        for (var index = 0; index < operations.Length; index++)
        {
            ct.ThrowIfCancellationRequested();
            try
            {
                var operation = operations[index];
                if (!recordRows.TryGetValue(operation.RecordId, out var row))
                    throw NotFound();
                var current = ToListRecord(row);
                if (current.Revision != operation.ExpectedRevision)
                    throw Conflict("The record revision changed.");

                var nextRevision = checked(current.Revision + 1);
                var cutoff = nextRevision - HistoryWindow;
                if (cutoff > 1)
                {
                    pruneCandidateIds.Add(current.Id);
                    if (cutoff > maxPruneCutoff) maxPruneCutoff = cutoff;
                }

                var previousBytes = StoredRecordBytes(row.ValuesJson);
                if (operation.Operation == ListRecordBatchOperationKind.Delete)
                {
                    deletedRecordIds.Add(current.Id);
                    sourceRefRecordIds.Add(current.Id);
                    prepared.Add(new PreparedBatchOperation(operation, row, current, previousBytes, nextRevision,
                        null, null, null, null, null, GetUniqueChanges(uniqueFields, current.Id, current.Values, null)));
                }
                else
                {
                    var values = ListValidation.ApplyChanges(definition, current.Values, operation.Changes!, _limits);
                    var changedRefIds = operation.Changes!
                        .Where(change => referenceFieldIds.Contains(change.FieldId))
                        .Select(change => change.FieldId).ToHashSet();
                    var assignedRefIds = operation.Changes!
                        .Where(change => !change.Remove && changedRefIds.Contains(change.FieldId))
                        .Select(change => change.FieldId).ToHashSet();
                    var references = ReferenceAssignments(definition, values, assignedRefIds);
                    if (changedRefIds.Count != 0) sourceRefRecordIds.Add(current.Id);
                    if (references.Count != 0) allAssignedReferences.AddRange(references);
                    var normalizedValues = ListJson.NormalizeOwnedRecordValues(values);
                    var valuesJson = normalizedValues.ToJsonString();
                    patchJsonOpIndices.Add(index);
                    patchJsons.Add(valuesJson);
                    prepared.Add(new PreparedBatchOperation(operation, row, current, previousBytes, nextRevision,
                        normalizedValues, valuesJson, changedRefIds, references,
                        operation.Changes!.Select(change => change.FieldId).ToArray(),
                        GetUniqueChanges(uniqueFields, current.Id, current.Values, normalizedValues)));
                }
            }
            catch (ListException exception)
            {
                // Earlier operations may still fail their database-backed checks.
                preparationFailure = exception;
                break;
            }
        }

        // Batch-compute canonical JSON byte lengths (1 SQL query on PostgreSQL, in-memory on SQL Server).
        var patchBytesByIndex = new Dictionary<int, long>(patchJsons.Count);
        if (patchJsons.Count != 0)
        {
            var byteCounts = await CanonicalJsonBytesBatchAsync(db, patchJsons.ToArray(), ct);
            for (var i = 0; i < patchJsonOpIndices.Count; i++)
                patchBytesByIndex[patchJsonOpIndices[i]] = byteCounts[i];
        }

        // Batch-load reference target list definitions and lock existing target rows if any patch assigns a reference.
        Dictionary<Guid, ListDefinition>? targetDefinitions = null;
        HashSet<(Guid ListId, Guid RecordId)>? existingReferenceTargets = null;
        if (allAssignedReferences.Count != 0)
        {
            var targetListIds = allAssignedReferences.Select(reference => reference.TargetListId).Distinct()
                .Where(target => authorization is null || authorization.Allows(target, ListAuthorizationAction.Read)).ToArray();
            var rawDefinitions = authorization is null
                ? await (from list in db.Lists.AsNoTracking()
                    join schema in db.ListSchemas.AsNoTracking()
                        on new { list.WorkspaceId, list.ListId, list.SchemaVersion }
                        equals new { schema.WorkspaceId, schema.ListId, schema.SchemaVersion }
                    join grant in GrantsFor(db, actor.Subject).AsNoTracking()
                        on new { list.WorkspaceId, list.ListId } equals new { grant.WorkspaceId, grant.ListId }
                    where list.WorkspaceId == workspaceId && list.ArchivedUtc == null && targetListIds.Contains(list.ListId) &&
                          (grant.Access & (int)ListAccess.Read) != 0
                    select new { list.ListId, schema.Definition })
                    .ToDictionaryAsync(row => row.ListId, row => row.Definition, ct)
                : await (from list in db.Lists.AsNoTracking()
                    join schema in db.ListSchemas.AsNoTracking()
                        on new { list.WorkspaceId, list.ListId, list.SchemaVersion }
                        equals new { schema.WorkspaceId, schema.ListId, schema.SchemaVersion }
                    where list.WorkspaceId == workspaceId && list.ArchivedUtc == null && targetListIds.Contains(list.ListId)
                    select new { list.ListId, schema.Definition })
                    .ToDictionaryAsync(row => row.ListId, row => row.Definition, ct);
            targetDefinitions = rawDefinitions.ToDictionary(pair => pair.Key,
                pair => ListJson.Deserialize<ListDefinition>(pair.Value));

            var lockableTargets = allAssignedReferences
                .Where(assignment =>
                    targetDefinitions.TryGetValue(assignment.TargetListId, out var targetDefinition) &&
                    (assignment.DisplayFieldId is not { } displayId || targetDefinition.Fields.Any(field => field.Id == displayId)))
                .Select(assignment => (assignment.TargetListId, assignment.TargetRecordId))
                .Distinct()
                .ToArray();
            existingReferenceTargets = await LockBatchReferenceTargetsAsync(db, workspaceId, lockableTargets, ct);
        }

        // Batch-load outgoing reference edges for affected source records and incoming edges targeting deleted records.
        var outgoingBySource = new Dictionary<Guid, List<RecordReferenceRow>>();
        if (sourceRefRecordIds.Count != 0)
        {
            var sourceIds = sourceRefRecordIds.ToArray();
            var outgoing = await db.RecordReferences
                .Where(row => row.WorkspaceId == workspaceId && row.SourceListId == listId &&
                              sourceIds.Contains(row.SourceRecordId))
                .ToListAsync(ct);
            foreach (var edge in outgoing)
            {
                if (!outgoingBySource.TryGetValue(edge.SourceRecordId, out var list))
                {
                    list = [];
                    outgoingBySource[edge.SourceRecordId] = list;
                }
                list.Add(edge);
            }
        }

        var incomingByDeletedTarget = new Dictionary<Guid, HashSet<(Guid SourceListId, Guid SourceRecordId, Guid FieldId)>>();
        if (deletedRecordIds.Count != 0)
        {
            var deleteIds = deletedRecordIds.ToArray();
            var incoming = await db.RecordReferences.AsNoTracking()
                .Where(row => row.WorkspaceId == workspaceId && row.TargetListId == listId &&
                              deleteIds.Contains(row.TargetRecordId))
                .Select(row => new { row.SourceListId, row.SourceRecordId, row.FieldId, row.TargetRecordId })
                .ToListAsync(ct);
            foreach (var edge in incoming)
            {
                if (!incomingByDeletedTarget.TryGetValue(edge.TargetRecordId, out var set))
                {
                    set = [];
                    incomingByDeletedTarget[edge.TargetRecordId] = set;
                }
                set.Add((edge.SourceListId, edge.SourceRecordId, edge.FieldId));
            }
        }

        // Batch-load expired history revision keys/sizes once if any record crosses the HistoryWindow threshold.
        var expiredByRecord = new Dictionary<Guid, List<(long Revision, long StoredBytes)>>();
        if (pruneCandidateIds.Count != 0)
        {
            var pruneIds = pruneCandidateIds.ToArray();
            var archived = await db.RecordRevisions.AsNoTracking()
                .Where(row => row.WorkspaceId == workspaceId && row.ListId == listId &&
                              pruneIds.Contains(row.RecordId) && row.Revision < maxPruneCutoff)
                .Select(row => new { row.RecordId, row.Revision, row.StoredBytes })
                .ToListAsync(ct);
            foreach (var item in archived)
            {
                if (!expiredByRecord.TryGetValue(item.RecordId, out var list))
                {
                    list = [];
                    expiredByRecord[item.RecordId] = list;
                }
                list.Add((item.Revision, item.StoredBytes));
            }
        }

        // Apply all operations sequentially in memory, preserving exact intra-batch reference
        // ordering, audit event order, history retention, and quota accounting.
        var results = new ListRecordBatchItem[operations.Length];
        var auditRows = new AuditEventRow[operations.Length];
        var uniqueChanges = prepared.SelectMany(item => item.UniqueChanges).ToArray();
        var uniqueOwners = await ReadUniqueOwnersAsync(db, definition, uniqueChanges, ct);
        var deletedInBatch = new HashSet<Guid>();
        var deletedRowsToRemove = new List<RecordRow>();
        var hasReferenceChanges = false;
        var receiptsExhausted = false;

        for (var index = 0; index < prepared.Count; index++)
        {
            var item = prepared[index];
            var row = item.Row;
            var current = item.Current;
            var revision = item.NextRevision;

            long valueBytes = 0;
            if (item.Operation.Operation == ListRecordBatchOperationKind.Patch)
            {
                if (authorization is not null &&
                    item.References!.Any(reference => !authorization.Allows(reference.TargetListId, ListAuthorizationAction.Read)))
                    throw NotFound();
                if (item.References!.Count != 0)
                {
                    foreach (var assignment in item.References.OrderBy(r => r.FieldId))
                    {
                        if (!targetDefinitions!.TryGetValue(assignment.TargetListId, out var targetDefinition))
                            throw NotFound();
                        if (assignment.DisplayFieldId is { } displayId &&
                            targetDefinition.Fields.All(field => field.Id != displayId))
                            throw Validation("The reference display field does not exist.");
                        if (!existingReferenceTargets!.Contains((assignment.TargetListId, assignment.TargetRecordId)) ||
                            (assignment.TargetListId == listId && deletedInBatch.Contains(assignment.TargetRecordId)))
                            throw Validation("The reference target does not exist.");
                    }
                }

                valueBytes = patchBytesByIndex[index];
                if (valueBytes > _limits.MaxRecordBytes)
                    throw Limit("The normalized record exceeds the configured byte limit.");
            }

            RequireAuditCapacity(workspace);

            long prunedHistoryBytes = 0;
            var cutoff = revision - HistoryWindow;
            if (cutoff > 1 && expiredByRecord.TryGetValue(current.Id, out var candidates))
            {
                foreach (var entry in candidates)
                {
                    if (entry.Revision >= cutoff) continue;
                    db.RecordRevisions.Remove(new RecordRevisionRow
                    {
                        WorkspaceId = workspaceId,
                        ListId = listId,
                        RecordId = current.Id,
                        Revision = entry.Revision
                    });
                    prunedHistoryBytes = checked(prunedHistoryBytes + entry.StoredBytes);
                }
            }

            var archiveBytes = checked(item.PreviousBytes + 128L +
                Encoding.UTF8.GetByteCount(row.CreatedBy) + Encoding.UTF8.GetByteCount(row.ModifiedBy));
            var historyDelta = checked(archiveBytes - prunedHistoryBytes);

            db.RecordRevisions.Add(new RecordRevisionRow
            {
                WorkspaceId = workspaceId,
                ListId = listId,
                RecordId = current.Id,
                Revision = row.Revision,
                SchemaVersion = row.SchemaVersion,
                Number = row.Number,
                ValuesJson = row.ValuesJson,
                CreatedUtc = row.CreatedUtc,
                ModifiedUtc = row.ModifiedUtc,
                CreatedBy = row.CreatedBy,
                ModifiedBy = row.ModifiedBy,
                StoredBytes = archiveBytes
            });

            if (item.Operation.Operation == ListRecordBatchOperationKind.Delete)
            {
                // Remove this record's outgoing references first (matches PersistDeleteAsync).
                if (outgoingBySource.TryGetValue(current.Id, out var outgoingEdges) && outgoingEdges.Count != 0)
                {
                    foreach (var edge in outgoingEdges)
                    {
                        if (edge.TargetListId == listId &&
                            incomingByDeletedTarget.TryGetValue(edge.TargetRecordId, out var targetSet))
                            targetSet.Remove((listId, current.Id, edge.FieldId));
                    }
                    db.RecordReferences.RemoveRange(outgoingEdges);
                    hasReferenceChanges = true;
                }

                var auditBytes = AuditStorageBytes(actor.Subject, "record.delete", 0);
                var deletionBytes = 96L + Encoding.UTF8.GetByteCount(actor.Subject);
                var storageDelta = checked(historyDelta + deletionBytes + auditBytes - item.PreviousBytes);
                if (!receiptsExhausted && _limits.MaxWorkspaceBytes is { } maxBeforeDelete &&
                    workspace.StoredBytes + storageDelta > maxBeforeDelete)
                    receiptsExhausted = await PruneBatchReceiptsAsync(db, workspace, now, storageDelta, maxBeforeDelete, ct);
                var nextBytes = Math.Max(0, checked(workspace.StoredBytes + storageDelta));
                if (_limits.MaxWorkspaceBytes is { } maxDeleteBytes && nextBytes > maxDeleteBytes)
                    throw Limit("The workspace storage or audit limit has been reached.");
                workspace.StoredBytes = nextBytes;
                workspace.AuditCount = checked(workspace.AuditCount + 1);

                if (incomingByDeletedTarget.TryGetValue(current.Id, out var remainingIncoming) && remainingIncoming.Count != 0)
                    throw Conflict("The record is referenced by another record.");

                deletedInBatch.Add(current.Id);
                deletedRowsToRemove.Add(row);
                db.DeletedRecords.Add(new DeletedRecordRow
                {
                    WorkspaceId = workspaceId,
                    ListId = listId,
                    RecordId = current.Id,
                    Number = current.Number,
                    Revision = revision,
                    DeletedUtc = now,
                    DeletedBy = actor.Subject,
                    StoredBytes = deletionBytes
                });
            }
            else
            {
                var auditFields = item.AuditFields!;
                if (RequiresPublicationReadback) Array.Sort(auditFields);
                var auditBytes = AuditStorageBytes(actor.Subject, "record.update", auditFields.Length);
                var storageDelta = checked(valueBytes - item.PreviousBytes + auditBytes + historyDelta);
                if (!receiptsExhausted && _limits.MaxWorkspaceBytes is { } maxBeforePatch &&
                    workspace.StoredBytes + storageDelta > maxBeforePatch)
                    receiptsExhausted = await PruneBatchReceiptsAsync(db, workspace, now, storageDelta, maxBeforePatch, ct);
                workspace.StoredBytes = checked(workspace.StoredBytes + storageDelta);
                workspace.AuditCount = checked(workspace.AuditCount + 1);
                RequireWorkspaceQuota(workspace);

                row.SchemaVersion = definition.SchemaVersion;
                row.Revision = revision;
                row.ValuesJson = item.ValuesJson!;
                row.ModifiedUtc = now;
                row.ModifiedBy = actor.Subject;

                if (item.ChangedReferenceIds!.Count != 0)
                {
                    var replacements = item.References!.ToDictionary(reference => reference.FieldId);
                    if (outgoingBySource.TryGetValue(current.Id, out var existingEdges))
                    {
                        foreach (var edge in existingEdges)
                        {
                            if (!item.ChangedReferenceIds.Contains(edge.FieldId)) continue;
                            if (edge.TargetListId == listId &&
                                incomingByDeletedTarget.TryGetValue(edge.TargetRecordId, out var oldTargetSet))
                                oldTargetSet.Remove((listId, current.Id, edge.FieldId));

                            if (!replacements.Remove(edge.FieldId, out var replacement))
                            {
                                db.RecordReferences.Remove(edge);
                                hasReferenceChanges = true;
                            }
                            else
                            {
                                hasReferenceChanges = true;
                                edge.TargetListId = replacement.TargetListId;
                                edge.TargetRecordId = replacement.TargetRecordId;
                                if (replacement.TargetListId == listId &&
                                    incomingByDeletedTarget.TryGetValue(replacement.TargetRecordId, out var newTargetSet))
                                    newTargetSet.Add((listId, current.Id, edge.FieldId));
                            }
                        }
                    }

                    foreach (var replacement in replacements.Values)
                    {
                        db.RecordReferences.Add(new RecordReferenceRow
                        {
                            WorkspaceId = workspaceId,
                            SourceListId = listId,
                            SourceRecordId = current.Id,
                            FieldId = replacement.FieldId,
                            TargetListId = replacement.TargetListId,
                            TargetRecordId = replacement.TargetRecordId
                        });
                        if (replacement.TargetListId == listId &&
                            incomingByDeletedTarget.TryGetValue(replacement.TargetRecordId, out var targetSet))
                            targetSet.Add((listId, current.Id, replacement.FieldId));
                    }
                }
            }

            var audit = new AuditEventRow
            {
                WorkspaceId = workspaceId,
                Utc = now,
                Actor = actor.Subject,
                Action = item.NormalizedValues is null ? "record.delete" : "record.update",
                ListId = listId,
                RecordId = current.Id,
                Revision = revision,
                FieldIds = item.AuditFields ?? []
            };
            auditRows[index] = audit;
            db.AuditEvents.Add(audit);
            ApplyUniqueChanges(item.UniqueChanges, uniqueOwners);
            results[index] = new(current.Id, item.Operation.Operation, revision);
        }
        if (preparationFailure is not null) throw preparationFailure;

        try
        {
            // Edges removed or retargeted by earlier operations must be saved
            // before deleting their old targets.
            if (deletedRowsToRemove.Count != 0 && hasReferenceChanges)
                await SaveRequiredAsync(db, ct);

            if (deletedRowsToRemove.Count != 0)
                db.Records.RemoveRange(deletedRowsToRemove);

            await SaveRequiredAsync(db, ct);
        }
        catch (Exception ex) when (IsReferenceViolation(ex))
        {
            throw deletedRowsToRemove.Count != 0
                ? Conflict("The record is referenced by another record.")
                : Validation("The reference target does not exist.");
        }

        await WriteUniqueChangesAsync(db, definition, uniqueChanges, ct);
        var storedOwners = await ReadUniqueOwnersAsync(db, definition, uniqueChanges, ct);
        if (uniqueOwners.Count != storedOwners.Count ||
            uniqueOwners.Any(pair => !storedOwners.TryGetValue(pair.Key, out var owner) || owner != pair.Value))
            throw InvalidPublication();

        var referencePatches = prepared.Where(item => item.ChangedReferenceIds is { Count: > 0 })
            .ToDictionary(item => item.Current.Id);
        if (referencePatches.Count != 0)
        {
            var sourceIds = referencePatches.Keys.ToArray();
            var edges = await db.RecordReferences.AsNoTracking().Where(row => row.WorkspaceId == workspaceId &&
                row.SourceListId == listId && sourceIds.Contains(row.SourceRecordId))
                .Select(row => new { row.SourceRecordId, row.FieldId, row.TargetListId, row.TargetRecordId })
                .ToListAsync(ct);
            var actual = edges.ToDictionary(row => (row.SourceRecordId, row.FieldId),
                row => (row.TargetListId, row.TargetRecordId));
            foreach (var item in referencePatches.Values)
            {
                foreach (var assignment in item.References!)
                {
                    if (!actual.Remove((item.Current.Id, assignment.FieldId), out var target) ||
                        target != (assignment.TargetListId, assignment.TargetRecordId))
                        throw InvalidPublication();
                }
            }
            if (actual.Keys.Any(key => referencePatches[key.SourceRecordId].ChangedReferenceIds!.Contains(key.FieldId)))
                throw InvalidPublication();
        }

        var publications = prepared.Select((item, index) => new BatchPublication(item.Current, item.NextRevision,
            actor.Subject, now, item.NormalizedValues is null ? null : item.Current with
            {
                SchemaVersion = definition.SchemaVersion,
                Revision = item.NextRevision,
                Values = item.NormalizedValues,
                ModifiedUtc = now,
                ModifiedBy = actor.Subject
            }, item.AuditFields?.ToHashSet(), item.PreviousBytes, auditRows[index].Id,
            patchBytesByIndex.TryGetValue(index, out var updatedBytes) ? updatedBytes : null)).ToArray();
        await VerifyBatchPublicationAsync(db, publications, ct);
        var ledger = await db.Workspaces.AsNoTracking().Where(row => row.WorkspaceId == workspaceId)
            .Select(row => new { row.StoredBytes, row.AuditCount }).SingleOrDefaultAsync(ct);
        if (ledger is null || ledger.StoredBytes != workspace.StoredBytes || ledger.AuditCount != workspace.AuditCount)
            throw InvalidPublication();
        return new ListRecordBatchResult(request.SchemaVersion, results);
    }

    private static async Task<bool> PruneBatchReceiptsAsync(ListDbContext db, WorkspaceRow workspace,
        DateTimeOffset now, long delta, long maximum, CancellationToken ct)
    {
        const int pageSize = 64;
        var page = db.CreateReceipts.Where(row => row.WorkspaceId == workspace.WorkspaceId && row.ExpiresUtc <= now)
            .OrderBy(row => row.ExpiresUtc).ThenBy(row => row.ListId).ThenBy(row => row.RecordId).Take(pageSize);
        while (true)
        {
            var expired = await page.Select(row => new { row.Actor, row.RequestDigest }).ToListAsync(ct);
            if (expired.Count != 0)
            {
                if (await page.ExecuteDeleteAsync(ct) != expired.Count) throw InvalidPublication();
                workspace.StoredBytes = Math.Max(0, checked(workspace.StoredBytes -
                    expired.Sum(row => ReceiptBytes(row.Actor, row.RequestDigest))));
            }
            if (expired.Count < pageSize) return true;
            if (workspace.StoredBytes + delta <= maximum) return false;
        }
    }

    private async Task<ListRecordBatchResult> ApplyRecordBatchWithInterceptorsAsync(ListDbContext db,
        DbConnection connection, DbTransaction transaction, ListActor actor, Guid workspaceId, Guid listId,
        ListRecordBatchRequest request, ListRecordBatchOperation[] operations, ListAccess access,
        OperationAuthorization? authorization, CancellationToken ct)
    {
        var results = new ListRecordBatchItem[operations.Length];
        for (var index = 0; index < operations.Length; index++)
        {
            ct.ThrowIfCancellationRequested();
            var operation = operations[index];
            var deleting = operation.Operation == ListRecordBatchOperationKind.Delete;
            var context = await ReadMutationContextAsync(db, connection, transaction, workspaceId, listId,
                operation.RecordId, actor.Subject, access, deleteLock: deleting, ct, authorization);
            if (context.Definition.SchemaVersion != request.SchemaVersion)
                throw Conflict("The current schema version is required.");
            var current = RequireRecordRevision(context, operation.ExpectedRevision);
            var revision = checked(current.Revision + 1);
            if (deleting)
            {
                var deletedUtc = await ApplyRecordDeleteAsync(db, current, context, actor.Subject, ct);
                await VerifyBatchPublicationAsync(db, [new(current, revision, actor.Subject, deletedUtc,
                    null, null, context.RecordBytes)], ct);
            }
            else
            {
                var updated = await ApplyRecordPatchAsync(db, connection, transaction, current, context,
                    operation.Changes!, actor.Subject, authorization, ct);
                var fields = operation.Changes!.Select(change => change.FieldId)
                    .Concat(ChangedFields(current.Values, updated.Values)).ToHashSet();
                await VerifyBatchPublicationAsync(db, [new(current, revision, actor.Subject, updated.ModifiedUtc,
                    updated, fields, context.RecordBytes)], ct);
            }
            results[index] = new(current.Id, operation.Operation, revision);
            // The next operation must load the ledger and edges as saved by this one.
            db.ChangeTracker.Clear();
        }
        return new ListRecordBatchResult(request.SchemaVersion, results);
    }

    private sealed record PreparedBatchOperation(
        ListRecordBatchOperation Operation,
        RecordRow Row,
        ListRecord Current,
        long PreviousBytes,
        long NextRevision,
        JsonObject? NormalizedValues,
        string? ValuesJson,
        HashSet<Guid>? ChangedReferenceIds,
        List<ReferenceAssignment>? References,
        Guid[]? AuditFields,
        UniqueChange[] UniqueChanges);

    private sealed record BatchPublication(ListRecord Previous, long Revision, string Subject, DateTimeOffset Utc,
        ListRecord? Updated, HashSet<Guid>? PatchFields, long PreviousBytes, long? AuditId = null,
        long? UpdatedBytes = null);

    private static async Task VerifyBatchPublicationAsync(ListDbContext db, BatchPublication[] publications,
        CancellationToken ct)
    {
        var workspaceId = publications[0].Previous.WorkspaceId;
        var listId = publications[0].Previous.ListId;
        var ids = publications.Select(item => item.Previous.Id).ToArray();
        var live = db.Records.AsNoTracking().Where(row => row.WorkspaceId == workspaceId && row.ListId == listId &&
            ids.Contains(row.RecordId));
        var deleted = DeletedRecords(db, workspaceId, listId).Where(row => ids.Contains(row.RecordId));

        var present = live.Select(row => row.RecordId).Union(deleted.Select(row => row.RecordId));
        var heads = await (from id in present
            join current in live on id equals current.RecordId into currentRows
            from current in currentRows.DefaultIfEmpty()
            join removal in deleted on id equals removal.RecordId into removedRows
            from removal in removedRows.DefaultIfEmpty()
            select new { Id = id, Current = current, Deleted = removal }).ToDictionaryAsync(row => row.Id, ct);
        foreach (var item in publications)
        {
            if (!heads.TryGetValue(item.Previous.Id, out var head)) throw InvalidPublication();
            var stored = head.Current;
            var removal = head.Deleted;
            if (item.Updated is { } updated)
            {
                if (removal is not null || stored is null || ToListRecord(stored, updated.Values) != updated ||
                    (item.UpdatedBytes is { } updatedBytes && StoredRecordBytes(stored.ValuesJson) != updatedBytes) ||
                    !JsonNode.DeepEquals(JsonNode.Parse(stored.ValuesJson), updated.Values))
                    throw InvalidPublication();
            }
            else if (stored is not null || removal is null || removal.Revision != item.Revision ||
                removal.Number != item.Previous.Number || removal.DeletedBy != item.Subject ||
                removal.DeletedUtc != item.Utc || removal.StoredBytes != 96L + Encoding.UTF8.GetByteCount(item.Subject))
            {
                throw InvalidPublication();
            }
        }

        // Join on both ID and revision to read only the newly archived versions.
        var revisions = live.Select(row => new { row.RecordId, row.Revision })
            .Concat(deleted.Select(row => new { row.RecordId, row.Revision }));
        var snapshots = await (from snapshot in db.RecordRevisions.AsNoTracking()
            join head in revisions on new { snapshot.RecordId, snapshot.Revision }
                equals new { head.RecordId, Revision = head.Revision - 1 }
            where snapshot.WorkspaceId == workspaceId && snapshot.ListId == listId
            select snapshot).ToDictionaryAsync(row => row.RecordId, ct);
        var listAudits = db.AuditEvents.AsNoTracking().Where(audit =>
            !audit.Security && audit.WorkspaceId == workspaceId && audit.ListId == listId);
        List<AuditEventRow> audits;
        if (publications[0].AuditId is not null)
        {
            var auditIds = publications.Select(item => item.AuditId!.Value).ToArray();
            audits = await listAudits.Where(audit => auditIds.Contains(audit.Id)).ToListAsync(ct);
        }
        else
        {
            audits = await (from audit in listAudits
                join head in revisions on new { audit.RecordId, audit.Revision }
                    equals new { RecordId = (Guid?)head.RecordId, Revision = (long?)head.Revision }
                select audit).ToListAsync(ct);
        }
        if (audits.Count != publications.Length || audits.Any(row => row.RecordId is null) ||
            audits.Select(row => row.RecordId).Distinct().Count() != publications.Length)
            throw InvalidPublication();
        var auditByRecord = audits.ToDictionary(row => row.RecordId!.Value);
        long lastAuditId = 0;
        foreach (var item in publications)
        {
            var previous = item.Previous;
            var archivedBytes = item.PreviousBytes + 128L + Encoding.UTF8.GetByteCount(previous.CreatedBy) +
                Encoding.UTF8.GetByteCount(previous.ModifiedBy);
            if (!snapshots.TryGetValue(previous.Id, out var snapshot) ||
                snapshot.Revision != previous.Revision || snapshot.SchemaVersion != previous.SchemaVersion ||
                snapshot.Number != previous.Number || snapshot.CreatedUtc != previous.CreatedUtc ||
                snapshot.ModifiedUtc != previous.ModifiedUtc || snapshot.CreatedBy != previous.CreatedBy ||
                snapshot.ModifiedBy != previous.ModifiedBy || snapshot.StoredBytes != archivedBytes ||
                !JsonNode.DeepEquals(JsonNode.Parse(snapshot.ValuesJson), previous.Values))
                throw InvalidPublication();

            var action = item.Updated is null ? "record.delete" : "record.update";
            if (!auditByRecord.TryGetValue(previous.Id, out var audit) || audit.Id <= lastAuditId ||
                item.AuditId is { } auditId && audit.Id != auditId ||
                audit.Revision != item.Revision || audit.Actor != item.Subject || audit.Utc != item.Utc ||
                audit.Action != action || audit.TargetSubject is not null ||
                audit.FieldIds is null || audit.FieldIds.Length != (item.PatchFields?.Count ?? 0) ||
                (item.PatchFields is not null && !item.PatchFields.SetEquals(audit.FieldIds)))
                throw InvalidPublication();
            lastAuditId = audit.Id;
        }
    }
}
