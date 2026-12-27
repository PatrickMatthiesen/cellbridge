using System.Text;
using System.Text.Json.Nodes;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Storage;

#if CELLBRIDGE_SQLSERVER
namespace CellBridge.Lists.SqlServer;
#else
namespace CellBridge.Lists.PostgreSql;
#endif

internal sealed partial class EfListEngine : IListRecordHistory
{
    private const int HistoryWindow = 20;

    public Task<RecordHistoryPage> GetRecordHistoryAsync(ListActor actor, Guid workspaceId, Guid listId,
        Guid recordId, long? beforeRevision = null, int? limit = null, CancellationToken ct = default)
    {
        var pageSize = HistoryPageSize(limit, beforeRevision);
        return ReadAsync(actor, workspaceId, async (db, connection, transaction, member, authorization) =>
        {
            await RequireAccessAsync(db, workspaceId, listId, actor.Subject, ListAccess.Read, ct, authorization);
            await _locks.ListSharedAsync(db, workspaceId, listId, ct);
            var live = LiveRecord(db, workspaceId, listId, recordId).Select(row => new HistoryEntry
            {
                Kind = HistoryKind.Live, Revision = row.Revision, SchemaVersion = row.SchemaVersion,
                ModifiedUtc = row.ModifiedUtc, ModifiedBy = row.ModifiedBy
            });
            var deleted = DeletedRecords(db, workspaceId, listId).Where(row => row.RecordId == recordId)
                .Select(row => new HistoryEntry
                {
                    Kind = HistoryKind.Deleted, Revision = row.Revision, SchemaVersion = 0,
                    ModifiedUtc = row.DeletedUtc, ModifiedBy = row.DeletedBy
                });
            var previous = ArchivedRevisions(db, workspaceId, listId, recordId);
            if (beforeRevision is { } before) previous = previous.Where(row => row.Revision < before);
            // Read the head and archived entries in one statement so a concurrent
            // mutation cannot appear in only one part of the result.
            var rows = await live.Concat(deleted).Concat(previous.OrderByDescending(row => row.Revision)
                .Take(pageSize + 1).Select(row => new HistoryEntry
                {
                    Kind = HistoryKind.Archived, Revision = row.Revision, SchemaVersion = row.SchemaVersion,
                    ModifiedUtc = row.ModifiedUtc, ModifiedBy = row.ModifiedBy
                })).ToListAsync(ct);
            var head = rows.SingleOrDefault(row => row.Kind != HistoryKind.Archived) ?? throw NotFound();
            var page = rows.Where(row => row.Kind != HistoryKind.Deleted &&
                    (beforeRevision is null || row.Revision < beforeRevision.Value))
                .OrderByDescending(row => row.Revision).Take(pageSize + 1).ToArray();
            var next = page.Length > pageSize ? page[pageSize - 1].Revision : (long?)null;
            return new RecordHistoryPage(head.Revision, head.Kind == HistoryKind.Deleted, page.Take(pageSize)
                .Select(row => new RecordRevision(row.Revision, row.SchemaVersion, row.ModifiedUtc, row.ModifiedBy))
                .ToArray(), next);
        }, [(listId, ListAuthorizationAction.Read)], ct);
    }

    public Task<ListRecord> GetRecordRevisionAsync(ListActor actor, Guid workspaceId, Guid listId,
        Guid recordId, long revision, CancellationToken ct = default)
    {
        if (revision < 1) throw Validation("A positive record revision is required.");
        return ReadAsync(actor, workspaceId, async (db, connection, transaction, member, authorization) =>
        {
            await RequireAccessAsync(db, workspaceId, listId, actor.Subject, ListAccess.Read, ct, authorization);
            await _locks.ListSharedAsync(db, workspaceId, listId, ct);
            var live = await LiveRecord(db, workspaceId, listId, recordId)
                .SingleOrDefaultAsync(row => row.Revision == revision, ct);
            if (live is not null) return ToListRecord(live);
            var snapshot = await ArchivedRevisions(db, workspaceId, listId, recordId)
                .SingleOrDefaultAsync(row => row.Revision == revision, ct) ?? throw NotFound();
            return new ListRecord(snapshot.RecordId, snapshot.WorkspaceId, snapshot.ListId, snapshot.SchemaVersion,
                snapshot.Revision, snapshot.Number, ListJson.Object(snapshot.ValuesJson), snapshot.CreatedUtc,
                snapshot.ModifiedUtc, snapshot.CreatedBy, snapshot.ModifiedBy);
        }, [(listId, ListAuthorizationAction.Read)], ct);
    }

    public Task<DeletedRecordPage> GetDeletedRecordsAsync(ListActor actor, Guid workspaceId, Guid listId,
        long? afterNumber = null, int? limit = null, CancellationToken ct = default)
    {
        var pageSize = HistoryPageSize(limit, afterNumber);
        return ReadAsync(actor, workspaceId, async (db, connection, transaction, member, authorization) =>
        {
            await RequireAccessAsync(db, workspaceId, listId, actor.Subject, ListAccess.Read, ct, authorization);
            if (!await db.Lists.AnyAsync(row => row.WorkspaceId == workspaceId && row.ListId == listId, ct))
                throw NotFound();
            var rows = DeletedRecords(db, workspaceId, listId);
            if (afterNumber is { } after) rows = rows.Where(row => row.Number > after);
            var records = await rows.OrderBy(row => row.Number).Take(pageSize + 1)
                .Select(row => new DeletedListRecord(row.RecordId, row.Number, row.Revision, row.DeletedUtc, row.DeletedBy))
                .ToListAsync(ct);
            long? next = records.Count > pageSize ? records[pageSize - 1].Number : null;
            if (next is not null) records.RemoveAt(pageSize);
            return new DeletedRecordPage(records, next);
        }, [(listId, ListAuthorizationAction.Read)], ct);
    }

    public async Task<ListRecord> RestoreRecordAsync(ListActor actor, Guid workspaceId, Guid listId, Guid recordId,
        RestoreRecordRequest request, CancellationToken ct = default)
    {
        ValidateActor(actor);
        ArgumentNullException.ThrowIfNull(request);
        if (request.Revision < 1 || request.ExpectedRevision < 1 || request.SchemaVersion < 1 || recordId == Guid.Empty)
            throw Validation("A record ID, source revision, expected revision and schema version are required.");

        const ListAccess required = ListAccess.Read | ListAccess.Write;
        var authorization = await AuthorizeOperationAsync(actor, workspaceId,
            [(listId, ListAuthorizationAction.Read), (listId, ListAuthorizationAction.Write)], ct);
        if (authorization is not null)
        {
            var targets = await InTransactionAsync(workspaceId, false, authorization, async (db, connection, transaction) =>
            {
                await AuthorizeMemberAsync(db, workspaceId, actor.Subject, ct, authorization);
                await RequireAccessAsync(db, workspaceId, listId, actor.Subject, required, ct, authorization);
                var definition = await GetDefinitionAsync(db, connection, transaction, workspaceId, listId, false, ct);
                var current = await LiveRecord(db, workspaceId, listId, recordId).SingleOrDefaultAsync(ct);
                var json = await FindRestoreValuesAsync(db, workspaceId, listId, recordId, request.Revision, current, ct);
                if (json is null) return [];
                var values = ListJson.Object(json);
                return definition.Fields.Where(field => field.Type == ListFieldType.Reference &&
                        values[field.Id.ToString("D")] is not null)
                    .Select(field => ((Guid?)field.ReferenceListId, ListAuthorizationAction.Read)).Distinct().ToArray();
            }, ct);
            authorization = await AuthorizeAdditionalAsync(actor, authorization, targets, ct);
        }

        return await InTransactionAsync(workspaceId, false, authorization, async (db, connection, transaction) =>
        {
            await AuthorizeMemberAsync(db, workspaceId, actor.Subject, ct, authorization);
            await RequireAccessAsync(db, workspaceId, listId, actor.Subject, required, ct, authorization);
            // A deleted record has no current row to lock. The schema lock also
            // coordinates restore with creates, updates and deletes on both providers.
            var definition = await GetDefinitionAsync(db, connection, transaction, workspaceId, listId, true, ct);
            if (request.SchemaVersion != definition.SchemaVersion) throw Conflict("The current schema version is required.");
            var current = await LiveRecord(db, workspaceId, listId, recordId).SingleOrDefaultAsync(ct);
            var deleted = current is null ? await DeletedRecords(db, workspaceId, listId)
                .SingleOrDefaultAsync(row => row.RecordId == recordId, ct) ?? throw NotFound() : null;
            if ((current?.Revision ?? deleted!.Revision) != request.ExpectedRevision)
                throw Conflict("The record revision changed.");

            var json = await FindRestoreValuesAsync(db, workspaceId, listId, recordId, request.Revision, current, ct)
                ?? throw NotFound();
            var values = ListJson.Object(json);
            ListValidation.ValidateValues(definition, values, _limits);
            var references = ReferenceAssignments(definition, values);
            if (references.Count != 0)
                await ValidateReferenceAssignmentsAsync(db, connection, transaction, workspaceId, actor.Subject, references,
                    ct, authorization, deleted is null ? null : (listId, recordId));
            values = ListJson.NormalizeOwnedRecordValues(values);
            try
            {
                ListRecord restored;
                if (current is not null)
                {
                    var previous = ToListRecord(current);
                    var referenceFields = definition.Fields.Where(field => field.Type == ListFieldType.Reference)
                        .Select(field => field.Id).ToHashSet();
                    restored = await PersistUpdateAsync(db, connection, transaction, workspaceId, listId, previous,
                        current, definition.SchemaVersion, values.ToJsonString(), values, actor.Subject,
                        ChangedFields(previous.Values, values).Order().ToArray(), "record.restore", referenceFields,
                        references, StoredRecordBytes(current.ValuesJson), definition, authorization, ct);
                }
                else
                {
                    restored = await RecoverDeletedRecordAsync(db, definition, deleted!, values, references,
                        actor.Subject, authorization, ct);
                }
                if (!JsonNode.DeepEquals(restored.Values, values)) throw InvalidPublication();
                return restored;
            }
            catch (Exception ex) when (IsReferenceViolation(ex))
            {
                throw Validation("The reference target does not exist.");
            }
        }, ct, mutation: true);
    }

    private async Task<ListRecord> RecoverDeletedRecordAsync(ListDbContext db, ListDefinition definition,
        DeletedRecordRow deleted, JsonObject values, IReadOnlyList<ReferenceAssignment> references,
        string actor, OperationAuthorization? authorization, CancellationToken ct)
    {
        var latest = await ArchivedRevisions(db, deleted.WorkspaceId, deleted.ListId, deleted.RecordId)
            .Where(row => row.Revision == deleted.Revision - 1)
            .Select(row => new { row.CreatedUtc, row.CreatedBy }).SingleOrDefaultAsync(ct)
            ?? throw InvalidPublication();
        var json = values.ToJsonString();
        var valueBytes = await CanonicalJsonBytesAsync(db, json, ct);
        if (valueBytes > _limits.MaxRecordBytes)
            throw Limit("The normalized record exceeds the configured byte limit.");

        var revision = checked(deleted.Revision + 1);
        var auditFields = values.Select(pair => Guid.Parse(pair.Key)).Order().ToArray();
        var state = await _locks.LockedQuota(db, deleted.WorkspaceId)
            .Select(row => new { Workspace = row, Now = ListDbContext.ClockTimestamp() })
            .SingleOrDefaultAsync(ct) ?? throw NotFound();
        var workspace = state.Workspace;
        RequireAuditCapacity(workspace);
        var pruned = await PruneRecordHistoryAsync(db, deleted.WorkspaceId, deleted.ListId, deleted.RecordId, revision, ct);
        var storageDelta = checked(valueBytes + AuditStorageBytes(actor, "record.restore", auditFields.Length) -
            deleted.StoredBytes - pruned);
        if (_limits.MaxWorkspaceBytes is { } maximum && workspace.StoredBytes + storageDelta > maximum)
            await PruneExpiredReceiptsAsync(db, workspace, state.Now, storageDelta, ct);
        workspace.StoredBytes = checked(workspace.StoredBytes + storageDelta);
        workspace.AuditCount = checked(workspace.AuditCount + 1);
        CheckPreparedPublication(workspace);

        var record = new RecordRow { WorkspaceId = deleted.WorkspaceId, ListId = deleted.ListId, RecordId = deleted.RecordId,
            SchemaVersion = definition.SchemaVersion, Revision = revision, Number = deleted.Number, ValuesJson = json,
            CreatedUtc = latest.CreatedUtc, CreatedBy = latest.CreatedBy, ModifiedUtc = state.Now, ModifiedBy = actor };
        var expected = ToListRecord(record, (JsonObject)values.DeepClone());
        db.Records.Add(record);
        db.DeletedRecords.Remove(deleted);
        db.RecordReferences.AddRange(references.Select(reference => new RecordReferenceRow {
            WorkspaceId = record.WorkspaceId, SourceListId = record.ListId, SourceRecordId = record.RecordId,
            FieldId = reference.FieldId, TargetListId = reference.TargetListId, TargetRecordId = reference.TargetRecordId }));
        var audit = new AuditEventRow { WorkspaceId = record.WorkspaceId, Utc = state.Now, Actor = actor,
            Action = "record.restore", ListId = record.ListId, RecordId = record.RecordId, Revision = revision,
            FieldIds = auditFields };
        StagePublicationAudit(db, audit);
        await SaveRequiredAsync(db, ct);
        await ValidatePublishedRecordAsync(db, db.Database.GetDbConnection(),
            db.Database.CurrentTransaction!.GetDbTransaction(), definition, record, expected, null, null, workspace, audit,
            valueBytes, null, references.Select(reference => reference.FieldId).ToHashSet(), authorization, ct);
        return ToListRecord(record);
    }

    private static async Task<string?> FindRestoreValuesAsync(ListDbContext db, Guid workspaceId, Guid listId,
        Guid recordId, long revision, RecordRow? current, CancellationToken ct)
    {
        if (current?.Revision == revision) return current.ValuesJson;
        return await ArchivedRevisions(db, workspaceId, listId, recordId)
            .Where(row => row.Revision == revision).Select(row => row.ValuesJson).SingleOrDefaultAsync(ct);
    }

    private async Task<long> ArchiveRecordAsync(ListDbContext db, RecordRow record, long valueBytes,
        long nextRevision, CancellationToken ct)
    {
        var pruned = await PruneRecordHistoryAsync(db, record.WorkspaceId, record.ListId, record.RecordId, nextRevision, ct);
        var storedBytes = checked(valueBytes + 128L + Encoding.UTF8.GetByteCount(record.CreatedBy) +
            Encoding.UTF8.GetByteCount(record.ModifiedBy));
        db.RecordRevisions.Add(new RecordRevisionRow { WorkspaceId = record.WorkspaceId, ListId = record.ListId,
            RecordId = record.RecordId, Revision = record.Revision, SchemaVersion = record.SchemaVersion,
            Number = record.Number, ValuesJson = record.ValuesJson, CreatedUtc = record.CreatedUtc,
            ModifiedUtc = record.ModifiedUtc, CreatedBy = record.CreatedBy, ModifiedBy = record.ModifiedBy,
            StoredBytes = storedBytes });
        return checked(storedBytes - pruned);
    }

    private static async Task<long> PruneRecordHistoryAsync(ListDbContext db, Guid workspaceId, Guid listId,
        Guid recordId, long nextRevision, CancellationToken ct)
    {
        var cutoff = nextRevision - HistoryWindow;
        if (cutoff <= 1) return 0;
        var expired = await ArchivedRevisions(db, workspaceId, listId, recordId)
            .Where(row => row.Revision < cutoff).Select(row => new { row.Revision, row.StoredBytes }).ToListAsync(ct);
        db.RecordRevisions.RemoveRange(expired.Select(row => new RecordRevisionRow {
            WorkspaceId = workspaceId, ListId = listId, RecordId = recordId, Revision = row.Revision }));
        return expired.Sum(row => row.StoredBytes);
    }

    private int HistoryPageSize(int? limit, long? cursor)
    {
        var maximum = Math.Min(100, _limits.MaxPageSize);
        if (limit < 1 || limit > maximum || cursor < 1) throw Validation("Invalid record history page.");
        return limit ?? Math.Min(HistoryWindow, maximum);
    }

    private static IQueryable<RecordRow> LiveRecord(ListDbContext db, Guid workspaceId, Guid listId, Guid recordId) =>
        db.Records.AsNoTracking().Where(row => row.WorkspaceId == workspaceId && row.ListId == listId && row.RecordId == recordId);

    private static IQueryable<RecordRevisionRow> ArchivedRevisions(ListDbContext db, Guid workspaceId, Guid listId, Guid recordId) =>
        db.RecordRevisions.AsNoTracking().Where(row => row.WorkspaceId == workspaceId && row.ListId == listId && row.RecordId == recordId);

    private static IQueryable<DeletedRecordRow> DeletedRecords(ListDbContext db, Guid workspaceId, Guid listId) =>
        db.DeletedRecords.AsNoTracking().Where(row => row.WorkspaceId == workspaceId && row.ListId == listId);

    private enum HistoryKind { Archived, Live, Deleted }

    private sealed class HistoryEntry
    {
        public HistoryKind Kind { get; init; }
        public long Revision { get; init; }
        public long SchemaVersion { get; init; }
        public DateTimeOffset ModifiedUtc { get; init; }
        public string ModifiedBy { get; init; } = null!;
    }
}
