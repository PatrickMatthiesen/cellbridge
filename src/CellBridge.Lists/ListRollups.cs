namespace CellBridge.Lists;

/// <summary>Aggregates child records linked to the selected parent records by a declared Reference field.</summary>
public sealed record ListRollupRequest(long ChildSchemaVersion, long ParentSchemaVersion, Guid ReferenceFieldId,
    IReadOnlyList<Guid> ParentRecordIds, ListQuery Query, IReadOnlyList<ListSummaryMeasure> Measures);

public sealed record ListRollupParent(Guid ParentRecordId, ListSummaryBucket Summary);

public sealed record ListRollupResult(long ChildSchemaVersion, long ParentSchemaVersion, Guid ReferenceFieldId,
    Guid ParentListId, IReadOnlyList<ListSummaryColumn> Columns, IReadOnlyList<ListRollupParent> Parents);

/// <summary>Optional engine support for verifying a bounded selection of rollup parents in one batch.</summary>
public interface IListRollupParentReader
{
    /// <summary>
    /// Require current read access to an active parent list and every selected record at the given schema.
    /// An absent or inaccessible record fails the whole selection with NotFound.
    /// </summary>
    Task VerifyRollupParentsAsync(ListActor actor, Guid workspaceId, Guid listId, long schemaVersion,
        IReadOnlyList<Guid> recordIds, CancellationToken ct = default);
}

public static class ListRollups
{
    public const int MaxParents = 100;
    public const int MaxChildRecords = CompleteListRead.MaxRows;
    public const int MaxMeasures = ListSummaries.MaxMeasures;
    internal const string ParentLimit = "The rollup exceeds the 100 parent record limit.";
    internal const string RowLimit = "The rollup exceeds the 10,000 child query record limit.";
    internal const string MeasureLimit = "The rollup exceeds the 16 measure limit.";
    internal const string Changed = "A list changed while the rollup was being generated.";
    private const string Unsupported = "The engine does not support consistent list rollups.";

    /// <summary>
    /// Reads the complete child query and returns one bucket per verified parent, in request order.
    /// Pass the limits configured for the engine when they differ from the defaults.
    /// </summary>
    public static async Task<ListRollupResult> RollupAsync(this IListEngine engine, ListActor actor,
        Guid workspaceId, Guid childListId, ListRollupRequest request, ListLimits? limits = null,
        CancellationToken ct = default)
    {
        ArgumentNullException.ThrowIfNull(request);
        limits ??= new ListLimits();
        if (request.ChildSchemaVersion <= 0 || request.ParentSchemaVersion <= 0 ||
            request.ReferenceFieldId == Guid.Empty || request.Query is null || request.Measures is null ||
            request.ParentRecordIds is not { Count: > 0 })
            throw Validation("Both schema versions, a reference field, parent IDs, a query, and measures are required.");
        if (request.Query.AfterRecordId is not null)
            throw Validation("A rollup cannot start from a record cursor.");
        if (request.ParentRecordIds.Count > MaxParents) throw new ListException(ListFailure.Limit, ParentLimit);
        if (request.Measures.Count > MaxMeasures) throw new ListException(ListFailure.Limit, MeasureLimit);

        var parentIds = request.ParentRecordIds.ToArray();
        if (parentIds.Contains(Guid.Empty) || parentIds.Distinct().Count() != parentIds.Length)
            throw Validation("Parent record IDs must be unique and nonempty.");
        if (engine is not IListRollupParentReader parents)
            throw new ListException(ListFailure.NotSupported, Unsupported);

        try
        {
            var childRead = await CompleteListRead.BeginAsync(engine, actor, workspaceId, childListId,
                Changed, Unsupported, ct);
            var child = await engine.GetListAsync(actor, workspaceId, childListId, ct);
            if (child.SchemaVersion != request.ChildSchemaVersion)
                throw new ListException(ListFailure.Conflict, "The list schema changed.");
            var fields = child.Fields.ToDictionary(field => field.Id);
            if (!fields.TryGetValue(request.ReferenceFieldId, out var reference) ||
                reference.Type != ListFieldType.Reference || reference.ReferenceListId is not { } parentListId)
                throw Validation("A child Reference field is required.");
            var parentRead = parentListId == childListId ? childRead :
                await CompleteListRead.BeginAsync(engine, actor, workspaceId, parentListId, Changed, Unsupported, ct);
            await parents.VerifyRollupParentsAsync(actor, workspaceId, parentListId, request.ParentSchemaVersion,
                parentIds, ct);

            ListSummaries.ValidateCompleteQuery(child, request.Query, limits);
            var measures = ListSummaries.PrepareMeasures(request.Measures, fields);
            var buckets = parentIds.ToDictionary(id => id, _ => new ListSummaries.Bucket(measures.Length));
            var referenceKey = reference.Id.ToString("D");
            await foreach (var row in childRead.ReadRecords(child, request.Query, limits.MaxPageSize, RowLimit, ct))
            {
                if (row.WorkspaceId != workspaceId || row.ListId != childListId)
                    throw new ListException(ListFailure.Unavailable, "A query record is outside the rollup scope.");
                if (row.Values[referenceKey] is not { } value) continue;
                if (ListValidation.Scalar(reference, value) is not string text || !Guid.TryParse(text, out var parentId))
                    throw new ListException(ListFailure.Unavailable, "A rollup reference is invalid.");
                if (buckets.TryGetValue(parentId, out var bucket)) bucket.Add(row, measures);
            }

            var result = new ListRollupResult(child.SchemaVersion, request.ParentSchemaVersion, reference.Id, parentListId,
                ListSummaries.Columns(measures), parentIds.Select(id => new ListRollupParent(id, buckets[id].Result(measures))).ToArray());
            await childRead.CheckVersionAsync(ct);
            if (parentRead != childRead) await parentRead.CheckVersionAsync(ct);
            ct.ThrowIfCancellationRequested();
            return result;
        }
        catch (ListException exception) when (exception.Failure is ListFailure.NotFound or ListFailure.Forbidden)
        {
            throw new ListException(ListFailure.NotFound, "The rollup scope is unavailable.");
        }
    }

    private static ListException Validation(string message) => new(ListFailure.Validation, message);
}
