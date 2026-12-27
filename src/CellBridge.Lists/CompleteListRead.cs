using System.Runtime.CompilerServices;

[assembly: InternalsVisibleTo("CellBridge.Lists.AspNetCore")]

namespace CellBridge.Lists;

// Keep pagination and the version fence identical for summaries and full-view exports.
internal sealed class CompleteListRead(IListEngine engine, IListExportVersionProvider versions, ListActor actor,
    Guid workspaceId, Guid listId, string baseline, string changeMessage)
{
    internal const int MaxRows = 10_000;
    internal int RecordCount { get; private set; }

    internal static async Task<CompleteListRead> BeginAsync(IListEngine engine, ListActor actor, Guid workspaceId,
        Guid listId, string changeMessage, string unsupportedMessage, CancellationToken ct)
    {
        if (engine is not IListExportVersionProvider versions)
            throw new ListException(ListFailure.NotSupported, unsupportedMessage);
        var baseline = await versions.GetExportVersionAsync(actor, workspaceId, listId, ct);
        return new CompleteListRead(engine, versions, actor, workspaceId, listId, baseline, changeMessage);
    }

    internal async IAsyncEnumerable<ListRecord> ReadRecords(ListDefinition definition, ListQuery query,
        int maxPageSize, string rowLimitMessage, [EnumeratorCancellation] CancellationToken ct)
    {
        var ids = new HashSet<Guid>();
        var currentQuery = query with { Limit = Math.Min(500, maxPageSize) };
        while (true)
        {
            RecordPage page;
            try
            {
                page = await engine.QueryAsync(actor, workspaceId, listId, currentQuery, ct);
            }
            catch (ListException exception) when (exception.Failure == ListFailure.Validation)
            {
                if (currentQuery.AfterRecordId is not null) throw Conflict();
                await CheckVersionAsync(ct);
                throw;
            }

            if (definition.SchemaVersion != page.SchemaVersion ||
                (page.LifecycleVersion != 0 && definition.LifecycleVersion != page.LifecycleVersion))
                throw new ListException(ListFailure.Conflict, "The list schema or archive state changed.");

            foreach (var record in page.Records)
            {
                ct.ThrowIfCancellationRequested();
                if (!ids.Add(record.Id)) throw Conflict();
                if (++RecordCount > MaxRows) throw RowLimit();
                yield return record;
            }
            if (page.NextRecordId is not { } cursor) yield break;
            if (page.Records.Count == 0 || page.Records[^1].Id != cursor) throw Conflict();
            if (RecordCount == MaxRows) throw RowLimit();
            currentQuery = currentQuery with { AfterRecordId = cursor };
        }

        ListException RowLimit() => new(ListFailure.Limit, rowLimitMessage);
    }

    internal async Task CheckVersionAsync(CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (await versions.GetExportVersionAsync(actor, workspaceId, listId, ct) != baseline) throw Conflict();
    }

    private ListException Conflict() => new(ListFailure.Conflict, changeMessage);
}
