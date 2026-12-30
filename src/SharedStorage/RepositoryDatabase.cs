using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;
using System.Data;

namespace CellBridge.Storage.Shared;

internal interface IRepositoryDatabase<TContext> : IContentQueries<TContext> where TContext : DbContext
{
    TContext CreateContext();
    IsolationLevel ReadIsolation { get; }
    Task ConfigureAsync(TContext db, CancellationToken ct);
    Task CheckHealthAsync(TContext db, CancellationToken ct);
    Task GuardAsync(TContext db, Guid id, CancellationToken ct);
    IQueryable<RepositoryHeadRow> GuardedHead(TContext db, Guid id);
    Task RecoveryGuardAsync(TContext db, CancellationToken ct);
    Task<RepositoryHeadRow[]> ReadCatalogAsync(TContext db, DocumentCatalogKey? after, int offset, int limit, CancellationToken ct);
    IAsyncEnumerable<string> ReadSelectedPartitionElementsAsync(TContext db, IndexedGraphScope scope, long sequence,
        RepositoryPartitionElementSelector[] selectors);
    Task<RepositoryControlRow[]> ReadControlRowsAsync(TContext db, Guid id, long lifecycle, bool includePartitions, bool includeClock, CancellationToken ct);
    IQueryable<DateTime> Clock(TContext db);
    async Task<DateTime> ClockAsync(TContext db, CancellationToken ct) =>
        DateTime.SpecifyKind(await Clock(db).SingleAsync(ct), DateTimeKind.Utc);
    Task<RepositoryPollRow?> ReadIdlePollAsync(TContext db, Guid id, CancellationToken ct) =>
        RepositoryPollRow.Query(db, id).SingleOrDefaultAsync(ct);
    IQueryable<RepositoryCollaborationPageRow> CollaborationPagesAfter(TContext db, Guid id, long version) =>
        db.Set<RepositoryCollaborationPageRow>().Where(row => row.ResourceId == id && row.Version > version);
    bool IsDatabaseException(Exception error);
    bool IsUniqueViolation(Exception error);
}

internal sealed class RepositoryPollRow
{
    internal required RepositoryHeadRow Head { get; init; }
    internal RepositoryCollaborationRow? Room { get; init; }
    internal RepositoryPartitionRow? File { get; init; }

    internal static IQueryable<RepositoryPollRow> Query(DbContext db, Guid id) =>
        from head in db.Set<RepositoryHeadRow>().AsNoTracking()
        where head.ResourceId == id
        join room in db.Set<RepositoryCollaborationRow>() on head.ResourceId equals room.ResourceId into rooms
        from room in rooms.DefaultIfEmpty()
        join file in db.Set<RepositoryPartitionRow>().Where(p => p.Partition == 0)
            on new { head.ResourceId, head.Lifecycle } equals new { file.ResourceId, file.Lifecycle } into files
        from file in files.DefaultIfEmpty()
        select new RepositoryPollRow { Head = head, Room = room, File = file };
}

internal static class RepositoryPartitionElements
{
    internal static IQueryable<RepositoryElementRow> InScope(DbContext db, IndexedGraphScope scope) =>
        db.Set<RepositoryElementRow>().AsNoTracking().Where(row => row.ResourceId == scope.ResourceId &&
            row.Lifecycle == scope.LifecycleGeneration && row.Partition == scope.TargetPartition);

    internal static IQueryable<RepositoryElementRow> VisibleAt(DbContext db, IQueryable<RepositoryElementRow> elements, long sequence) =>
        from element in elements
        join membership in db.Set<RepositoryVisibilityRow>().AsNoTracking()
        on new { element.ResourceId, element.Lifecycle, element.Partition, element.ElementKey }
        equals new { membership.ResourceId, membership.Lifecycle, membership.Partition, membership.ElementKey }
        where membership.StartSequence <= sequence && (membership.EndSequence == null || membership.EndSequence > sequence)
        select element;
}

internal sealed class RepositoryPartitionElementSelector
{
    public string? ElementKey { get; set; }
    public Guid? Namespace { get; set; }
    public decimal? First { get; set; }
    public decimal? Last { get; set; }
    // Explicit IDs use negative ordinals and precede the ranges.
    public int Ordinal { get; set; }
}

// Providers that can return the normalized head and control records from one
// statement implement this optional interface. Other providers keep the
// existing two-query repository path.
internal interface IRepositoryControlSnapshotDatabase<TContext> where TContext : DbContext
{
    Task<RepositoryControlSnapshot?> ReadControlSnapshotAsync(TContext db, Guid id, CancellationToken ct);
}

internal sealed record RepositoryControlSnapshot(RepositoryHeadRow Head, RepositoryControlRow[] Rows);

// Provider query projection for a coherent control snapshot.
internal sealed class RepositoryControlSnapshotRow
{
    public required string HeadJson { get; set; }
    public required string RowsJson { get; set; }
}

// Tagged rows keep the result linear in editors and partitions, without joins.
internal sealed class RepositoryControlRow
{
    public int Kind { get; set; }
    public string? Json { get; set; }
    public byte[]? EncodedJson { get; set; }
    public Guid? ClientId { get; set; }
    public int? Partition { get; set; }
    public long? Sequence { get; set; }
    public DateTime? UtcNow { get; set; }
}
