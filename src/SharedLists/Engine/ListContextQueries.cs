using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Metadata;

#if CELLBRIDGE_SQLSERVER
namespace CellBridge.Lists.SqlServer;
#else
namespace CellBridge.Lists.PostgreSql;
#endif

internal sealed partial class EfListEngine
{
    // Each engine owns its delegates, so their first execution uses this engine's
    // consumer options, services and model. A consumer model-cache key may still
    // select another model on a later lease; use ordinary queries for that model.
    private IModel? _compiledContextModel;

    private bool CanUseCompiledContextQueries(ListDbContext db)
    {
        var model = db.Model;
        return ReferenceEquals(Interlocked.CompareExchange(ref _compiledContextModel, model, null) ?? model, model);
    }

    private readonly Func<ListDbContext, Guid, Guid, string, int, bool, CancellationToken, Task<ListDefinitionProjection?>> _compiledDefinitionContext =
        EF.CompileAsyncQuery((ListDbContext db, Guid workspaceId, Guid listId, string subject, int requiredAccess, bool hostAuthorized, CancellationToken ct) => (
            from workspace in db.Workspaces.AsNoTracking()
            from list in db.Lists.AsNoTracking().Where(row =>
                row.WorkspaceId == workspace.WorkspaceId && row.ListId == listId && row.ArchivedUtc == null)
            from schema in db.ListSchemas.AsNoTracking().Where(row =>
                row.WorkspaceId == list.WorkspaceId && row.ListId == list.ListId &&
                row.SchemaVersion == list.SchemaVersion)
            where workspace.WorkspaceId == workspaceId
            select new ListDefinitionProjection
            {
                SecurityAuditCount = workspace.SecurityAuditCount,
                IsMember = ContextAccessPrechecked || hostAuthorized || db.Memberships.Any(row =>
                    row.WorkspaceId == workspaceId && row.Subject == subject),
                Access = ContextAccessPrechecked || hostAuthorized
                    ? requiredAccess
                    : db.ListGrants.Where(row => row.WorkspaceId == workspaceId &&
                            row.ListId == listId && row.Subject == subject)
                        .Select(row => (int?)row.Access).SingleOrDefault() ?? 0,
                DefinitionJson = schema.Definition,
                LifecycleVersion = list.LifecycleVersion
            }
        ).SingleOrDefault());

    private readonly Func<ListDbContext, Guid, Guid, Guid, string, int, bool, CancellationToken, Task<CreateContextProjection?>> _compiledCreateContext =
        EF.CompileAsyncQuery((ListDbContext db, Guid workspaceId, Guid listId, Guid recordId, string subject, int requiredAccess, bool hostAuthorized, CancellationToken ct) => (
            from workspace in db.Workspaces.AsNoTracking()
            from list in db.Lists.AsNoTracking().Where(row =>
                row.WorkspaceId == workspace.WorkspaceId && row.ListId == listId && row.ArchivedUtc == null)
            from schema in db.ListSchemas.AsNoTracking().Where(row =>
                row.WorkspaceId == list.WorkspaceId && row.ListId == list.ListId &&
                row.SchemaVersion == list.SchemaVersion)
            from receipt in db.CreateReceipts.AsNoTracking().Where(row => recordId != Guid.Empty &&
                row.WorkspaceId == workspace.WorkspaceId && row.ListId == listId &&
                row.RecordId == recordId).DefaultIfEmpty()
            from receiptSchema in db.ListSchemas.AsNoTracking().Where(row => receipt != null &&
                row.WorkspaceId == workspace.WorkspaceId && row.ListId == listId &&
                row.SchemaVersion == receipt.SchemaVersion).DefaultIfEmpty()
            where workspace.WorkspaceId == workspaceId
            select new CreateContextProjection
            {
                SecurityAuditCount = workspace.SecurityAuditCount,
                IsMember = ContextAccessPrechecked || hostAuthorized || db.Memberships.Any(row =>
                    row.WorkspaceId == workspaceId && row.Subject == subject),
                Access = ContextAccessPrechecked || hostAuthorized
                    ? requiredAccess
                    : db.ListGrants.Where(row => row.WorkspaceId == workspaceId &&
                            row.ListId == listId && row.Subject == subject)
                        .Select(row => (int?)row.Access).SingleOrDefault() ?? 0,
                DefinitionJson = schema.Definition,
                Receipt = receipt,
                ReceiptLive = receipt != null && receipt.ExpiresUtc > ListDbContext.ClockTimestamp(),
                ReceiptDefinitionJson = receiptSchema == null ? null : receiptSchema.Definition
            }
        ).SingleOrDefault());

    private readonly Func<ListDbContext, Guid, Guid, Guid, string, int, bool, CancellationToken, Task<MutationContextProjection?>> _compiledMutationContext =
        EF.CompileAsyncQuery((ListDbContext db, Guid workspaceId, Guid listId, Guid recordId, string subject, int requiredAccess, bool hostAuthorized, CancellationToken ct) => (
            from workspace in db.Workspaces.AsNoTracking()
            from list in db.Lists.AsNoTracking().Where(row =>
                row.WorkspaceId == workspace.WorkspaceId && row.ListId == listId && row.ArchivedUtc == null)
            from schema in db.ListSchemas.AsNoTracking().Where(row =>
                row.WorkspaceId == list.WorkspaceId && row.ListId == list.ListId &&
                row.SchemaVersion == list.SchemaVersion)
            from record in db.Records.AsNoTracking().Where(row => recordId != Guid.Empty &&
                row.WorkspaceId == workspace.WorkspaceId && row.ListId == listId &&
                row.RecordId == recordId).DefaultIfEmpty()
            where workspace.WorkspaceId == workspaceId
            select new MutationContextProjection
            {
                SecurityAuditCount = workspace.SecurityAuditCount,
                IsMember = ContextAccessPrechecked || hostAuthorized || db.Memberships.Any(row =>
                    row.WorkspaceId == workspaceId && row.Subject == subject),
                Access = ContextAccessPrechecked || hostAuthorized
                    ? requiredAccess
                    : db.ListGrants.Where(row => row.WorkspaceId == workspaceId &&
                            row.ListId == listId && row.Subject == subject)
                        .Select(row => (int?)row.Access).SingleOrDefault() ?? 0,
                DefinitionJson = schema.Definition,
                Record = record
            }
        ).SingleOrDefault());
    private sealed class CreateStateProjection
    {
        public WorkspaceRow Workspace { get; init; } = null!;
        public ListCounterRow Counter { get; init; } = null!;
        public DateTimeOffset? FirstExpiry { get; init; }
        public DateTimeOffset Now { get; init; }
    }

    private readonly Func<ListDbContext, Guid, Guid, CancellationToken, Task<CreateStateProjection>> _compiledCreateState =
        EF.CompileAsyncQuery((ListDbContext db, Guid workspaceId, Guid listId, CancellationToken ct) => (
            from workspace in db.Workspaces
            join counter in db.ListCounters on workspace.WorkspaceId equals counter.WorkspaceId
            where workspace.WorkspaceId == workspaceId && counter.ListId == listId
            select new CreateStateProjection
            {
                Workspace = workspace,
                Counter = counter,
                FirstExpiry = db.CreateReceipts.Where(row => row.WorkspaceId == workspaceId)
                    .OrderBy(row => row.ExpiresUtc).Select(row => (DateTimeOffset?)row.ExpiresUtc).FirstOrDefault(),
                Now = ListDbContext.ClockTimestamp()
            }).Single());

}
