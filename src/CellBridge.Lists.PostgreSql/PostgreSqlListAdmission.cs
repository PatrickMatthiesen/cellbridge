namespace CellBridge.Lists.PostgreSql;

internal sealed partial class EfListEngine
{
    private const bool ContextAccessPrechecked = false;
    private int ListEnumerationLimit => _authorizationProvider is null ? int.MaxValue : _limits.MaxLists;
    private static ListException MissingContext() => Forbidden();
    private Task CheckContextAdmissionAsync(ListDbContext db, Guid workspaceId, Guid listId, string subject,
        ListAccess requiredAccess, OperationAuthorization? authorization, CancellationToken ct) => Task.CompletedTask;
    private static ListException MissingWorkspace(OperationAuthorization? authorization) => NotFound();

}
