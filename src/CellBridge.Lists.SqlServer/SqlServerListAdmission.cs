using Microsoft.EntityFrameworkCore;

namespace CellBridge.Lists.SqlServer;

internal sealed partial class EfListEngine
{
    private const bool ContextAccessPrechecked = true;
    private int ListEnumerationLimit => _limits.MaxLists;
    private static ListException MissingContext() => NotFound();
    private async Task CheckContextAdmissionAsync(ListDbContext db, Guid workspaceId, Guid listId, string subject,
        ListAccess requiredAccess, OperationAuthorization? authorization, CancellationToken ct)
    {
        // A denied create must never read a receipt. The workspace lock protects
        // this decision through the context query and commit.
        if (authorization is not null)
        {
            await AuthorizeMemberAsync(db, workspaceId, subject, ct, authorization);
            return;
        }
        var grants = GrantsFor(db, subject);
        var admission = await (from member in MembershipsFor(db, subject)
            join workspace in db.Workspaces on member.WorkspaceId equals workspace.WorkspaceId
            where member.WorkspaceId == workspaceId && workspace.AuthorizationMode == "builtin"
            select new
            {
                workspace.SecurityAuditCount,
                Access = grants.Where(row => row.WorkspaceId == workspaceId && row.ListId == listId)
                    .Select(row => (int?)row.Access).SingleOrDefault() ?? 0
            }).SingleOrDefaultAsync(ct) ?? throw Forbidden();
        RequireProjectionAccess(admission.SecurityAuditCount, true, admission.Access, requiredAccess);
    }
    private static ListException MissingWorkspace(OperationAuthorization? authorization) => authorization is null ? Forbidden() : NotFound();

}
