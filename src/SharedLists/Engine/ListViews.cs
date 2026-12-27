using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Serialization;
using Microsoft.EntityFrameworkCore;

#if CELLBRIDGE_SQLSERVER
namespace CellBridge.Lists.SqlServer;
#else
namespace CellBridge.Lists.PostgreSql;
#endif

internal sealed partial class EfListEngine
{
    public Task<IReadOnlyList<SavedListView>> GetViewsAsync(ListActor actor, Guid workspaceId,
        Guid listId, CancellationToken ct = default) => ReadAsync<IReadOnlyList<SavedListView>>(actor, workspaceId,
        async (db, _, _, _, authorization) =>
        {
            await RequireAccessAsync(db, workspaceId, listId, actor.Subject, ListAccess.Read, ct, authorization);
            var ownerKey = ViewOwnerKey(actor);
            var definitions = await db.SavedViews.AsNoTracking()
                .Where(row => row.WorkspaceId == workspaceId && row.ListId == listId)
                .Select(row => row.Definition).ToListAsync(ct);
            return definitions.Select(ListJson.Deserialize<StoredListView>)
                .Where(view => view.Scope == ListViewScope.Shared && view.OwnerKey is null ||
                    view.Scope == ListViewScope.Personal && view.OwnerKey == ownerKey)
                .OrderBy(view => view.Id).ThenBy(view => view.Scope).Select(view => view.ToView()).ToArray();
        }, [(listId, ListAuthorizationAction.Read)], ct);

    public async Task<SavedListView> SaveViewAsync(ListActor actor, Guid workspaceId, Guid listId,
        SaveViewRequest request, CancellationToken ct = default)
    {
        ValidateActor(actor);
        ArgumentNullException.ThrowIfNull(request);
        if (request.VisibleFields is null) throw Validation("Visible fields are required.");
        if (request.ExpectedVersion < 0) throw Validation("Expected view version must be zero or positive.");
        request = request with
        {
            VisibleFields = request.VisibleFields.ToArray(),
            Presentation = SnapshotPresentation(request.Presentation)
        };
        var (access, action) = ViewAccess(request.Scope);
        var ownerKey = request.Scope == ListViewScope.Personal ? ViewOwnerKey(actor) : null;
        var storageId = ViewStorageId(request.Id, ownerKey);
        var authorization = await AuthorizeOperationAsync(actor, workspaceId, [(listId, action)], ct);
        return await InTransactionAsync(workspaceId, false, authorization, async (db, connection, transaction) =>
        {
            await AuthorizeMemberAsync(db, workspaceId, actor.Subject, ct, authorization);
            await RequireAccessAsync(db, workspaceId, listId, actor.Subject, access, ct, authorization);
            var definition = await GetDefinitionAsync(db, connection, transaction, workspaceId, listId, true, ct);
            var view = new StoredListView(request.Id, listId, request.Name, request.Query, request.VisibleFields,
                Scope: request.Scope, Presentation: request.Presentation, OwnerKey: ownerKey);
            ValidateView(definition, view);
            var existing = await db.SavedViews.SingleOrDefaultAsync(row => row.WorkspaceId == workspaceId &&
                row.ListId == listId && row.ViewId == storageId, ct);
            if (existing is not null)
            {
                var previous = ListJson.Deserialize<StoredListView>(existing.Definition);
                RequireViewIdentity(previous, listId, request.Id, request.Scope, ownerKey);
                RequireViewVersion(previous, request.ExpectedVersion);
                if (previous.Version == long.MaxValue) throw Limit("The saved view has no remaining versions.");
                view = view with { Version = previous.Version + 1 };
            }
            else if (request.ExpectedVersion != 0) throw NotFound();

            await _locks.QuotaAsync(db, workspaceId, ct);
            if (existing is null && await db.SavedViews.LongCountAsync(row => row.WorkspaceId == workspaceId &&
                    row.ListId == listId, ct) >= _limits.MaxViewsPerList)
                throw Limit("The saved view limit has been reached.");

            view = view with { Query = ListJson.NormalizeQuery(view.Query) };
            if (view.Presentation?.FormattingRules is { Count: > 0 } rules)
                view = view with { Presentation = view.Presentation with
                {
                    FormattingRules = rules.Select(rule => rule with { Condition = ListJson.NormalizeFilter(rule.Condition) }).ToArray()
                } };
            var previousBytes = existing is null ? -64 : await CanonicalJsonBytesAsync(db, existing.Definition, ct);
            var row = existing ?? new SavedViewRow { WorkspaceId = workspaceId, ListId = listId, ViewId = storageId };
            row.Definition = ListJson.Serialize(view);
            if (existing is null) db.SavedViews.Add(row);
            await SaveRequiredAsync(db, ct);
            await ReloadPublicationAsync(db, ct, row);
            var persisted = ListJson.Deserialize<StoredListView>(row.Definition);
            ValidateView(definition, persisted);
            if (persisted.Id != view.Id || persisted.ListId != listId || persisted.Version != view.Version ||
                persisted.Scope != view.Scope || persisted.OwnerKey != ownerKey) throw InvalidPublication();
            await ReserveStorageAsync(db, workspaceId,
                await CanonicalJsonBytesAsync(db, row.Definition, ct) - previousBytes, ct);
            var publishedJson = row.Definition;
            await AuditAsync(db, connection, transaction, workspaceId, actor.Subject, "view.save", listId, null, null,
                request.Scope == ListViewScope.Shared ? persisted.VisibleFields : [], false, ct);
            await ReloadPublicationAsync(db, ct, row);
            if (row.Definition != publishedJson) throw InvalidPublication();
            return persisted.ToView();
        }, ct, mutation: true);
    }

    public async Task DeleteViewAsync(ListActor actor, Guid workspaceId, Guid listId, Guid viewId,
        long expectedVersion, ListViewScope scope = ListViewScope.Shared, CancellationToken ct = default)
    {
        ValidateActor(actor);
        if (viewId == Guid.Empty || expectedVersion < 1) throw Validation("A view ID and positive expected version are required.");
        var (access, action) = ViewAccess(scope);
        var ownerKey = scope == ListViewScope.Personal ? ViewOwnerKey(actor) : null;
        var storageId = ViewStorageId(viewId, ownerKey);
        var authorization = await AuthorizeOperationAsync(actor, workspaceId, [(listId, action)], ct);
        await InTransactionAsync(workspaceId, false, authorization, async (db, connection, transaction) =>
        {
            await AuthorizeMemberAsync(db, workspaceId, actor.Subject, ct, authorization);
            await RequireAccessAsync(db, workspaceId, listId, actor.Subject, access, ct, authorization);
            await _locks.ListExclusiveAsync(db, workspaceId, listId, ct);
            var matching = db.SavedViews.Where(row => row.WorkspaceId == workspaceId &&
                row.ListId == listId && row.ViewId == storageId);
            var json = await matching.Select(row => row.Definition).SingleOrDefaultAsync(ct) ?? throw NotFound();
            var view = ListJson.Deserialize<StoredListView>(json);
            RequireViewIdentity(view, listId, viewId, scope, ownerKey);
            RequireViewVersion(view, expectedVersion);

            await _locks.QuotaAsync(db, workspaceId, ct);
            if (await matching.ExecuteDeleteAsync(ct) != 1) throw InvalidPublication();
            await ReserveStorageAsync(db, workspaceId, -64 - await CanonicalJsonBytesAsync(db, json, ct), ct);
            await AuditAsync(db, connection, transaction, workspaceId, actor.Subject, "view.delete", listId, null, null, [], false, ct);
            if (await matching.AnyAsync(ct)) throw InvalidPublication();
            return true;
        }, ct, mutation: true);
    }

    private static (ListAccess Access, ListAuthorizationAction Action) ViewAccess(ListViewScope scope) => scope switch
    {
        ListViewScope.Shared => (ListAccess.Design, ListAuthorizationAction.Design),
        ListViewScope.Personal => (ListAccess.Read, ListAuthorizationAction.Read),
        _ => throw Validation("Unknown saved view scope.")
    };

    private static string ViewOwnerKey(ListActor actor) =>
        Convert.ToHexString(SHA256.HashData(JsonSerializer.SerializeToUtf8Bytes(new[] { actor.Subject, actor.TenantId })));

    private static Guid ViewStorageId(Guid viewId, string? ownerKey)
    {
        if (ownerKey is null) return viewId;
        // Keep the existing shared row keys and namespace personal IDs by actor.
        var hash = SHA256.HashData(JsonSerializer.SerializeToUtf8Bytes(new[] { ownerKey, viewId.ToString("D") }));
        return new Guid(hash.AsSpan(0, 16));
    }

    private static void RequireViewIdentity(StoredListView view, Guid listId, Guid viewId, ListViewScope scope, string? ownerKey)
    {
        if (view.ListId != listId || view.Id != viewId || view.Scope != scope || view.OwnerKey != ownerKey) throw NotFound();
    }

    private static void RequireViewVersion(StoredListView view, long expectedVersion)
    {
        if (view.Version < 1) throw InvalidPublication();
        if (view.Version != expectedVersion) throw Conflict("The saved view version has changed.");
    }

    private static ListViewPresentation? SnapshotPresentation(ListViewPresentation? presentation)
    {
        if (presentation is null) return null;
        var gallery = presentation.Gallery;
        if (gallery?.DetailFieldIds is { } details)
        {
            ListValidation.Budget(details.Count <= ListViewPresentation.MaxGalleryDetails, "Too many gallery detail fields.");
            gallery = gallery with { DetailFieldIds = details.ToArray() };
        }
        var rules = presentation.FormattingRules;
        if (rules is not null)
        {
            ListValidation.Budget(rules.Count <= ListViewPresentation.MaxFormattingRules, "Too many view formatting rules.");
            rules = rules.Select(rule =>
            {
                if (rule?.Condition is not { } condition) throw Validation("A view formatting rule requires a condition.");
                return rule with { Condition = condition with { Value = condition.Value?.DeepClone() } };
            }).ToArray();
        }
        return presentation with { Gallery = gallery, FormattingRules = rules };
    }

    private void ValidateView(ListDefinition definition, StoredListView view)
    {
        if (view.Id == Guid.Empty || view.ListId != definition.Id || string.IsNullOrWhiteSpace(view.Name) ||
            view.Name.Length > 200 || !ListValidation.IsWellFormedText(view.Name)) throw Validation("A view ID and valid name are required.");
        if (view.Query is null || view.Query.AfterRecordId is not null) throw Validation("A saved view requires a query without a page cursor.");
        ListValidation.ValidateQuery(definition, view.Query, _limits);
        var fields = definition.Fields.ToDictionary(field => field.Id);
        if (view.VisibleFields is null || view.VisibleFields.Distinct().Count() != view.VisibleFields.Count ||
            view.VisibleFields.Any(id => !fields.ContainsKey(id))) throw Validation("A view contains an unknown or duplicate field.");
        if (view.Presentation is { } presentation)
            ListValidation.ValidateViewPresentation(fields, presentation, _limits);
    }

    private sealed record StoredListView(Guid Id, Guid ListId, string Name, ListQuery Query,
        IReadOnlyList<Guid> VisibleFields, long Version = 1, ListViewScope Scope = ListViewScope.Shared,
        ListViewPresentation? Presentation = null,
        [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? OwnerKey = null)
    {
        internal SavedListView ToView() => new(Id, ListId, Name, Query, VisibleFields, Version, Scope, Presentation);
    }
}
