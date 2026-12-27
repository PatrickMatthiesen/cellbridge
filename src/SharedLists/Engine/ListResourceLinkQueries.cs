using System.Text.Json.Nodes;
using Microsoft.EntityFrameworkCore;

#if CELLBRIDGE_SQLSERVER
namespace CellBridge.Lists.SqlServer;
#else
namespace CellBridge.Lists.PostgreSql;
#endif

internal sealed partial class EfListEngine : IListResourceLinks
{
    private const int MaxResourceLinkLabelLength = 512;

    public async Task<IReadOnlyList<ListResourceLinkResolution>> ResolveResourceLinksAsync(ListActor actor,
        Guid workspaceId, Guid listId, IReadOnlyList<ReferenceLookup> lookups, IListResourceLinkResolver? resolver,
        CancellationToken ct = default)
    {
        ValidateActor(actor);
        if (lookups is null || lookups.Count == 0) throw Validation("At least one reference lookup is required.");
        if (lookups.Count > _limits.MaxReferenceResolutions) throw Limit("Reference lookup count exceeds the configured limit.");
        var requested = lookups.ToArray();
        if (requested.Any(lookup => lookup.RecordId == Guid.Empty || lookup.FieldId == Guid.Empty))
            throw Validation("Reference lookups require a source record ID and field ID.");

        var scope = new ListResourceLinkScope(actor, workspaceId, listId);
        var sourceLinks = await ReadResourceLinksAsync(scope, requested, ct);
        var targets = sourceLinks.Values.ToHashSet();
        Dictionary<ListResourceLinkTarget, string> labels = [];
        if (resolver is not null && targets.Count > 0)
        {
            labels = await ResolveResourceLinkLabelsAsync(resolver, scope, targets, ct);
            if (labels.Count > 0)
            {
                // The host runs outside the database transaction. Check read permission and
                // the source values again before returning labels from that external call.
                var current = await ReadResourceLinksAsync(scope, requested, ct);
                foreach (var lookup in requested)
                    if (!current.TryGetValue(lookup, out var link) || sourceLinks.GetValueOrDefault(lookup) != link)
                        sourceLinks.Remove(lookup);
            }
        }

        return requested.Select(lookup => new ListResourceLinkResolution(lookup.RecordId, lookup.FieldId,
            sourceLinks.TryGetValue(lookup, out var target) ? labels.GetValueOrDefault(target) : null)).ToArray();
    }

    private async Task<Dictionary<ReferenceLookup, ListResourceLinkTarget>> ReadResourceLinksAsync(
        ListResourceLinkScope scope, ReferenceLookup[] requested, CancellationToken ct)
    {
        var (actor, workspaceId, listId) = scope;
        var authorization = await AuthorizeOperationAsync(actor, workspaceId, [(listId, ListAuthorizationAction.Read)], ct);
        return await InTransactionAsync(workspaceId, false, authorization, async (db, connection, transaction) =>
        {
            var source = await ReadListDefinitionAsync(db, connection, transaction, workspaceId, listId,
                actor.Subject, ListAccess.Read, ct, authorization);
            var fieldIds = requested.Select(lookup => lookup.FieldId).ToHashSet();
            var fields = source.Fields.Where(field => ListValidation.IsResourceLink(field.Type) && fieldIds.Contains(field.Id))
                .ToDictionary(field => field.Id, field => field.Type);
            if (fields.Count != fieldIds.Count) throw Validation("The document or note field does not exist.");

            var sourceIds = requested.Select(lookup => lookup.RecordId).Distinct().ToArray();
            var sources = await db.Records.AsNoTracking()
                .Where(row => row.WorkspaceId == workspaceId && row.ListId == listId && sourceIds.Contains(row.RecordId))
                .Select(row => new { row.RecordId, row.ValuesJson })
                .ToDictionaryAsync(row => row.RecordId, row => ListJson.Object(row.ValuesJson), ct);
            var result = new Dictionary<ReferenceLookup, ListResourceLinkTarget>();
            foreach (var lookup in requested)
                if (sources.TryGetValue(lookup.RecordId, out var values) &&
                    values[lookup.FieldId.ToString("D")] is JsonValue value &&
                    value.TryGetValue<string>(out var text) && ListValidation.TryCanonicalResourceId(text, out var id))
                    result[lookup] = new(fields[lookup.FieldId], id);
            return result;
        }, ct);
    }

    private async Task<Dictionary<ListResourceLinkTarget, string>> ResolveResourceLinkLabelsAsync(
        IListResourceLinkResolver resolver, ListResourceLinkScope scope, HashSet<ListResourceLinkTarget> targets,
        CancellationToken ct)
    {
        IReadOnlyList<ListResourceLinkLabel> resolved;
        try { resolved = await resolver.ResolveAsync(scope, Array.AsReadOnly(targets.ToArray()), ct); }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch { throw new ListException(ListFailure.Unavailable, "The resource link resolver is unavailable."); }
        ct.ThrowIfCancellationRequested();

        var labels = new Dictionary<ListResourceLinkTarget, string>();
        var count = resolved?.Count ?? 0;
        if (count > _limits.MaxReferenceResolutions) return labels;
        var seen = new HashSet<ListResourceLinkTarget>();
        for (var index = 0; index < count; index++)
        {
            var link = resolved![index];
            if (link is null || link.Scope != scope || !targets.Contains(link.Target)) continue;
            if (!seen.Add(link.Target))
                labels.Remove(link.Target);
            else if (link.Label is { Length: > 0 and <= MaxResourceLinkLabelLength } label &&
                !string.IsNullOrWhiteSpace(label) && ListValidation.IsWellFormedText(label) && !label.Any(char.IsControl))
                labels.Add(link.Target, label);
        }
        return labels;
    }
}
