namespace CellBridge.Lists;

public readonly record struct ListResourceLinkScope(ListActor Actor, Guid WorkspaceId, Guid ListId);

/// <summary>Identifies a Document or Note in the host's workspace and tenant namespace.</summary>
public readonly record struct ListResourceLinkTarget(ListFieldType Type, Guid ResourceId);

/// <summary>A label for a matching target verified readable by the scoped actor. Labels are plain text.</summary>
public sealed record ListResourceLinkLabel(ListResourceLinkScope Scope, ListResourceLinkTarget Target, string Label);

public sealed record ListResourceLinkResolution(Guid RecordId, Guid FieldId, string? Label);

/// <summary>
/// Resolves only targets the actor can currently read in the supplied scope. Return the exact scope
/// and target with each readable label. Omit inaccessible, missing or out-of-scope targets.
/// </summary>
public interface IListResourceLinkResolver
{
    ValueTask<IReadOnlyList<ListResourceLinkLabel>> ResolveAsync(ListResourceLinkScope scope,
        IReadOnlyList<ListResourceLinkTarget> targets, CancellationToken ct = default);
}

/// <summary>Optional engine capability for resolving Document and Note links from live list records.</summary>
public interface IListResourceLinks
{
    Task<IReadOnlyList<ListResourceLinkResolution>> ResolveResourceLinksAsync(ListActor actor, Guid workspaceId,
        Guid listId, IReadOnlyList<ReferenceLookup> lookups, IListResourceLinkResolver? resolver,
        CancellationToken ct = default);
}
