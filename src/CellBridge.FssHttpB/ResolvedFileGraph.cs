namespace CellBridge.FssHttpB;

/// <summary>Materializes a resolved cell without reopening protocol revision/base chains.</summary>
public sealed class ResolvedFileGraph
{
    private readonly Func<ExGuid, ObjectGroupGraph.FileObject> lookup;
    private readonly ExGuid root;

    private ResolvedFileGraph(Func<ExGuid, ObjectGroupGraph.FileObject> lookup, ExGuid root)
    {
        this.lookup = lookup;
        this.root = new(root.Value, root.Guid);
    }

    public static ResolvedFileGraph Create(IEnumerable<ObjectGroupObject> resolvedObjects, ExGuid root) =>
        new(ObjectGroupGraph.FromOpaqueObjects(resolvedObjects).Lookup, root);

    // Callers must own the buffers through the write or detach them before exposing the graph.
    internal static ResolvedFileGraph FromVerifiedObjects(IEnumerable<ObjectGroupObjectView> objects, ExGuid root,
        CancellationToken cancellationToken)
    {
        var file = new Dictionary<ExGuid, ObjectGroupGraph.FileObject>();
        foreach (var obj in objects)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var (_, node) = ObjectGroupDataElement.ParseNode(obj.Content);
            if (!file.TryAdd(obj.Declaration.ObjectGuid, new(obj.ObjectReferences, obj.Content, node)))
                throw new InvalidDataException("Duplicate resolved file object.");
        }
        return new(id => file.TryGetValue(id, out var obj) ? obj :
            throw new InvalidDataException($"Object reference {id} is unresolved."), root);
    }

    public byte[] Materialize(long maxBytes = int.MaxValue) =>
        ObjectGroupGraph.PlanMaterialization(root, Math.Min(maxBytes, Array.MaxLength), default, lookup).ToArray();

    public async ValueTask<long> MaterializeToAsync(Stream target, long maxBytes = int.MaxValue,
        CancellationToken cancellationToken = default)
    {
        ObjectGroupGraph.RequireWritable(target);
        var plan = ObjectGroupGraph.PlanMaterialization(root, maxBytes, cancellationToken, lookup);
        return await plan.WriteToAsync(target, cancellationToken);
    }
}
