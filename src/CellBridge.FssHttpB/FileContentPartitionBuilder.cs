namespace CellBridge.FssHttpB;

/// <summary>Builds the root, leaf and byte objects used by Word's file stream.</summary>
public static class FileContentPartitionBuilder
{
    public static FsshttpbResponse BuildQueryChangesResponse(ulong requestId, byte[] content,
        StorageManifestBuilder.StableIdentity identity, ulong knowledgeSequence)
    {
        ArgumentNullException.ThrowIfNull(content);
        var root = identity.ObjectGuid;
        var leaf = new ExGuid(root.Value ^ 0x80000000U, root.Guid);
        var bytes = new ExGuid(root.Value ^ 0x40000000U, root.Guid);
        var nodes = FsshttpdNodeSerializer.SerializeLegacyFile(content);
        var group = FileObjectGroupSerializer.Serialize(
        [
            new(root, nodes.Root, [leaf]),
            new(leaf, nodes.Leaf, [bytes]),
            new(bytes, content, []),
        ]);
        return StorageManifestBuilder.BuildResponse(requestId, identity, knowledgeSequence, group);
    }
}
