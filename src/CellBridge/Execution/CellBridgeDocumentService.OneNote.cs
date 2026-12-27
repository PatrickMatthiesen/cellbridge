using System.Security.Cryptography;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

public sealed partial class CellBridgeDocumentService
{
    /// <summary>Creates one online .one or .onetoc2 file. Each section and its notebook
    /// index has its own resource identity, history and permissions.</summary>
    public ValueTask<DocumentHead?> CreateOneNoteFileAsync(string escapedPath, GenericPartitionGraphSnapshot graph,
        CellBridgeActor actor, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(actor);
        ArgumentNullException.ThrowIfNull(graph);
        if (!actor.CanCreate) throw new UnauthorizedAccessException("Document creation denied.");
        cancellationToken.ThrowIfCancellationRequested();
        var extension = HostFileValidation.ExtensionForPath(DocumentStore.NormalizeUrl(escapedPath));
        if (extension is not (".one" or ".onetoc2"))
            throw new ArgumentException("Expected a OneNote section or table of contents.", nameof(escapedPath));
        StorageLimits.Check("graph elements", graph.ElementCount, provider.Limits.MaxGraphElements);
        StorageLimits.Check("graph bytes", graph.PayloadBytes, Math.Min(provider.Limits.MaxDocumentBytes, provider.Limits.MaxGraphBytes));
        return CreateAsync(escapedPath, OneNoteOnlinePackage.Encode(graph), actor, cancellationToken);
    }

    private async ValueTask<CellExecution> QueryOneNoteAsync(Guid id, FsshttpbCellSubRequest operation,
        CellBridgeActor actor, DocumentPackage? expected, ulong? revision, CancellationToken ct)
    {
        await using var opened = await OpenDocumentAsync(new DocumentIdentity.Resource(id), revision, actor, ct);
        var head = opened.Current;
        if (expected is not null && !MatchesPackageRevision(expected, head))
            return Wrap(Failure(operation.RequestId, CellErrorCode.CoherencyFailure,
                "The selected notebook file changed.", RequestTypes.QueryChanges), head);
        if (!opened.Package.IsOneNoteOnline)
            return new(FileQueryResponseBuilder.Unsupported(operation.RequestId), head);
        var store = await OneNoteOnlinePackage.ReadAsync(opened.Content, opened.Package.HostFileExtension!, provider.Limits, ct);
        var graph = store.Graph;
        var request = operation.Data as QueryChangesSubRequestData;
        var scoped = FileQueryResponseBuilder.IsScoped(request);
        var cell = scoped ? request!.CellId! : store.DataCell;
        if (scoped && !graph.Cells.Contains(cell))
            return new(FileQueryResponseBuilder.Unsupported(operation.RequestId), head);
        var index = graph.StorageIndex;
        var elements = graph.Elements.ToList();
        if (scoped)
        {
            // A header-only open must not advertise mappings for unrequested
            // cells. A projected immutable index has its own identity and serial.
            var required = graph.GetRequiredElements(cell).ToHashSet();
            elements.RemoveAll(e => !required.Contains(e.DataElementExtendedGuid));
            int position = elements.FindIndex(e => index.Equals(e.DataElementExtendedGuid));
            var data = StorageIndexPatch.Serialize(StorageIndexPatch.Read(elements[position])
                .Where(m => !m.Target.IsNull && required.Contains(m.Target)));
            var projection = new Guid(SHA256.HashData(data).AsSpan(0, 16));
            index = new(1, projection);
            elements[position] = new(DataElementType.StorageIndexDataElementData, index, new(projection, 1)) { Data = data };
        }
        var mappings = elements.Where(e => e.DataElementType == DataElementType.StorageIndexDataElementData)
            .ToDictionary(e => e.DataElementExtendedGuid, e => StorageIndexMappingSerials.Read(e.Data!));
        var selection = FileQueryResponseBuilder.Select(elements, index, cell, opened.Package.RevisionNumber,
            request, mappings, cellStorageId: store.DataCell.ShortId);
        var response = FileQueryResponseBuilder.Build(operation.RequestId, selection,
            elements.Where(e => selection.PayloadIds.Contains(e.DataElementExtendedGuid)), request);
        var current = await CurrentAsync(id, ct);
        Demand(actor, current, DocumentAccess.Read);
        if (current.LifecycleGeneration != head.LifecycleGeneration)
            throw new UnauthorizedAccessException("The notebook file changed.");
        return new(response, head);
    }
}
