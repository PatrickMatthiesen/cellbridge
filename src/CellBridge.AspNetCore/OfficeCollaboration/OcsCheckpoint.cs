using CellBridge.Client;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>Publishes a native full save through the same file graph and receipt checks as other editors.</summary>
internal sealed class OcsCheckpoint(CellBridgeDocumentService documents)
{
    internal static bool IsWriter(OfficeRealTimeAdmission admission, string client)
    {
        var state = admission.Control.Coordination;
        return state.Exclusive is null && state.HostLock is null && Guid.TryParse(client, out Guid id) &&
            state.SchemaOwners.Any(owner => owner.OwnerSubject == admission.Actor.Identity.Subject &&
                Guid.TryParse(owner.Client, out var participant) && participant == id &&
                string.Equals(owner.Id, CellBridgeDocumentSession.ExcelSchemaLockId, StringComparison.OrdinalIgnoreCase));
    }

    internal async ValueTask<AcceptedSave?> PublishAsync(OfficeRealTimeAdmission admission, OcsTicket ticket,
        string client, Dictionary<string, CompressedPackagePart?> changes, OcsPresentation.Edit? presentation,
        Func<CollaborationChange> prepareRoom, CancellationToken ct)
    {
        var head = admission.Control.Head;
        var provider = documents.Provider;
        await using var selection = await provider.OpenSelectedPackageAsync(head, head.Package, ct);
        if (selection is not ChunkMapStream { ZipIndex: not null } parent) return null;
        if (presentation is not null) await presentation.PrepareAsync(parent, changes, ct);
        using var view = parent.CreatePrefetchedView();
        using var edit = await CompressedPackageEdit.CreateAsync(view, changes, provider.Limits.MaxDocumentBytes, ct);
        if (edit.ParentPackage != head.Package) return null;
        await OfficePackagePrefetch.WarmEditEdgesAsync(edit, ct);
        var delta = await CellBridgeDocumentSession.PrepareDeltaAsync(edit, head.Package,
            provider.Documents, provider.Limits.MaxGraphBytes, ct);
        if (delta is not { } proposal) return null;

        var actor = admission.Actor with
        {
            CollaborationScope = new(ticket.ResourceId, ticket.LifecycleGeneration, head.ContentVersion, ticket.PolicyBinding,
                head.Path, ticket.ExpiresUtc, prepareRoom()),
        };
        var attributes = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["SchemaLockID"] = CellBridgeDocumentSession.ExcelSchemaLockId,
            ["BypassLockID"] = CellBridgeDocumentSession.ExcelSchemaLockId,
            ["ClientID"] = Guid.Parse(client).ToString("B"),
            ["Coalesce"] = "true",
            ["CoauthVersioning"] = admission.Control.Coordination.SchemaOwners.Length > 1 ? "true" : "false",
        };
        var result = await documents.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, proposal.Binary,
            attributes, actor, expectedPackage: null, ct, head, ownsPackage: true, expectedHostPackage: head.Package);
        if (result.AcceptedSaves is not [var receipt] || receipt.ResourceId != ticket.ResourceId ||
            receipt.LifecycleGeneration != ticket.LifecycleGeneration || receipt.ContentVersion != head.ContentVersion + 1 ||
            receipt.Package.PackageDigest != proposal.Digest ||
            receipt.Package.Length != edit.Length || receipt.Package != result.State.Package)
            return null;
        return receipt;
    }
}
