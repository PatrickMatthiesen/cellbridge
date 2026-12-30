using CellBridge.Client;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>Publishes a native full save through the same file graph and receipt checks as other editors.</summary>
internal sealed class OcsCheckpoint(CellBridgeDocumentService documents)
{
    internal static bool IsWriter(OfficeCollaborationAdmission admission, string client)
    {
        var state = admission.Control.Coordination;
        return state.Exclusive is null && state.HostLock is null && Guid.TryParse(client, out Guid id) &&
            state.SchemaOwners.Any(owner => owner.OwnerSubject == admission.Actor.Identity.Subject &&
                Guid.TryParse(owner.Client, out var participant) && participant == id &&
                string.Equals(owner.Id, CellBridgeDocumentSession.ExcelSchemaLockId, StringComparison.OrdinalIgnoreCase));
    }

    internal async ValueTask<OcsReply> PublishAsync(OcsRoom room, OfficeCollaborationAdmission admission, OcsTicket ticket,
        string client, Dictionary<string, CompressedPackagePart?> changes, OcsPresentation.Edit? presentation,
        Action apply, Func<ulong, ValueTask<OcsReply>> createReply, OcsFrameLimits limits, CancellationToken ct)
    {
        var head = admission.Control.Head;
        var provider = documents.Provider;
        await using var selection = await provider.OpenSelectedPackageAsync(head, head.Package, ct);
        if (selection is not ChunkMapStream { ZipIndex: not null } parent) return new(409);
        if (presentation is not null) await presentation.PrepareAsync(parent, changes, ct);
        using var view = parent.CreatePrefetchedView();
        using var edit = await CompressedPackageEdit.CreateAsync(view, changes, provider.Limits.MaxDocumentBytes, ct);
        if (edit.ParentPackage != head.Package) return new(409);
        await OfficePackagePrefetch.WarmEditEdgesAsync(edit, ct);
        var delta = await CellBridgeDocumentSession.PrepareDeltaAsync(edit, head.Package,
            provider.Documents, provider.Limits.MaxGraphBytes, ct);
        if (delta is not { } proposal) return new(409);

        apply();
        var change = room.PrepareChange();
        OcsReply? prepared = null;
        ulong? preparedSerial = null;
        var actor = admission.Actor with
        {
            CollaborationScope = new(ticket.ResourceId, ticket.LifecycleGeneration, head.ContentVersion, ticket.PolicyBinding,
                head.Path, ticket.ExpiresUtc, change, PrepareResponseAsync),
        };
        var attributes = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["SchemaLockID"] = CellBridgeDocumentSession.ExcelSchemaLockId,
            ["BypassLockID"] = CellBridgeDocumentSession.ExcelSchemaLockId,
            ["ClientID"] = Guid.Parse(client).ToString("B"),
            ["Coalesce"] = "true",
            ["CoauthVersioning"] = admission.Control.Coordination.SchemaOwners.Length > 1 ? "true" : "false",
        };
        try
        {
            var result = await documents.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, proposal.Binary,
                attributes, actor, expectedPackage: null, ct, head, ownsPackage: true, expectedHostPackage: head.Package);
            if (result.AcceptedSaves is not [var receipt] || receipt.ResourceId != ticket.ResourceId ||
                receipt.LifecycleGeneration != ticket.LifecycleGeneration || receipt.ContentVersion != head.ContentVersion + 1 ||
                receipt.Package.PackageDigest != proposal.Digest || receipt.Package.Length != edit.Length ||
                receipt.Package != result.State.Package || receipt.FileKnowledge is not { } serial)
                return new(409);

            // A replay can return an existing receipt without preparing a new publication.
            if (!await PrepareResponseAsync(serial)) return new(409);
            room.Word?.Published();
            room.Committed(change);
            var reply = prepared!;
            prepared = null;
            return reply;
        }
        finally
        {
            if (prepared is not null) await prepared.DisposeAsync();
        }

        async ValueTask<bool> PrepareResponseAsync(ulong serial)
        {
            if (preparedSerial == serial) return true;
            if (prepared is not null)
            {
                await prepared.DisposeAsync();
                prepared = null;
            }
            prepared = await createReply(serial);
            if (prepared.Status != 200) return false;
            prepared.PrepareResponse(limits);
            preparedSerial = serial;
            return true;
        }
    }
}
