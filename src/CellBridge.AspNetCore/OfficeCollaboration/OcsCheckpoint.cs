using CellBridge.Client;
using CellBridge.Client.Excel;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>Publishes a native full save through the same file graph and receipt checks as other editors.</summary>
internal sealed class OcsCheckpoint(CellBridgeDocumentService documents, OcsAccess access, OcsPackage package, OcsBlobBudget budget)
{
    internal static bool IsWriter(OfficeRealTimeAdmission admission, string client)
    {
        var state = admission.Control.Coordination;
        return state.Exclusive is null && state.HostLock is null && Guid.TryParse(client, out Guid id) &&
            state.SchemaOwners.Any(owner => owner.OwnerSubject == admission.Actor.Identity.Subject &&
                Guid.TryParse(owner.Client, out var participant) && participant == id &&
                string.Equals(owner.Id, CellBridgeDocumentSession.ExcelSchemaLockId, StringComparison.OrdinalIgnoreCase));
    }

    internal async ValueTask<DocumentHead?> PublishAsync(OfficeRealTimeAdmission admission, OcsTicket ticket,
        string client, IReadOnlyDictionary<string, CompressedPackagePart?> changes, OcsExcelLog? log, CancellationToken ct)
    {
        if (!IsWriter(admission, client)) return null;
        var head = admission.Control.Head;
        var provider = documents.Provider;
        await using var selection = await provider.OpenSelectedPackageAsync(head, head.Package, ct);
        if (selection is not ChunkMapStream { ZipIndex: not null } parent) return null;
        using var view = parent.CreatePrefetchedView();
        using var edit = await CompressedPackageEdit.CreateAsync(view, changes, provider.Limits.MaxDocumentBytes, ct);
        if (log is not null)
        {
            var uid = log.Edits[0].SheetUid;
            if (log.Edits.Any(e => e.SheetUid != uid) ||
                !await ExcelCollaborationCheckpoint.MatchesSaveAsync(edit, uid,
                    log.Edits.TakeWhile(e => e.Revision <= log.SavedRevision).Select(e => e.Edit), ct))
                return null;
        }
        return await CommitAsync(admission, ticket, client, edit, ct);
    }

    // Validate the target once per host version before accepting a change that exists only
    // in the room. Keep just the worksheet identity between edits.
    internal async ValueTask<bool> CanProjectAsync(OcsRoom room, DocumentHead head, OcsExcelLog log, CancellationToken ct)
    {
        var uid = log.Edits[^1].SheetUid;
        if (log.Edits.Any(edit => edit.Revision > log.SavedRevision && edit.SheetUid != uid)) return false;
        if (room.VerifiedSheet is { } known) return known == uid;
        await using var selection = await documents.Provider.OpenSelectedPackageAsync(head, head.Package, ct);
        if (selection is not ChunkMapStream { ZipIndex: not null } parent ||
            !await ExcelCollaborationCheckpoint.CanCheckpointAsync(parent, uid, ct)) return false;
        room.VerifiedSheet = uid;
        return true;
    }

    // A native workbook save normally arrives before this path runs. If only a
    // revision stream arrived, publish its pending cells against the original head.
    internal async ValueTask<bool> FlushAsync(OcsRoom room, CancellationToken ct)
    {
        if (room.Pending is not { } pending || room.Log is not { } log) return true;
        var admission = await access.AuthorizeAsync(pending.Ticket, ct);
        if (admission is null || !room.Matches(admission.Control.Head) || !IsWriter(admission, pending.Client))
            return false;
        var head = admission.Control.Head;
        var index = log.SavedIndex(room.Alternate[OcsExcelLog.IndexPath], budget, ct);
        using var owner = index.Blob;
        var edits = log.Edits.Where(e => e.Revision > log.SavedRevision).Select(e => (e.SheetUid, e.Edit)).ToArray();
        await using var selection = await documents.Provider.OpenSelectedPackageAsync(head, head.Package, ct);
        if (selection is not ChunkMapStream { ZipIndex: not null } parent) return false;
        using var view = parent.CreatePrefetchedView();
        using var edit = await ExcelCollaborationCheckpoint.CreateAsync(view, edits, log.DocumentId,
            log.LastRevision, log.Edits[^1].RevisionId, ct);
        if (edit is null) return false;
        var published = await CommitAsync(admission, pending.Ticket, pending.Client, edit, ct);
        if (published is null) return false;
        try
        {
            var main = await package.ReadManifestAsync(published, ct);
            room.FinishCheckpoint(published, main, index);
        }
        catch
        {
            // The graph is committed. A disconnected caller must not leave the old
            // head marked pending or block a new checkout of the saved workbook.
            room.Clear();
            throw;
        }
        return true;
    }

    internal async ValueTask<DocumentHead?> CommitAsync(OfficeRealTimeAdmission admission, OcsTicket ticket,
        string client, CompositePackageStream edit, CancellationToken ct)
    {
        var head = admission.Control.Head;
        var provider = documents.Provider;
        if (edit.ParentPackage != head.Package || !IsWriter(admission, client)) return null;
        await OfficePackagePrefetch.WarmEditEdgesAsync(edit, ct);
        var delta = await CellBridgeDocumentSession.PrepareDeltaAsync(edit, head.Package,
            provider.Documents, provider.Limits.MaxGraphBytes, ct);
        if (delta is not { } proposal) return null;

        var actor = admission.Actor with
        {
            CollaborationScope = new(ticket.ResourceId, ticket.LifecycleGeneration, head.ContentVersion, ticket.PolicyBinding,
                head.Path, ticket.ExpiresUtc),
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
        return result.State;
    }
}
