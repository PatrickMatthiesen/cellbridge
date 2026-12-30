using CellBridge.FssHttp;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

public sealed partial class CellBridgeDocumentService
{
    internal event Action<Guid, long>? ExcelCoauthorJoined;

    internal async ValueTask<ControlResult> ExecuteControlAsync(Guid resourceId, FssHttpSubRequest request,
        CellBridgeActor actor, CancellationToken cancellationToken,
        (long LifecycleGeneration, ulong RevisionNumber)? observedRevision = null)
    {
        var requiredAccess = CellBridgeAuthorization.RequiredAccess(request);
        DocumentHead? headForMutation = null;

        if (IsReadOnlyControl(request))
        {
            var current = await provider.Documents.ReadControlAsync(resourceId, cancellationToken) ?? throw MissingDocument();
            var hadAdmission = actor.Authorization is not null;
            actor = await AuthorizeActorAsync(actor, current.Head, requiredAccess, cancellationToken);
            if (!hadAdmission && actor.Authorization is not null)
                current = await provider.Documents.ReadControlAsync(resourceId, cancellationToken) ?? throw MissingDocument();
            if (!Access(actor, current.Head).HasFlag(requiredAccess))
                return new(current, false) { ErrorCode = "FileUnauthorizedAccess" };

            var preview = DocumentControlReducer.Apply(current,
                new DocumentControlCommand.Office(resourceId, Admission(actor, current.Head), request)
                    { ObservedRevision = observedRevision },
                provider.Limits);
            if (!preview.Changed) return preview;
            headForMutation = current.Head;
        }

        ControlResult? lastResult = null;
        for (var attempt = 0; attempt < 4; attempt++)
        {
            var head = headForMutation ?? await CurrentAsync(resourceId, cancellationToken);
            headForMutation = null;
            actor = await AuthorizeActorAsync(actor, head, requiredAccess, cancellationToken);
            if (!Access(actor, head).HasFlag(requiredAccess))
                return new(await provider.Documents.ReadControlAsync(resourceId, cancellationToken) ?? throw MissingDocument(), false)
                    { ErrorCode = "FileUnauthorizedAccess" };
            var admission = Admission(actor, head);
            var result = await provider.Documents.ExecuteControlAsync(
                new DocumentControlCommand.Office(resourceId, admission, request) { ObservedRevision = observedRevision },
                cancellationToken);
            if (!result.Changed && result.Current.Head.StateVersion != admission.StateVersion)
            {
                if (result.Current.Head.IsDeleted) throw MissingDocument();
                headForMutation = result.Current.Head;
                lastResult = result;
                continue;
            }
            // Excel opens the revision stream when it learns that another writer joined.
            // The repository has released the document guard. No file has been published.
            if (result.Changed && result.EnteredCoauthoring && SupportsOfficeCollaboration(result.Current.Head) &&
                result.Current.Head.Path.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                ExcelCoauthorJoined?.Invoke(resourceId, result.Current.Head.LifecycleGeneration);
            return result;
        }
        var latest = lastResult?.Current ?? await provider.Documents.ReadControlAsync(resourceId, cancellationToken) ?? throw MissingDocument();
        return new(latest, false) { ErrorCode = "SubRequestFail" };
    }

    private static bool IsReadOnlyControl(FssHttpSubRequest request) => request.Type switch
    {
        SubRequestType.WhoAmI or SubRequestType.ServerTime or SubRequestType.GetDocMetaInfo or
            SubRequestType.LockStatus or SubRequestType.AmIAlone => true,
        SubRequestType.SchemaLock => request.SubRequestDataAttributes.GetValueOrDefault("SchemaLockRequestType") == "CheckLockAvailability",
        SubRequestType.ExclusiveLock => request.SubRequestDataAttributes.GetValueOrDefault("ExclusiveLockRequestType") == "CheckLockAvailability",
        SubRequestType.Coauth => request.SubRequestDataAttributes.GetValueOrDefault("CoauthRequestType") is "GetCoauthoringStatus" or "CheckLockAvailability",
        _ => false,
    };
}
