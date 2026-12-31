using CellBridge.Storage.Abstractions;

namespace CellBridge.Storage.PostgreSql;

public sealed partial class PostgreSqlStateStore : ICollaborationSnapshotRepository, ICollaborationStateReader
{
    ValueTask<CollaborationState?> ICollaborationStateReader.ReadRoomStateAsync(Guid resourceId, CancellationToken ct) =>
        repository.ReadRoomStateAsync(resourceId, ct);

    ValueTask<CollaborationPoll?> ICollaborationSnapshotRepository.ReadCollaborationPollAsync(Guid resourceId,
        CollaborationCursor? after, CancellationToken ct) => repository.ReadCollaborationPollAsync(resourceId, after, ct);

    ValueTask<CollaborationSnapshot> ICollaborationSnapshotRepository.ReadCollaborationSnapshotAsync(Guid resourceId,
        CollaborationCursor? after, bool forPoll, CancellationToken ct) =>
        repository.ReadCollaborationSnapshotAsync(resourceId, after, forPoll, ct);

    ValueTask<PendingCollaborationRead?> ICollaborationRepository.ReadPendingCollaborationAsync(Guid resourceId,
        CancellationToken ct) => repository.ReadPendingCollaborationAsync(resourceId, ct);

    ValueTask<CollaborationRead> ICollaborationRepository.ReadCollaborationAsync(Guid resourceId, CollaborationCursor? after,
        CancellationToken ct) => repository.ReadCollaborationAsync(resourceId, after, ct);

    ValueTask<bool> ICollaborationRepository.TryApplyCollaborationAsync(Guid resourceId, long expectedStateVersion,
        CollaborationChange change, CancellationToken ct) => repository.TryApplyCollaborationAsync(resourceId, expectedStateVersion, change, ct);

    ValueTask<int> ICollaborationRepository.ExpireCollaborationAsync(DateTime utcNow, int limit, CancellationToken ct) =>
        repository.ExpireCollaborationAsync(utcNow, limit, ct);
}
