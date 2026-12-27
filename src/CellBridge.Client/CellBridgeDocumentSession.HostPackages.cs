using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Client;

public sealed partial class CellBridgeDocumentSession
{
    internal OfficePackageRevision BorrowOfficeRevision()
    {
        ThrowIfClosing();
        return OfficeRevision(State);
    }

    internal async Task<OfficePackageRevision> SyncOfficeAsync(bool explicitSync, CancellationToken cancellationToken) =>
        OfficeRevision(await SyncStateAsync(explicitSync, cancellationToken).ConfigureAwait(false));

    internal OfficePackageRevision CommittedOfficeRevision(string revision, OfficePackageUpdate update) =>
        update.Bytes is { } bytes ? new(revision, new(bytes)) : BorrowOfficeRevision();

    private OfficePackageRevision OfficeRevision(SessionState state) =>
        new(state.Revision, state.HostFile ?? new(Snapshot(state, detached: false).Package));

    private async Task<SessionState> SyncHostPackageAsync(IHostOfficePackageTransport host, SessionState? current,
        CancellationToken cancellationToken)
    {
        var source = await host.ReadCurrentAsync(current?.HostFile?.Stream?.Package, _options.MaxPackageBytes,
            cancellationToken).ConfigureAwait(false);
        var next = source is null
            ? current ?? throw new InvalidDataException("The host did not select an Office package.")
            : (current ?? new SessionState(null, null, null, null, null)) with { HostFile = new(source) };
        Volatile.Write(ref _state, next);
        _fileNeedsRefresh = false;
        return next;
    }

    private static byte[] ReadPackageBytes(ChunkMapStream source)
    {
        using var view = source.CreateIndependentView();
        var bytes = new byte[checked((int)view.Length)];
        view.ReadExactly(bytes);
        return bytes;
    }

    internal Task<CellBridgeCommitResult> CommitOfficeUpdateAsync(string revision, OfficePackageUpdate package,
        CancellationToken cancellationToken) =>
        package.Bytes is { } bytes
            ? CommitOwnedAsync(revision, bytes, cancellationToken)
            : CommitHostOfficeUpdateAsync(revision, package, cancellationToken);

    internal bool HasPendingOfficeUpdate(string revision, OfficePackageUpdate update) =>
        update.Bytes is { } bytes ? HasPendingCommit(revision, bytes) :
        Volatile.Read(ref _pending) is { } pending && pending.Revision == revision &&
        ReferenceEquals(pending.HostEdit?.Update, update);

    private async Task<CellBridgeCommitResult> CommitHostOfficeUpdateAsync(string revision, OfficePackageUpdate update,
        CancellationToken cancellationToken)
    {
        if (update.Length > _options.MaxPackageBytes)
            throw new ArgumentException("The package exceeds the configured size limit.", nameof(update));

        await _gate.WaitAsync(cancellationToken);
        try
        {
            ThrowIfClosing();
            if (IsReader)
                throw new InvalidOperationException("A reader session cannot commit changes.");
            if (_fileNeedsRefresh)
                throw new InvalidOperationException("Sync and inspect the document before attempting another save.");
            var current = State;
            if (_pending is not null && !HasPendingOfficeUpdate(revision, update))
                throw new InvalidOperationException("A save is unresolved. Retry it with its original revision and package.");
            if (revision != current.Revision)
                return new(CellBridgeCommitStatus.Conflict, current.Revision);

            var pending = _pending;
            if (pending is null)
            {
                if (_transport is not IHostOfficePackageTransport host ||
                    current.HostFile?.Stream?.Package is not { } expected ||
                    update.Edit is not { } edit || edit.ParentPackage != expected ||
                    edit.ParentChunkMap.PackageDigest != expected.PackageDigest)
                    throw new InvalidOperationException("The selected document does not match the host edit.");

                await OfficePackagePrefetch.WarmEditEdgesAsync(edit, cancellationToken).ConfigureAwait(false);
                var prepared = await PrepareDeltaAsync(edit, expected, host.Repository,
                    _options.MaxGraphBytes - current.AuxiliaryGraphBytes, cancellationToken);
                if (prepared is not { } delta)
                    return new(CellBridgeCommitStatus.Conflict, current.Revision);

                if (!_joinedAsWriter)
                    await JoinWriterAsync(cancellationToken);
                var status = await SendCoauthAsync("GetCoauthoringStatus", cancellationToken);
                var (binary, digest) = delta;
                var upload = CreateCellRequest(Guid.Empty, binary);
                upload.SubRequestDataAttributes["CoauthVersioning"] =
                    status.SubResponseDataAttributes.GetValueOrDefault("CoauthStatus") == "Coauthoring" ? "true" : "false";

                // PutChanges binds the original manifest and cell mappings. Keep the exact
                // request for replay so the server can check its receipt before the mapping fence.
                var index = ((PutChangesSubRequestData)binary.SubRequests[0].Data!).StorageIndex;
                var operationKey = FormattableString.Invariant($"{index.Value}:{index.Guid:D}");
                _pending = pending = new(revision, null, binary, CreateRequest(upload))
                {
                    HostEdit = new(update, expected, digest, operationKey),
                };
            }
            else if (!_joinedAsWriter)
            {
                await JoinWriterAsync(cancellationToken);
            }

            var result = await ExecuteSaveAsync(current, pending, cancellationToken);
            if (result.Succeeded)
                await NotifySavedAsync(CancellationToken.None);
            return result;
        }
        finally { _gate.Release(); }
    }

    private static async Task<(FsshttpbCellRequest Binary, string Digest)?> PrepareDeltaAsync(CompositePackageStream edit,
        DocumentPackage expected, IDocumentRepository repository, long maxGraphBytes, CancellationToken cancellationToken)
    {
        var root = expected.Root;
        var manifest = await repository.FindMappingAsync(root.Scope, root.StorageIndex, new(IndexedMappingKind.Manifest), cancellationToken);
        var currentCell = await repository.FindMappingAsync(root.Scope, root.StorageIndex, new(IndexedMappingKind.Cell, root.Cell), cancellationToken);
        if (manifest is null || currentCell is null)
            return null;

        var cell = IndexedDocumentGraph.Restore(root.Cell);
        var prior = new DataElement(DataElementType.StorageIndexDataElementData,
            IndexedDocumentGraph.Restore(root.StorageIndex), SerialNumber.Null)
        {
            Data = StorageIndexPatch.Serialize([
                new(StreamObjectTypeHeaderStart.StorageIndexManifestMapping, null, null,
                    IndexedDocumentGraph.Restore(manifest.Target), new(manifest.Serial.Guid, manifest.Serial.Value)),
                new(StreamObjectTypeHeaderStart.StorageIndexCellMapping, null, cell,
                    IndexedDocumentGraph.Restore(currentCell.Target), new(currentCell.Serial.Guid, currentCell.Serial.Value)),
            ]),
        };
        return DocumentSessionGraph.CreateDeltaSave(prior, cell, edit, maxGraphBytes, cancellationToken);
    }

    private async Task<CellBridgeCommitResult> VerifyHostSaveAsync(SessionState current, PendingSave pending, HostSave edit,
        PutChangesSubResponseData save, CancellationToken cancellationToken)
    {
        try
        {
            var applied = save.PutChangesResponse?.AppliedStorageIndexID;
            if (pending.Accepted is not { } receipt || applied is null || applied.IsNull ||
                receipt.ResourceId != edit.Expected.ResourceId || receipt.LifecycleGeneration != edit.Expected.LifecycleGeneration ||
                receipt.OperationKey != edit.OperationKey || receipt.Package.ResourceId != receipt.ResourceId ||
                receipt.Package.LifecycleGeneration != receipt.LifecycleGeneration ||
                receipt.Package.RevisionNumber <= edit.Expected.RevisionNumber ||
                receipt.Package.Root.StorageIndex != IndexedDocumentGraph.Capture(applied) ||
                receipt.Package.Length != edit.Update.Length || receipt.Package.PackageDigest != edit.Digest)
                throw new InvalidDataException("The accepted save receipt does not match the proposed package.");

            var host = (IHostOfficePackageTransport)_transport;
            var stream = await host.ReadAcceptedAsync(receipt.Package, cancellationToken).ConfigureAwait(false);
            var next = current with { HostFile = new(stream) };
            Volatile.Write(ref _state, next);
            _fileNeedsRefresh = false;
            return new(CellBridgeCommitStatus.Committed, next.Revision);
        }
        catch (Exception error) when (IsAmbiguous(error) || error is CellBridgeProtocolException or ArgumentException or OverflowException)
        {
            return new(CellBridgeCommitStatus.OutcomeUnknown, current.Revision)
            {
                Detail = $"The server acknowledged the upload, but its file could not be verified. {error.Message}",
            };
        }
    }

    private sealed record HostSave(OfficePackageUpdate Update, DocumentPackage Expected, string Digest, string OperationKey);
}
