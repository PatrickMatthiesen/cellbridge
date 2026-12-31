using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Xml;
using CellBridge.Client;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>Projects accepted Word edits for an explicit download from an authorized current head.</summary>
internal sealed class OcsWordDownload(CellBridgeDocumentService documents, OcsRoomRegistry registry,
    OcsPackage package, OcsBlobBudget budget)
{
    private readonly Dictionary<ProjectionKey, ProjectionLoad> loading = [];
    // A cold projection can materialize persisted collaboration pages before they enter the blob budget.
    private readonly SemaphoreSlim projectionSlots = new(4);

    private readonly record struct ProjectionKey(DocumentPackage Package, CollaborationCursor Cursor,
        string Path, DocumentAuthorizationBinding? Policy);

    internal async ValueTask<(Stream Content, string Etag)?> RefreshAsync(DocumentHead head, CellBridgeActor actor,
        CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (documents.Provider.Documents is not ICollaborationRepository repository) return null;

        try { return await RefreshPendingAsync(head, repository, ct); }
        catch (OcsWordDownloadConflictException)
        {
            // A conflict bypasses the caller's final access check. Revalidate before
            // exposing it. Successful reads use the caller's initial and final checks.
            if (!await documents.RevalidateDocumentReadAsync(actor, head, ct))
                throw new UnauthorizedAccessException("The document download is no longer authorized.");
            throw;
        }
    }

    private async ValueTask<(Stream Content, string Etag)?> RefreshPendingAsync(DocumentHead head,
        ICollaborationRepository repository, CancellationToken ct)
    {
        for (int attempt = 0; attempt < 3; attempt++)
        {
            var state = repository is ICollaborationStateReader states
                ? await states.ReadRoomStateAsync(head.ResourceId, ct)
                : (await repository.ReadPendingCollaborationAsync(head.ResourceId, ct))?.State;
            if (state is not { Pending: true }) return null;
            if (state.LifecycleGeneration != head.LifecycleGeneration || state.ContentVersion != head.ContentVersion)
                throw new OcsWordDownloadConflictException();

            var key = new ProjectionKey(head.Package, state.Cursor, head.Path, head.Security.AuthorizationPolicy);
            ProjectionLoad load;
            lock (loading)
            {
                if (!loading.TryGetValue(key, out load!))
                    loading.Add(key, load = new(this, head, repository, state, key));
                load.Users++;
            }
            try
            {
                var projection = await load.Read.Value.WaitAsync(ct);
                ct.ThrowIfCancellationRequested();
                if (projection is not null) return (projection.Open(), projection.Etag);
            }
            finally { await load.ReleaseAsync(); }
        }
        throw new OcsWordDownloadConflictException();
    }

    private async Task<Projection?> ProjectAsync(DocumentHead head, ICollaborationRepository repository,
        CollaborationState state, CancellationToken ct)
    {
        await projectionSlots.WaitAsync(ct);
        try
        {
            using var reader = registry.OpenReader(head.ResourceId, ct);
            using var input = await ReadInputAsync(reader, head, repository, state, ct);
            if (input is null) return null;

            var provider = documents.Provider;
            await using var selection = await provider.OpenSelectedPackageAsync(head, head.Package, ct);
            if (selection is not ChunkMapStream { ZipIndex: not null } parent) throw new OcsUnsupportedException();
            if (input.Part is null)
            {
                await PreparePartAsync(input, head, parent, ct);
                reader.RememberWordDownloadPart(state.Cursor, input.Part!);
            }
            var part = input.Part!;
            var edit = await CompressedPackageEdit.CreateAsync(parent,
                new Dictionary<string, CompressedPackagePart?> { [OcsWord.DocumentPath] = OcsWord.DescribeProjection(part) },
                provider.Limits.MaxDocumentBytes, ct);
            try
            {
                var etag = GetEtag(head.Package, edit, ct);
                return new(edit, part.Blob.Retain(), etag);
            }
            catch
            {
                edit.Dispose();
                throw;
            }
        }
        catch (Exception ex) when (ex is OcsUnsupportedException or OcsWordUnsupportedFeatureException or
            OcsCapacityException or InvalidDataException or XmlException or OfficeRealTimeAdmissionBusyException)
        {
            ct.ThrowIfCancellationRequested();
            throw new OcsWordDownloadConflictException();
        }
        finally { projectionSlots.Release(); }
    }

    private async ValueTask PreparePartAsync(ProjectionInput input, DocumentHead head, ChunkMapStream parent, CancellationToken ct)
    {
        OcsPackage.ManifestLoad? manifest = null;
        try
        {
            if (input.Manifest is null)
            {
                manifest = package.AcquireManifest(head);
                await manifest.WaitAsync(ct);
                input.Manifest = manifest.CopyManifest();
            }

            var word = input.Manifest.Word ?? throw new OcsUnsupportedException();
            await word.EnsureSourceAsync(package, parent, ct);
            word.Prepare(input.Sequence, input.Alternate!, null, ct);
            input.Part = word.ProjectionAt(input.Sequence) ?? throw new OcsWordDownloadConflictException();
            input.Part.Blob.Retain();
        }
        finally { if (manifest is not null) await manifest.ReleaseAsync(); }
    }

    private async ValueTask<ProjectionInput?> ReadInputAsync(OcsRoomRegistry.Reader reader, DocumentHead head, ICollaborationRepository repository,
        CollaborationState state, CancellationToken ct)
    {
        var after = reader.ReadCursor();
        CollaborationRead read;
        if (after == state.Cursor)
        {
            // The authoritative probe selected this exact cursor. A local view at that cursor
            // already has the accepted edit pages, even if a different host committed them.
            read = new(state, false, [], []);
        }
        else if (repository is ICollaborationSnapshotRepository snapshots)
        {
            var poll = await snapshots.ReadCollaborationPollAsync(head.ResourceId, after, ct);
            if (poll is null || !CellBridgeDocumentService.SameReadIdentity(head, poll.Head) ||
                poll.Head.Path != head.Path || poll.Head.Package != head.Package) return null;
            read = poll.Room;
        }
        else
        {
            read = await repository.ReadCollaborationAsync(head.ResourceId, after, ct);
        }

        if (read.State != state || !reader.TryRead(after, read, budget, ct, out var lease)) return null;
        using (lease)
        {
            var room = lease.Room;
            // The caller authorizes this read under the current policy. No old session grant is reused.
            if (!room.Pending || room.Format != OcsFormats.Word || !room.MatchesContent(head))
                throw new OcsWordDownloadConflictException();
            return new(room, lease.RetainWordDownloadPart());
        }
    }

    // The verified parent digest identifies every retained range. Hash the output layout
    // and literal bytes so the validator also changes if the ZIP writer changes its output.
    private static string GetEtag(DocumentPackage parent, CompositePackageStream edit, CancellationToken ct)
    {
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        hash.AppendData(Convert.FromHexString(parent.PackageDigest));
        Span<byte> descriptor = stackalloc byte[sizeof(long) + sizeof(int)];
        foreach (var segment in edit.Segments)
        {
            ct.ThrowIfCancellationRequested();
            BinaryPrimitives.WriteInt64LittleEndian(descriptor, segment.IsSource ? segment.SourceOffset : -1);
            BinaryPrimitives.WriteInt32LittleEndian(descriptor[sizeof(long)..], segment.Length);
            hash.AppendData(descriptor);
            if (!segment.IsSource) hash.AppendData(segment.Literal.Span);
        }
        return $"\"word-ocs-{Convert.ToHexStringLower(hash.GetHashAndReset())}\"";
    }

    private sealed class ProjectionInput(OcsRoom room, OcsStoredPart? part) : IDisposable
    {
        internal OcsStoredPart? Part { get; set; } = part;
        internal OcsManifest? Manifest { get; set; } = part is null ? room.Word?.CopyManifest() : null;
        internal long Sequence { get; } = room.Sequence;
        internal Dictionary<string, OcsStoredPart>? Alternate { get; } = part is null ? room.Alternate.ToDictionary(
            pair => pair.Key, pair => Retain(pair.Value), StringComparer.Ordinal) : null;

        private static OcsStoredPart Retain(OcsStoredPart part)
        {
            part.Blob.Retain();
            return part;
        }

        public void Dispose()
        {
            Part?.Blob.Dispose();
            Manifest?.Dispose();
            if (Alternate is not null)
                foreach (var alternate in Alternate.Values) alternate.Blob.Dispose();
        }
    }

    private sealed class ProjectionLoad
    {
        private readonly CancellationTokenSource stop = new();
        private readonly OcsWordDownload owner;
        private readonly ProjectionKey key;
        internal int Users;
        internal Lazy<Task<Projection?>> Read { get; }

        internal ProjectionLoad(OcsWordDownload owner, DocumentHead head, ICollaborationRepository repository,
            CollaborationState state, ProjectionKey key)
        {
            this.owner = owner;
            this.key = key;
            Read = new(() => owner.ProjectAsync(head, repository, state, stop.Token));
        }

        internal async ValueTask ReleaseAsync()
        {
            lock (owner.loading)
            {
                if (--Users != 0) return;
                owner.loading.Remove(key);
            }
            using (stop)
            {
                var task = Read.Value;
                if (!task.IsCompleted) await stop.CancelAsync();
                await ((Task)task).ConfigureAwait(ConfigureAwaitOptions.SuppressThrowing);
                if (task.IsCompletedSuccessfully) task.Result?.Dispose();
            }
        }
    }

    private sealed class Projection(CompositePackageStream content, OcsBlob part, string etag) : IDisposable
    {
        internal string Etag { get; } = etag;
        internal Stream Open() => new ProjectionStream(content.CreateIndependentView(), part.Retain());

        public void Dispose()
        {
            content.Dispose();
            part.Dispose();
        }
    }

    // The composite owns its parent cursor. The replacement pages are shared and need their own lease.
    private sealed class ProjectionStream(CompositePackageStream content, OcsBlob part) : Stream
    {
        private OcsBlob? lease = part;
        public override bool CanRead => content.CanRead;
        public override bool CanSeek => content.CanSeek;
        public override bool CanWrite => false;
        public override long Length => content.Length;
        public override long Position { get => content.Position; set => content.Position = value; }
        public override long Seek(long offset, SeekOrigin origin) => content.Seek(offset, origin);
        public override int Read(byte[] buffer, int offset, int count) => content.Read(buffer, offset, count);
        public override int Read(Span<byte> buffer) => content.Read(buffer);
        public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken ct) =>
            content.ReadAsync(buffer, offset, count, ct);
        public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken ct = default) => content.ReadAsync(buffer, ct);
        public override void Flush() { }
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        protected override void Dispose(bool disposing)
        {
            if (disposing && Interlocked.Exchange(ref lease, null) is { } held)
            {
                content.Dispose();
                held.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
