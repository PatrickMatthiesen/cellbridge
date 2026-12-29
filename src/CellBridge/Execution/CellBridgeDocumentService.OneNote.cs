using System.Security.Cryptography;
using System.Text;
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

    /// <summary>Imports the rooted current contents of a standalone OneNote file as
    /// a new synchronizable resource. This is separate from storing an opaque original.</summary>
    public ValueTask<DocumentHead?> ImportOneNoteFileAsync(string escapedPath, ReadOnlyMemory<byte> file,
        CellBridgeActor actor, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(actor);
        if (!actor.CanCreate) throw new UnauthorizedAccessException("Document import denied.");
        cancellationToken.ThrowIfCancellationRequested();
        StorageLimits.Check("standalone OneNote bytes", file.Length, provider.Limits.MaxDocumentBytes);
        var name = Path.GetFileName(DocumentStore.NormalizeUrl(escapedPath));
        var graph = OneNoteStandaloneReader.Read(file, name, provider.Limits.GraphTraversalLimits());
        return CreateOneNoteFileAsync(escapedPath, graph, actor, cancellationToken);
    }

    /// <summary>Reads the authorized online graph of a current or historical OneNote file.
    /// A native client can publish linked cells in separate requests. Check
    /// <see cref="OneNoteOnlineStore.PendingCells"/> before exporting a snapshot.</summary>
    public async ValueTask<OneNoteOnlineStore> ReadOneNoteFileAsync(DocumentIdentity identity, ulong? revisionNumber,
        CellBridgeActor actor, CancellationToken cancellationToken = default)
    {
        DocumentPackage? selected = null;
        OneNoteOnlineStore? result = null;
        var (download, _) = await OpenDocumentIfAsync(identity, revisionNumber, actor, (_, package, _) =>
        {
            selected = package;
            return package.IsOneNoteOnline;
        }, cancellationToken, ReadAsync, includeZipIndex: false);
        await using (download)
            return result ?? throw new InvalidOperationException("The selected file is not an online OneNote store.");

        async ValueTask ReadAsync(Stream stream, CancellationToken ct) =>
            result = await OneNoteOnlinePackage.ReadAsync(stream, selected!.HostFileExtension!, provider.Limits, ct);
    }

    private async ValueTask<CellExecution> QueryOneNoteAsync(Guid id, FsshttpbCellSubRequest operation,
        CellBridgeActor actor, DocumentPackage? expected, ulong? revision, bool includeKnownIndex, CancellationToken ct,
        QueryResponseSpool? querySpool = null)
    {
        await using var opened = await OpenDocumentAsync(new DocumentIdentity.Resource(id), revision, actor, ct);
        var head = opened.Current;
        querySpool?.Observe(head);
        if (expected is not null && !MatchesPackageRevision(expected, head))
            return Wrap(Failure(operation.RequestId, CellErrorCode.CoherencyFailure,
                "The selected notebook file changed.", RequestTypes.QueryChanges), head);
        if (!opened.Package.IsOneNoteOnline)
            return new(FileQueryResponseBuilder.Unsupported(operation.RequestId), head);
        var store = await OneNoteOnlinePackage.ReadMetadataAsync(opened.Content, opened.Package.HostFileExtension!, provider.Limits, ct);
        var graph = store.Graph;
        var deferred = graph.DeferredBlobs;
        var request = operation.Data as QueryChangesSubRequestData;
        var scoped = FileQueryResponseBuilder.IsScoped(request);
        var cell = scoped ? request!.CellId! : store.DataCell;
        if (scoped && !graph.Cells.Contains(cell))
            return new(FileQueryResponseBuilder.Unsupported(operation.RequestId), head);
        var index = graph.StorageIndex;
        var elements = graph.OwnedElements.ToList();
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
        var payloadLengths = request?.MaxDataElements is > 0 && deferred.Count > 0
            ? deferred.ToDictionary(pair => pair.Key, pair => (long)pair.Value.PayloadLength) : null;
        var selection = FileQueryResponseBuilder.Select(elements, index, cell, opened.Package.RevisionNumber,
            request, mappings, cellStorageId: store.DataCell.ShortId, payloadLengths: payloadLengths,
            includeKnownIndex: includeKnownIndex);
        if (selection.Error is { } selectionError)
            return new(FileQueryResponseBuilder.Unsupported(operation.RequestId, selectionError), head);

        var payloads = new List<DataElement>(selection.PayloadIds.Count);
        foreach (var element in elements)
        {
            if (!selection.PayloadIds.Contains(element.DataElementExtendedGuid)) continue;
            if (deferred.TryGetValue(element.DataElementExtendedGuid, out var info))
            {
                payloads.Add(querySpool is null
                    ? await OneNoteOnlinePackage.ReadBlobAsync(opened.Content, info, ct)
                    : await querySpool.StageOneNoteBlobAsync(opened.Content, info, ct));
            }
            else payloads.Add(element);
        }
        var response = FileQueryResponseBuilder.Build(operation.RequestId, selection, payloads, request);
        if (querySpool is null)
        {
            var current = await CurrentAsync(id, ct);
            Demand(actor, current, DocumentAccess.Read);
            if (current.LifecycleGeneration != head.LifecycleGeneration)
                throw new UnauthorizedAccessException("The notebook file changed.");
        }
        return new(response, head);
    }

    private sealed record OneNoteWrite(string Digest, long Coordination,
        ChunkMapStream PreviousChunks, OneNoteOnlinePackage.DeltaPlan? Plan);

    private async ValueTask<CellExecution> SaveOneNoteAsync(DocumentHead initial, FsshttpbCellSubRequest operation,
        DataElementPackage? package, bool ownsPackage, IReadOnlyDictionary<string, string> attributes,
        CellBridgeActor actor, DocumentPackage? expected, CancellationToken ct)
    {
        Guid id = initial.ResourceId;
        ulong requestId = operation.RequestId;
        if (!Access(actor, initial).HasFlag(DocumentAccess.Read | DocumentAccess.Write))
            return Wrap(CellBridgeAuthorization.Denied(operation), initial);
        if (operation.Data is not PutChangesSubRequestData source || package is null ||
            source.LockId is not null || source.ContentVersionCoherencyCheck.Length != 0 ||
            attributes.ContainsKey("ExclusiveLockID") || attributes.ContainsKey("SchemaLockID"))
            return Unsupported();

        var put = new PutChangesSubRequestData
        {
            StorageIndex = new(source.StorageIndex.Value, source.StorageIndex.Guid),
            ExpectedStorageIndex = new(source.ExpectedStorageIndex.Value, source.ExpectedStorageIndex.Guid),
            Flags = source.Flags, HasAdditionalFlags = source.HasAdditionalFlags,
            AdditionalFlagsBits = source.AdditionalFlagsBits,
            AdditionalFlagsTrailingBytes = source.AdditionalFlagsTrailingBytes.ToArray(),
        };
        DataElementPackage upload;
        SaveOperationIdentity identity;
        string digest;
        try
        {
            StorageLimits.Check("graph elements", package.DataElements.Count, provider.Limits.MaxGraphElements);
            StorageLimits.Check("graph bytes", package.DataElements.Sum(e => (long)(e.Data?.Length ?? 0)),
                provider.Limits.MaxGraphBytes);
            upload = ownsPackage ? package : new()
            {
                DataElements = package.DataElements.Select(e => new DataElement(e.DataElementType,
                    new(e.DataElementExtendedGuid.Value, e.DataElementExtendedGuid.Guid),
                    new(e.SerialNumber.Guid, e.SerialNumber.Value)) { Data = e.Data?.ToArray() }).ToList(),
            };
            (identity, digest) = OneNoteOperation(initial.LifecycleGeneration, put, upload);
        }
        catch (Exception ex) when (ex is InvalidDataException or ArgumentException or OverflowException or EndOfStreamException)
        {
            return Invalid();
        }
        var prior = await provider.Documents.ReadReceiptAsync(id, identity, ct) ?? throw MissingDocument();
        var selected = prior.Current;
        if (selected.LifecycleGeneration != initial.LifecycleGeneration ||
            expected is not null && !MatchesPackageRevision(expected, selected)) return Conflict(selected);
        if (prior.Receipt is { } receipt)
        {
            if (receipt.OwnerSubject != actor.Identity.Subject) return Wrap(CellBridgeAuthorization.Denied(operation), selected);
            if (receipt.Digest != digest) return Invalid();
            if (receipt.RevisionNumber != selected.LatestRevisionNumber) return Conflict(selected);
        }
        else
        {
            if (!MatchesEtag(attributes, selected)) return new(new(), selected, "CellRequestFail");
            if (initial.CoordinationGeneration != selected.CoordinationGeneration) return Conflict(selected);
        }
        await using var opened = await OpenDocumentAsync(new DocumentIdentity.Resource(id), null, actor, ct);
        if (!MatchesPackageRevision(selected.Package, opened.Current)) return Conflict(opened.Current);
        var current = await OneNoteOnlinePackage.ReadMetadataAsync(opened.Content, selected.Package.HostFileExtension!, provider.Limits, ct);
        if (prior.Receipt is not null ||
            selected.LatestRevisionNumber == 1 && selected.LifecycleGeneration == 1 &&
            selected.Security.CreatedBy?.Subject == actor.Identity.Subject &&
            selected.ResourceId == InitialSectionResourceId(selected.PathKey, digest))
            return Accepted(selected, current, true);

        OneNoteOnlineStore candidate;
        try
        {
            candidate = OneNoteOnlineChanges.ApplyStore(current, put, upload.DataElements);
        }
        catch (OneNoteOnlineCoherencyException) { return Conflict(selected); }
        catch (NotSupportedException) { return Unsupported(); }
        catch (Exception ex) when (ex is InvalidDataException or ArgumentException or OverflowException or EndOfStreamException)
        {
            return Invalid();
        }

        WholeFileSaveResult saved;
        try
        {
            // ApplyStore returns the same store for a coherent echo. Publish only its receipt.
            var plan = ReferenceEquals(current, candidate) ? null : OneNoteOnlinePackage.PlanDelta(candidate.Graph);
            saved = await SaveWholeFileCoreAsync(id, null, identity.OperationKey, actor,
                (selected.LifecycleGeneration, selected.LatestRevisionNumber), null, ct,
                new(digest, selected.CoordinationGeneration, (ChunkMapStream)opened.Content, plan));
        }
        catch (WholeFileSaveConflictException) { return Conflict(await CurrentAsync(id, ct)); }
        catch (DocumentOperationLockException ex) { return new(new(), selected, ex.ErrorCode); }

        // Do not lose the accepted revision if the request disconnects after commit.
        var accepted = new AcceptedSave(id, saved.Revision.ContentVersion, saved.Revision.Package,
            identity.OperationKey, saved.IsReplay) { LifecycleGeneration = selected.LifecycleGeneration };
        try
        {
            var latest = await CurrentAsync(id, CancellationToken.None);
            if (!MatchesPackageRevision(saved.Revision.Package, latest))
                return Conflict(latest) with { AcceptedSaves = [accepted] };
            if (saved.IsReplay)
            {
                await using var committed = await provider.OpenSelectedPackageAsync(latest, saved.Revision.Package,
                    CancellationToken.None);
                candidate = await OneNoteOnlinePackage.ReadMetadataAsync(committed, latest.Package.HostFileExtension!,
                    provider.Limits, CancellationToken.None);
            }
            return Accepted(latest, candidate, saved.IsReplay);
        }
        catch (Exception ex) when (AcceptedSaveException.CanWrap(ex))
        {
            throw AcceptedSaveException.Wrap([accepted], ex);
        }

        CellExecution Accepted(DocumentHead head, OneNoteOnlineStore store, bool replay) =>
            AcceptOneNote(head, store, requestId, upload, identity.OperationKey, replay);

        CellExecution Unsupported() => Wrap(Failure(requestId, CellErrorCode.RequestNotSupported,
            "The requested OneNote update is unsupported."), initial);
        CellExecution Invalid() => Wrap(Failure(requestId, CellErrorCode.InvalidObject,
            "The OneNote update is invalid."), initial);
        CellExecution Conflict(DocumentHead head) => Wrap(Failure(requestId, CellErrorCode.CoherencyFailure,
            "The selected notebook file changed."), head);
    }

    private static (SaveOperationIdentity Identity, string Digest) OneNoteOperation(long lifecycle,
        PutChangesSubRequestData put, DataElementPackage upload)
    {
        var incoming = IndexedPartitionSavePreparer.Identify(lifecycle, 0,
            new(RequestTypes.PutChanges) { Data = put }, upload);
        var identity = new SaveOperationIdentity(lifecycle, SaveOperationFamily.WholeFile, 0,
            "onenote:" + incoming.Operation.OperationKey);
        var fields = new BinaryWriterEx();
        put.Serialize(fields);
        fields.WriteBytes(Encoding.ASCII.GetBytes(incoming.Digest));
        return (identity, Convert.ToHexStringLower(SHA256.HashData(fields.ToArray())));
    }

    private static CellExecution AcceptOneNote(DocumentHead head, OneNoteOnlineStore store, ulong requestId,
        DataElementPackage upload, string operationKey, bool replay)
    {
        var graph = store.Graph;
        var keys = upload.DataElements.Select(e => e.DataElementExtendedGuid).ToHashSet();
        var elements = graph.OwnedElements;
        // The persisted BLOB directory has its own order. Keep the wire assignments
        // stable across the first acknowledgment and a replay after reopening.
        var admitted = elements.Where(e => keys.Contains(e.DataElementExtendedGuid))
            .OrderBy(e => e.DataElementExtendedGuid.Guid).ThenBy(e => e.DataElementExtendedGuid.Value);
        var ack = new PutChangesSubResponseData
        {
            PutChangesResponse = new PutChangesResponse { AppliedStorageIndexID = ExGuid.Null },
            SerialNumberReassignAllBytes = PutChangesSerialReassignments.Serialize(admitted),
            KnowledgeBytes = BinaryKnowledgeBuilder.FromElements(elements, store.DataCell.ShortId, 0,
                mappingSerials: graph.MappingSerials[graph.StorageIndex]),
        };
        return Wrap(new() { RequestId = requestId, RequestType = RequestTypes.PutChanges, Data = ack }, head)
            with { AcceptedSaves = [new(head.ResourceId, head.ContentVersion, head.Package, operationKey, replay)
                { LifecycleGeneration = head.LifecycleGeneration }] };
    }

    // The initial publication has no preceding revision on which to record a save
    // receipt. Bind its catalog identity to the path and the complete upload so a
    // retry can recover the same acknowledgement at revision one, even after restart.
    private static Guid InitialSectionResourceId(string pathKey, string digest) =>
        new(SHA256.HashData(Encoding.UTF8.GetBytes($"CellBridge.OneNote.Section.v1\0{pathKey}\0{digest}")).AsSpan(0, 16));

    internal async ValueTask<CellExecution?> PublishNewSectionAsync(string path, CellBridgeActor actor,
        FsshttpbCellSubRequest operation, DataElementPackage package, CancellationToken ct)
    {
        if (!UsesStoredGrants || !actor.CanCreate || actor.AccessLimit is not null ||
            operation.Data is not PutChangesSubRequestData put || put.AuthorLogins.Count != 0) return null;
        var folder = path[..(path.LastIndexOf('/') + 1)];
        var catalogKey = new DocumentIdentity.Path(StorageIds.PathKey(folder + "Open Notebook.onetoc2"));
        var index = await provider.Documents.FindAsync(catalogKey, ct);
        if (index is null || !OwnsIndex(index)) return null;

        OneNoteOnlineStore section;
        SaveOperationIdentity identity;
        string digest;
        try
        {
            var graph = OneNoteOnlineChanges.CreateSection(put, package.DataElements, provider.Limits.GraphTraversalLimits());
            section = OneNoteOnlineStore.Read(graph, OneNoteOnlineReadProfile.OneDrive);
            if (section.Header.NameCrc != OneNoteOnlineFactory.SectionNameCrc(path[folder.Length..])) return null;
            (identity, digest) = OneNoteOperation(1, put, package);
        }
        catch (Exception ex) when (ex is InvalidDataException or ArgumentException or OverflowException or
            EndOfStreamException or NotSupportedException)
        {
            return null;
        }

        OneNoteOnlineStore notebook;
        try { notebook = await ReadOneNoteFileAsync(new DocumentIdentity.Resource(index.ResourceId), null, actor, ct); }
        catch (Exception ex) when (ex is KeyNotFoundException or UnauthorizedAccessException) { return null; }
        if (notebook.Kind != OneNoteOnlineKind.TableOfContents ||
            notebook.Header.FileId != section.Header.AncestorFileId ||
            notebook.Header.FileId == section.Header.FileId) return null;

        // A section has separate grants. Never inherit reader or writer grants
        // from the notebook. Recheck the index after reading both graphs.
        var latest = await provider.Documents.FindAsync(catalogKey, ct);
        if (latest is null || latest.ResourceId != index.ResourceId || latest.LifecycleGeneration != index.LifecycleGeneration ||
            !MatchesPackageRevision(index.Package, latest) || !OwnsIndex(latest)) return null;
        var id = InitialSectionResourceId(StorageIds.PathKey(path), digest);
        var escaped = string.Join('/', path.Split('/').Select(Uri.EscapeDataString));
        var head = await CreateAsync(id, escaped, OneNoteOnlinePackage.Encode(section.Graph), actor, ct);
        if (head is null) return null;
        try { return AcceptOneNote(head, section, operation.RequestId, package, identity.OperationKey, false); }
        catch (Exception ex) when (AcceptedSaveException.CanWrap(ex))
        {
            throw AcceptedSaveException.Wrap([new(id, head.ContentVersion, head.Package, identity.OperationKey, false)
                { LifecycleGeneration = head.LifecycleGeneration }], ex);
        }

        bool OwnsIndex(DocumentHead document) => document.Package.IsOneNoteOnline &&
            document.Package.HostFileExtension == ".onetoc2" && document.Security.Owner == actor.Identity.Subject &&
            Access(actor, document).HasFlag(DocumentAccess.Read | DocumentAccess.Write);
    }
}
