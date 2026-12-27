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

    private sealed record OneNoteWrite(string Digest, long Coordination);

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
            var incoming = IndexedPartitionSavePreparer.Identify(initial.LifecycleGeneration, 0,
                new(RequestTypes.PutChanges) { Data = put }, upload);
            identity = new(initial.LifecycleGeneration, SaveOperationFamily.WholeFile, 0, "onenote:" + incoming.Operation.OperationKey);
            var fields = new BinaryWriterEx();
            put.Serialize(fields);
            fields.WriteBytes(Encoding.ASCII.GetBytes(incoming.Digest));
            digest = Convert.ToHexStringLower(SHA256.HashData(fields.ToArray()));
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
        var current = await OneNoteOnlinePackage.ReadAsync(opened.Content, selected.Package.HostFileExtension!, provider.Limits, ct);
        var keys = upload.DataElements.Select(e => e.DataElementExtendedGuid).ToHashSet();
        if (prior.Receipt is not null)
            return Accepted(selected, current, true);

        OneNoteOnlineStore candidate;
        try
        {
            var graph = OneNoteOnlineChanges.Apply(current.Graph, put, upload.DataElements);
            candidate = OneNoteOnlineStore.Read(graph, OneNoteOnlineReadProfile.OneDrive);
        }
        catch (OneNoteOnlineCoherencyException) { return Conflict(selected); }
        catch (NotSupportedException) { return Unsupported(); }
        catch (Exception ex) when (ex is InvalidDataException or ArgumentException or OverflowException or EndOfStreamException)
        {
            return Invalid();
        }

        var bytes = OneNoteOnlinePackage.Encode(candidate.Graph);
        using var content = new MemoryStream(bytes, writable: false);
        WholeFileSaveResult saved;
        try
        {
            saved = await SaveWholeFileCoreAsync(id, content, identity.OperationKey, actor,
                (selected.LifecycleGeneration, selected.LatestRevisionNumber), null, ct,
                new(digest, selected.CoordinationGeneration));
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
                candidate = await OneNoteOnlinePackage.ReadAsync(committed, latest.Package.HostFileExtension!,
                    provider.Limits, CancellationToken.None);
            }
            return Accepted(latest, candidate, saved.IsReplay);
        }
        catch (Exception ex) when (AcceptedSaveException.CanWrap(ex))
        {
            throw AcceptedSaveException.Wrap([accepted], ex);
        }

        CellExecution Accepted(DocumentHead head, OneNoteOnlineStore store, bool replay)
        {
            var graph = store.Graph;
            var elements = graph.Elements;
            var admitted = elements.Where(e => keys.Contains(e.DataElementExtendedGuid)).ToList();
            var ack = new PutChangesSubResponseData
            {
                PutChangesResponse = new PutChangesResponse { AppliedStorageIndexID = ExGuid.Null },
                SerialNumberReassignAllBytes = PutChangesSerialReassignments.Serialize(admitted),
                KnowledgeBytes = BinaryKnowledgeBuilder.FromElements(elements, store.DataCell.ShortId, 0,
                    mappingSerials: graph.MappingSerials[graph.StorageIndex]),
            };
            return Wrap(new() { RequestId = requestId, RequestType = RequestTypes.PutChanges, Data = ack }, head)
                with { AcceptedSaves = [new(id, head.ContentVersion, head.Package, identity.OperationKey, replay)
                    { LifecycleGeneration = head.LifecycleGeneration }] };
        }

        CellExecution Unsupported() => Wrap(Failure(requestId, CellErrorCode.RequestNotSupported,
            "The requested OneNote update is unsupported."), initial);
        CellExecution Invalid() => Wrap(Failure(requestId, CellErrorCode.InvalidObject,
            "The OneNote update is invalid."), initial);
        CellExecution Conflict(DocumentHead head) => Wrap(Failure(requestId, CellErrorCode.CoherencyFailure,
            "The selected notebook file changed."), head);
    }
}
