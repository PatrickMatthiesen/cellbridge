using System.Collections.Immutable;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

public sealed partial class CellBridgeDocumentService
{
    private async ValueTask<CellExecution> QueryPartitionAsync(Guid id, DocumentPartitionKind kind,
        FsshttpbCellSubRequest operation, CellBridgeActor actor, DocumentHead state, DocumentPackage? expectedPackage,
        bool includeKnownIndex, CancellationToken cancellationToken, QueryResponseSpool? querySpool)
    {
        var request = operation.Data as QueryChangesSubRequestData;
        ulong? revisionNumber = null;
        if (request?.Version is { } version)
        {
            if (!OfficeHistoryVersion.TryRead(version, out var major, out var minor) || minor != 0)
                return new(FileQueryResponseBuilder.Unsupported(operation.RequestId), await CurrentAsync(id, cancellationToken));
            // MS-FSSHTTPB 2.2.2.1.3 defines 0.0 as current. Published Office
            // version N.0 selects the same immutable revision as GetVersions.
            if (major != 0)
                revisionNumber = major;
        }
        var unsupportedControls = !FileQueryResponseBuilder.SupportsControls(request);
        if (kind == DocumentPartitionKind.FileContents && state.Package.IsOneNoteOnline)
        {
            if (unsupportedControls) return new(FileQueryResponseBuilder.Unsupported(operation.RequestId), state);
            try { return await QueryOneNoteAsync(id, operation, actor, expectedPackage, revisionNumber, includeKnownIndex, cancellationToken, querySpool); }
            catch (KeyNotFoundException) when (revisionNumber.HasValue) { return await MissingRevisionAsync(); }
        }
        if (kind == DocumentPartitionKind.EditorsTable)
        {
            if (revisionNumber is { } number)
            {
                try { await GetRevisionAsync(id, number, actor, cancellationToken); }
                catch (KeyNotFoundException) { return await MissingRevisionAsync(); }
            }
            var controls = await provider.Documents.ReadControlAsync(id, cancellationToken) ?? throw MissingDocument();
            Demand(actor, controls.Head, DocumentAccess.Read);
            if (controls.Editors.Any(editor => editor.ExpiresUtc <= controls.UtcNow))
            {
                var expired = await provider.Documents.ExecuteControlAsync(
                    new DocumentControlCommand.ExpireEditors(id, Admission(actor, controls.Head)), cancellationToken);
                controls = expired.Current;
                Demand(actor, controls.Head, DocumentAccess.Read);
            }
            querySpool?.Observe(controls.Head);
            if (unsupportedControls)
                return new(FileQueryResponseBuilder.Unsupported(operation.RequestId), controls.Head);
            var document = StoredDocument.RestoreControl(controls);
            var editors = document.EditorsTablePartition;
            return new(ShapeGeneratedPartition(EditorsQuery(document, editors, operation.RequestId, controls.Head), editors,
                operation, includeKnownIndex), controls.Head);
        }
        var isScoped = FileQueryResponseBuilder.IsScoped(request);
        var read = await provider.Documents.ReadPartitionAsync(id,
            new((int)kind)
            {
                RevisionNumber = revisionNumber,
                IncludeCatalog = !unsupportedControls,
                IncludeBindings = !unsupportedControls && isScoped,
                IncludeMappings = !unsupportedControls,
            }, cancellationToken);
        if (read is null)
        {
            if (revisionNumber is not null) return await MissingRevisionAsync();
            throw MissingDocument();
        }
        if (read.Current.IsDeleted) throw MissingDocument();
        Demand(actor, read.Current, DocumentAccess.Read);
        querySpool?.Observe(read.Current);
        // A host-managed save can race a replacement between query pages. Check
        // the authorized snapshot before following the old cell or reading payloads.
        if (expectedPackage is not null && (!MatchesPackageRevision(expectedPackage, read.Current) ||
            read.Partition.StorageIndex != expectedPackage.Root.StorageIndex))
            return Wrap(Failure(operation.RequestId, CellErrorCode.CoherencyFailure,
                "The selected file version changed.", RequestTypes.QueryChanges), read.Current);
        if (unsupportedControls)
            return new(FileQueryResponseBuilder.Unsupported(operation.RequestId), read.Current);
        var partition = read.Partition;
        if (partition.StorageIndex is null)
        {
            var generated = new DocumentPartition(partition);
            var generatedResponse = StorageManifestBuilder.BuildStorageIndexOnlyQueryChangesResponse(operation.RequestId,
                new ExGuid(1, generated.ProtocolIdentity.SerialGuid), generated.KnowledgeSequence,
                emitNullManifestMapping: true, includeCellKnowledge: true,
                waterlineCellStorage: generated.FssHttpBIdentity.CellId.ShortId);
            return new(ShapeGeneratedPartition(generatedResponse, generated, operation, includeKnownIndex), read.Current);
        }
        var scope = new IndexedGraphScope(id, read.Current.LifecycleGeneration, (int)kind);
        var indexId = partition.StorageIndex ?? throw new StorageCorruptionException("Missing selected storage index.");
        var indexSerial = partition.StorageIndexSerial ?? throw new StorageCorruptionException("Missing server index serial.");
        var mappings = read.Mappings;
        var index = new DataElement(DataElementType.StorageIndexDataElementData, StorageIds.Restore(indexId),
            new(indexSerial.Guid, indexSerial.Value));
        byte[] SerializeIndex() => index.Data ??= StorageIndexPatch.Serialize(mappings.Select(RestoreMapping));
        var loaded = new Dictionary<ExtendedId, DataElement>();
        // A whole-partition query reads only the file manifest before selection.
        // A scoped closure can dereference many elements and needs random access.
        var descriptors = isScoped ? read.Elements.ToDictionary(element => element.Id) : null;
        var mappingLookup = new Dictionary<IndexedMappingKey, IndexedStorageMapping>(mappings.Length);
        var indexMappingSerials = new List<SerialNumber>(mappings.Length);
        IndexedCellId? firstCell = null;
        foreach (var mapping in mappings)
        {
            if (mapping.Scope != scope || !mappingLookup.TryAdd(mapping.Key, mapping))
                throw new StorageCorruptionException("Invalid or duplicate storage-index mapping.");
            if (mapping.Serial.Guid != Guid.Empty)
                indexMappingSerials.Add(new(mapping.Serial.Guid, mapping.Serial.Value));
            if (mapping.Key.Kind == IndexedMappingKind.Cell && !IsNull(mapping.Target))
                firstCell ??= mapping.Key.Cell ?? throw new StorageCorruptionException("Missing cell mapping identity.");
        }

        CellId cell;
        if (kind == DocumentPartitionKind.FileContents)
        {
            if (!mappingLookup.TryGetValue(new(IndexedMappingKind.Manifest), out var manifest) || IsNull(manifest.Target))
                throw new StorageCorruptionException("Missing file storage manifest.");
            var storage = IndexedGraphRecords.ReadStorageManifest(await ReadElement(scope, manifest.Target, cancellationToken));
            if (storage.Schema != StorageManifestBuilder.StorageManifestSchemaGuid)
                throw new InvalidDataException($"Unexpected storage-manifest schema GUID {storage.Schema}.");
            // ReadStorageManifest rejects duplicate root identifiers.
            cell = storage.Roots.SingleOrDefault(root => root.Root.Value == 2 &&
                root.Root.Guid == StorageManifestBuilder.RootExtendedGuid)?.Cell
                ?? throw new InvalidDataException("Storage manifest does not contain its fixed file root.");
            if (!mappingLookup.ContainsKey(new(IndexedMappingKind.Cell, Cell: IndexedDocumentGraph.Capture(cell))))
                throw new InvalidDataException("Selected index does not map its file root cell.");
        }
        else
        {
            cell = new CellId(StorageIds.Restore(firstCell?.LongId ?? partition.Identity.CellLong),
                StorageIds.Restore(firstCell?.ShortId ?? partition.Identity.CellShort));
        }
        IReadOnlySet<ExGuid>? required = null;
        if (isScoped)
        {
            cell = request!.CellId!;
            var indexedCell = IndexedDocumentGraph.Capture(cell);
            if (!mappingLookup.TryGetValue(new(IndexedMappingKind.Cell, Cell: indexedCell), out var scopedCellMapping) ||
                IsNull(scopedCellMapping.Target))
                return new(FileQueryResponseBuilder.Unsupported(operation.RequestId), read.Current);
            var revisionId = IndexedDocumentGraph.Capture(IndexedGraphRecords.ReadCellRevision(
                await ReadElement(scope, scopedCellMapping.Target, cancellationToken)));
            var revisionMapping = mappingLookup.GetValueOrDefault(new(IndexedMappingKind.Revision, Revision: revisionId))
                ?? throw new StorageCorruptionException("Missing selected revision mapping.");
            var revision = await provider.Documents.ReadRevisionAsync(scope, revisionMapping.Target, cancellationToken)
                ?? throw new StorageCorruptionException("Missing selected revision manifest.");
            var selected = new IndexedResolvedCell(scope, indexedCell, revisionId, revision.Roots,
                read.Bindings.Where(binding => binding.Key.Cell == indexedCell).ToImmutableArray());
            // Save preparation can reuse a resolved base past the generic parser's
            // default depth. Each distinct ancestor needs a catalog element, so the
            // coherent catalog bounds this iterative walk without a second policy cap.
            var queryLimits = provider.Limits.GraphTraversalLimits() with { MaxRevisionDepth = Math.Max(1, read.Elements.Length) };
            // Prefetch only the exact revision's declared groups. The closure resolves
            // ancestors and referenced cells as needed with the original traversal limits.
            IReadOnlyDictionary<ExtendedId, ImmutableArray<IndexedObjectDefinition>>? groups = null;
            if (provider.Documents is IIndexedGroupBatchSource batchSource &&
                revision.Scope == scope && revision.ElementId == revisionMapping.Target && revision.RevisionId == revisionId &&
                revision.ObjectGroups.Length > 1 && revision.ObjectGroups.Length <= queryLimits.MaxReferenceVisits)
                groups = await batchSource.ReadGroupsAsync(scope, revision.ObjectGroups, cancellationToken);
            var scopedSource = new ScopedMappingSource(provider.Documents, scope, indexId, mappingLookup,
                revisionMapping.Target, revision, groups);
            required = (await IndexedDocumentGraph.RequiredElementsAsync(scope, indexId, selected, scopedSource,
                ReadElement, queryLimits, cancellationToken))
                .Select(StorageIds.Restore).ToHashSet();
        }
        bool hasMaxDataElements = request?.MaxDataElements is > 0;
        if (hasMaxDataElements) SerializeIndex();
        var metadata = new DataElement[read.Elements.Length + 1];
        Dictionary<ExGuid, long>? payloadLengths = hasMaxDataElements ? new(read.Elements.Length) : null;
        for (int i = 0; i < read.Elements.Length; i++)
        {
            var element = read.Elements[i];
            var elementId = StorageIds.Restore(element.Id);
            metadata[i] = new((DataElementType)element.Type, elementId, new(element.Serial.Guid, element.Serial.Value));
            payloadLengths?.Add(elementId, element.Payload.Length);
        }
        metadata[^1] = index;
        var mappingSerials = new Dictionary<ExGuid, IReadOnlyList<SerialNumber>>(1)
        { [index.DataElementExtendedGuid] = indexMappingSerials };
        var selection = FileQueryResponseBuilder.Select(metadata, index.DataElementExtendedGuid, cell, partition.Knowledge,
            request, mappingSerials, required, StorageIds.Restore(partition.Identity.CellShort), payloadLengths,
            includeKnownIndex);
        if (selection.Error is { } selectionError)
            return new(FileQueryResponseBuilder.Unsupported(operation.RequestId, selectionError), read.Current);
        IReadOnlyList<DataElement> payloads;
        if (selection.PayloadIds.Count == 0)
        {
            payloads = [];
        }
        else if (selection.PayloadIds.Count == 1 && selection.PayloadIds.Contains(index.DataElementExtendedGuid))
        {
            SerializeIndex();
            payloads = [index];
        }
        else
        {
            var selectedElements = new List<DataElement>(selection.PayloadIds.Count);
            List<int>? unloaded = null;
            List<(DataElement Element, ContentHandle Handle)>? staged = null;
            for (int i = 0; i < read.Elements.Length; i++)
            {
                if (!selection.PayloadIds.Contains(metadata[i].DataElementExtendedGuid)) continue;
                var element = read.Elements[i];
                if (loaded.TryGetValue(element.Id, out var existing))
                    selectedElements.Add(existing);
                else
                {
                    if (querySpool is null)
                        (unloaded ??= new(selection.PayloadIds.Count)).Add(i);
                    else
                        (staged ??= new(selection.PayloadIds.Count)).Add((metadata[i], element.Payload));
                    selectedElements.Add(metadata[i]);
                }
            }
            if (staged is not null)
                await querySpool!.StageAsync(provider.Content, staged, provider.Limits.MaxObjectBytes, cancellationToken);
            if (unloaded is not null)
            {
                var bytes = await provider.Content.ReadManyVerifiedAsync(
                    unloaded.Select(i => read.Elements[i].Payload), provider.Limits.MaxObjectBytes, cancellationToken);
                for (int i = 0; i < unloaded.Count; i++)
                {
                    int idx = unloaded[i];
                    metadata[idx].Data = bytes[read.Elements[idx].Payload.Key];
                }
            }
            if (selection.PayloadIds.Contains(index.DataElementExtendedGuid))
            {
                SerializeIndex();
                selectedElements.Add(index);
            }
            payloads = selectedElements;
        }
        var response = FileQueryResponseBuilder.Build(operation.RequestId, selection, payloads, request);
        // HTTP revalidates the query identity after the entire SOAP batch has
        // finished reading storage. Direct execution returns the typed payload here.
        if (querySpool is null)
        {
            var current = await CurrentAsync(id, cancellationToken);
            Demand(actor, current, DocumentAccess.Read);
            if (current.LifecycleGeneration != read.Current.LifecycleGeneration)
                throw new UnauthorizedAccessException("The document lifecycle changed.");
        }
        return new(response, read.Current);

        async ValueTask<CellExecution> MissingRevisionAsync()
        {
            var head = await CurrentAsync(id, cancellationToken);
            Demand(actor, head, DocumentAccess.Read);
            return new(new FsshttpbResponse { SubResponses = { new() {
                RequestId = operation.RequestId, RequestType = RequestTypes.QueryChanges, Status = true,
                Error = new ResponseError(ErrorType.Cell, (ulong)CellErrorCode.RevisionIDNotFound,
                    "The selected document revision does not exist.") } } }, head);
        }

        async ValueTask<DataElement> ReadElement(IndexedGraphScope selectedScope, ExtendedId elementId, CancellationToken ct)
        {
            if (selectedScope != scope) throw new StorageCorruptionException("Cross-document graph reference.");
            if (elementId == indexId) { SerializeIndex(); return index; }
            if (loaded.TryGetValue(elementId, out var cached)) return querySpool?.Materialize(cached) ?? cached;
            var element = descriptors is null
                ? read.Elements.FirstOrDefault(e => e.Id == elementId)
                : descriptors.GetValueOrDefault(elementId);
            element ??= (await provider.Documents.ReadElementsAsync(scope, [elementId], ct)).SingleOrDefault()
                    ?? throw new StorageCorruptionException("Missing selected graph element.");
            var value = new DataElement((DataElementType)element.Type, StorageIds.Restore(element.Id),
                new(element.Serial.Guid, element.Serial.Value));
            if (querySpool is not null)
            {
                var wrapper = await querySpool.ReadWrapperAsync(provider.Content, value, element.Payload,
                    provider.Limits.MaxObjectBytes, ct);
                loaded.Add(elementId, value);
                return wrapper;
            }
            value.Data = await provider.Content.ReadVerifiedAsync(element.Payload, provider.Limits.MaxObjectBytes, ct);
            loaded.Add(elementId, value);
            return value;
        }
    }

    private sealed class ScopedMappingSource(IIndexedGraphSource inner, IndexedGraphScope scope, ExtendedId storageIndex,
        Dictionary<IndexedMappingKey, IndexedStorageMapping> mappings, ExtendedId revisionElement,
        IndexedRevisionManifest revision, IReadOnlyDictionary<ExtendedId, ImmutableArray<IndexedObjectDefinition>>? groups) : IIndexedGraphSource
    {
        public ValueTask<IndexedStorageMapping?> FindMappingAsync(IndexedGraphScope requestedScope,
            ExtendedId requestedIndex, IndexedMappingKey key, CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (requestedScope != scope || requestedIndex != storageIndex)
                throw new StorageCorruptionException("Query mapping is outside the selected partition.");
            var mapping = mappings.GetValueOrDefault(key);
            // Relational intervals can start at an older index. Match FindMappingAsync
            // by returning the mapping as seen at the selected logical root.
            if (mapping is not null && mapping.StorageIndex != storageIndex)
                mapping = mapping with { StorageIndex = storageIndex };
            return ValueTask.FromResult(mapping);
        }

        public ValueTask<IndexedRevisionManifest?> ReadRevisionAsync(IndexedGraphScope requestedScope,
            ExtendedId manifest, CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            return requestedScope == scope && manifest == revisionElement ? ValueTask.FromResult<IndexedRevisionManifest?>(revision)
                : inner.ReadRevisionAsync(requestedScope, manifest, cancellationToken);
        }

        public ValueTask<ImmutableArray<IndexedObjectDefinition>> ReadGroupAsync(IndexedGraphScope requestedScope,
            ExtendedId group, CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            return requestedScope == scope && groups is not null && groups.TryGetValue(group, out var objects)
                ? ValueTask.FromResult(objects) : inner.ReadGroupAsync(requestedScope, group, cancellationToken);
        }
    }

    private static StorageIndexMapping RestoreMapping(IndexedStorageMapping mapping) => new(
        mapping.Key.Kind == IndexedMappingKind.Manifest ? StreamObjectTypeHeaderStart.StorageIndexManifestMapping :
        mapping.Key.Kind == IndexedMappingKind.Cell ? StreamObjectTypeHeaderStart.StorageIndexCellMapping : StreamObjectTypeHeaderStart.StorageIndexRevisionMapping,
        mapping.Key.Revision is { } revision ? StorageIds.Restore(revision) : null,
        mapping.Key.Cell is { } cell ? new(StorageIds.Restore(cell.LongId), StorageIds.Restore(cell.ShortId)) : null,
        StorageIds.Restore(mapping.Target), new(mapping.Serial.Guid, mapping.Serial.Value));
    private static bool IsNull(ExtendedId id) => id.Guid == Guid.Empty && id.Value == 0;

    private FsshttpbResponse EditorsQuery(StoredDocument document, DocumentPartition partition, ulong requestId, DocumentHead state) =>
        EditorsTablePartitionBuilder.BuildSharePointV13QueryChangesResponse(requestId,
            document.Sessions.Select(session => new EditorsTableEditor(session.ClientId.ToString("B"), session.ExpiresUtc.Ticks,
                session.Owner?.DisplayName ?? session.UserName, session.Owner?.Login ?? session.UserName,
                SipAddress: session.Owner?.SipAddress, EmailAddress: session.Owner?.EmailAddress,
                HasEditorPermission: session.AsEditor && session.Owner is not null &&
                    (_externalAuthorization is not null || Access(new(session.Owner), state).HasFlag(DocumentAccess.Write)),
                Metadata: session.GetEditorsTableMetadata())),
            partition.FssHttpBIdentity.CellId, partition.FssHttpBIdentity.SerialGuid, partition.KnowledgeSequence);
}
