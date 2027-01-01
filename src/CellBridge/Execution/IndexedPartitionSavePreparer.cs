using CellBridge.Diagnostics;
using System.Collections.Immutable;
using System.Security.Cryptography;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

public sealed record IndexedPreparedSave(FsshttpbResponse Response, PreparedDocumentPublication? Publication = null,
    string? ErrorCode = null)
{
    // The executing request owns the staged elements until publication. Open only
    // the changed ZIP entries needed to describe this edit to active Excel peers.
    internal Func<ChunkMapStream>? OpenWorkbook { get; init; }
}

/// <summary>Trusted host write identity, supplied by whole-file and restore entry points.</summary>
public sealed record DocumentWriteContext(SaveOperationIdentity Operation, string Digest, string? HostLockToken = null)
{
    public ulong? ExpectedRevisionNumber { get; init; }
}

/// <summary>Prepares one typed publication from current bindings and targeted immutable graph reads.</summary>
public static class IndexedPartitionSavePreparer
{
    public static (SaveOperationIdentity Operation, string Digest) Identify(long lifecycle, int partitionKind,
        FsshttpbCellSubRequest operation, DataElementPackage package)
    {
        if (operation.Data is not PutChangesSubRequestData put) throw new InvalidDataException("Expected PutChanges data.");
        return Identify(lifecycle, partitionKind, put, IndexElements(package, copy: false));
    }

    private static (SaveOperationIdentity Operation, string Digest) Identify(long lifecycle, int partitionKind,
        PutChangesSubRequestData put, IReadOnlyDictionary<ExtendedId, DataElement> elements)
    {
        var key = (partitionKind == 1 ? "metadata:" : "") + $"{put.StorageIndex.Value}:{put.StorageIndex.Guid:D}";
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        var writer = new BinaryWriterEx();
        put.StorageIndex.Serialize(writer); put.ExpectedStorageIndex.Serialize(writer);
        writer.WriteByte((byte)(put.Flags & 1)); writer.WriteUInt16((ushort)(put.AdditionalFlagsBits & 7));
        hash.AppendData(writer.ToArray());
        foreach (var element in elements.Values.OrderBy(element => element.DataElementExtendedGuid.Guid)
                     .ThenBy(element => element.DataElementExtendedGuid.Value))
        {
            writer = new(); element.DataElementExtendedGuid.Serialize(writer);
            writer.WriteUInt32((uint)element.DataElementType); element.SerialNumber.Serialize(writer);
            writer.WriteUInt64((ulong)element.Data!.LongLength);
            hash.AppendData(writer.ToArray()); hash.AppendData(element.Data);
        }
        return (new(lifecycle, SaveOperationFamily.Protocol, partitionKind, key), Convert.ToHexStringLower(hash.GetHashAndReset()));
    }

    // The request bytes and the proof computed from them stay together across preparation attempts.
    internal sealed class OwnedRequest
    {
        private readonly FsshttpbCellSubRequest operation;
        private readonly ProtocolSnapshot snapshot;

        internal OwnedRequest(IndexedGraphScope scope, ulong requestId, PutChangesSubRequestData put,
            DataElementPackage package, bool ownsPackage)
        {
            // Capture the PutChanges fields used by identity and preparation along with the payloads.
            var ownedPut = new PutChangesSubRequestData
            {
                StorageIndex = new(put.StorageIndex.Value, put.StorageIndex.Guid),
                ExpectedStorageIndex = new(put.ExpectedStorageIndex.Value, put.ExpectedStorageIndex.Guid),
                Flags = put.Flags,
                AdditionalFlagsBits = put.AdditionalFlagsBits,
            };
            operation = new(RequestTypes.PutChanges) { RequestId = requestId, Data = ownedPut };
            var elements = IndexElements(package, copy: !ownsPackage);
            elements.TryGetValue(IndexedDocumentGraph.Capture(ownedPut.StorageIndex), out var proposed);
            var updates = proposed?.DataElementType == DataElementType.StorageIndexDataElementData
                ? StorageIndexPatch.Read(proposed) : null;
            snapshot = new(scope, elements, Identify(scope.LifecycleGeneration, scope.TargetPartition, ownedPut, elements), updates);
        }

        internal (SaveOperationIdentity Operation, string Digest) Identity => snapshot.Identity;

        internal (ImmutableArray<IndexedMappingKey> Keys, SaveGraphReadRequest Graph) ReadGraphRequest()
        {
            var updates = snapshot.Updates ?? [];
            var keys = updates.Select(Key).ToImmutableArray();
            if (snapshot.Scope.TargetPartition == 0 && snapshot.Updates is not null && !keys.Any(key => key.Kind == IndexedMappingKind.Manifest))
                keys = keys.Add(new(IndexedMappingKind.Manifest));
            var graph = new SaveGraphReadRequest(snapshot.Elements.Keys.ToImmutableArray(),
                updates.Where(mapping => !mapping.Serial.IsNull)
                    .Select(mapping => new SerialId(mapping.Serial.Guid, mapping.Serial.Value)).Distinct().ToImmutableArray());
            return (keys, graph);
        }

        internal ValueTask<IndexedPreparedSave> PrepareAsync(SavePreparationRead preparation,
            DocumentActorAdmission admission, IReadOnlyDictionary<string, string> attributes, IIndexedSaveSource source,
            IContentStore content, StorageLimits limits, CancellationToken cancellationToken,
            Func<DataElementPackage?, bool> canAppend, bool collectCollaborationIds = false) =>
            PrepareCoreAsync(preparation, operation, null, admission, attributes, source, content, limits,
                cancellationToken, null, canAppend, snapshot, collectCollaborationIds: collectCollaborationIds);
    }

    private sealed record ProtocolSnapshot(IndexedGraphScope Scope, IReadOnlyDictionary<ExtendedId, DataElement> Elements,
        (SaveOperationIdentity Operation, string Digest) Identity, IReadOnlyList<StorageIndexMapping>? Updates)
    {
        internal Dictionary<ExtendedId, PreparedContent> Payloads { get; } = new(Elements.Count);
    }

    public static ValueTask<IndexedPreparedSave> PrepareAsync(SavePreparationRead preparation,
        FsshttpbCellSubRequest operation, DataElementPackage package, DocumentActorAdmission admission,
        IReadOnlyDictionary<string, string> attributes, IIndexedSaveSource source, IContentStore content,
        StorageLimits limits, CancellationToken cancellationToken = default, DocumentWriteContext? writeContext = null,
        Func<DataElementPackage?, bool>? canAppend = null) =>
        PrepareCoreAsync(preparation, operation, package, admission, attributes, source, content, limits,
            cancellationToken, writeContext, canAppend, null);

    // Only the whole-file builder owns the complete validated input and the private
    // graph it creates from that input. Never trust a public write context as proof.
    internal readonly record struct ValidatedWholeFile(string Path, long Length, string? Sha256,
        OfficePackageValidation.ValidatedDocumentResult? ValidatedZip,
        string? PackageDigest = null, ValidatedZipIndex? ReuseIndex = null)
    {
        internal StreamedFileGroups? Streamed { get; init; }
        internal bool CheckPendingRoom { get; init; }
    }

    internal static async ValueTask CheckPendingAsync(ICollaborationRepository? rooms, Guid resourceId, CancellationToken ct)
    {
        if (rooms is not null && await rooms.ReadPendingCollaborationAsync(resourceId, ct) is { State.Pending: true })
            throw new WholeFileSaveConflictException("The document has pending collaboration edits.");
    }

    internal static ValueTask<IndexedPreparedSave> PrepareWholeFileAsync(SavePreparationRead preparation,
        FsshttpbCellSubRequest operation, DataElementPackage package, DocumentActorAdmission admission,
        IIndexedSaveSource source, IContentStore content, StorageLimits limits, CancellationToken cancellationToken,
        DocumentWriteContext writeContext, ValidatedWholeFile validatedFile) =>
        PrepareCoreAsync(preparation, operation, package, admission, ImmutableDictionary<string, string>.Empty,
            source, content, limits, cancellationToken, writeContext, null, null, validatedFile);

    // Restore selects and verifies the historical package before preparing its graph.
    internal static ValueTask<IndexedPreparedSave> PrepareRestoreAsync(SavePreparationRead preparation,
        FsshttpbCellSubRequest operation, DataElementPackage package, DocumentActorAdmission admission,
        IReadOnlyDictionary<string, string> attributes, IIndexedSaveSource source, IContentStore content,
        StorageLimits limits, CancellationToken cancellationToken, DocumentWriteContext writeContext,
        DocumentPackage historicalPackage) =>
        PrepareCoreAsync(preparation, operation, package, admission, attributes, source, content, limits,
            cancellationToken, writeContext, null, null, historicalPackage: historicalPackage);

    private static async ValueTask<IndexedPreparedSave> PrepareCoreAsync(SavePreparationRead preparation,
        FsshttpbCellSubRequest operation, DataElementPackage? package, DocumentActorAdmission admission,
        IReadOnlyDictionary<string, string> attributes, IIndexedSaveSource source, IContentStore content,
        StorageLimits limits, CancellationToken cancellationToken, DocumentWriteContext? writeContext,
        Func<DataElementPackage?, bool>? canAppend, ProtocolSnapshot? snapshot, ValidatedWholeFile? validatedFile = null,
        DocumentPackage? historicalPackage = null, bool collectCollaborationIds = false)
    {
        using var timing = CellBridgeMetrics.Measure(CellBridgePhase.GraphPreparation);
        var control = preparation.Control;
        var before = preparation.Partition.Partition;
        var head = control.Head;
        if (before.Kind is not (0 or 1) || operation.Data is not PutChangesSubRequestData put || put.StorageIndex.IsNull ||
            (put.Flags & ~0x79) != 0 || (put.AdditionalFlagsBits & 0x38) != 0 ||
            before.Kind != 0 && CellSubRequestDataValidation.TryGetBoolean(attributes, "Coalesce", out bool coalesce) && coalesce)
            return Reject(operation.RequestId, CellErrorCode.RequestNotSupported, "Only complete file and application metadata uploads are supported.");
        var hostExtension = before.Kind == 0 ? HostFileValidation.ExtensionForPath(head.Path) : null;
        if (before.Kind == 0 && head.Package.HostFileExtension is { } storedExtension && storedExtension != hostExtension)
            throw new StorageCorruptionException("The standalone host file does not match the document path.");
        if (hostExtension is not null && validatedFile is null && historicalPackage is null)
            return Reject(operation.RequestId, CellErrorCode.RequestNotSupported, "Standalone host files require a whole-file save.");
        var writeError = writeContext?.Operation.Family == SaveOperationFamily.WholeFile
            ? DocumentControlReducer.ValidateWholeFile(control, admission, writeContext.HostLockToken,
                writeContext.ExpectedRevisionNumber)
            : DocumentControlReducer.ValidateWrite(control, admission, attributes);
        if (writeError is { } lockError)
            return new(new(), ErrorCode: lockError);
        try
        {
            limits.Validate();
            var scope = new IndexedGraphScope(head.ResourceId, head.LifecycleGeneration, before.Kind);
            if (snapshot is not null && snapshot.Scope != scope)
                return Reject(operation.RequestId, CellErrorCode.CoherencyFailure, "The save scope changed.");
            var incoming = snapshot?.Elements ?? IndexElements(package!, copy: validatedFile is null);
            if (incoming.Values.Any(element => element.DataElementType is not (DataElementType.StorageIndexDataElementData or
                DataElementType.StorageManifestDataElementData or DataElementType.CellManifestDataElementData or
                DataElementType.RevisionManifestDataElementData or DataElementType.ObjectGroupDataElementData or
                DataElementType.ObjectDataBLOBDataElementData)))
                return Reject(operation.RequestId, CellErrorCode.RequestNotSupported, "Partial or unknown graph elements are not supported.");
            var identity = writeContext is null
                ? snapshot?.Identity ?? Identify(head.LifecycleGeneration, before.Kind, put, incoming)
                : (Operation: writeContext.Operation, Digest: writeContext.Digest);
            if (identity.Operation.LifecycleGeneration != head.LifecycleGeneration || identity.Operation.Family != SaveOperationFamily.Restore && identity.Operation.PartitionKind != before.Kind)
                throw new ArgumentException("The trusted write identity belongs to another document incarnation or partition.");
            var graphRead = preparation.Graph;
            var currentGroupIds = preparation.Partition.Bindings.Select(binding => binding.GroupElement);
            var currentSource = new PreparedGraphSource(scope, before.StorageIndex, preparation.Partition.Mappings,
                source, graphRead, currentGroupIds, preparation.PreparedMappingKeys);
            var streamed = validatedFile?.Streamed;
            var descriptors = graphRead?.SubmittedElements ??
                await source.ReadElementsAsync(scope, incoming.Keys.ToArray(), cancellationToken);
            var existing = descriptors.ToDictionary(element => element.Id);
            if (streamed is not null)
            {
                var ids = streamed.Elements.Select(group => group.Id).ToArray();
                foreach (var old in await source.ReadElementsAsync(scope, ids, cancellationToken))
                    existing.Add(old.Id, old);
            }
            var knownDescriptors = MergeKnownElements(descriptors, graphRead?.CurrentElements ?? []);
            if (!incoming.TryGetValue(IndexedDocumentGraph.Capture(put.StorageIndex), out var proposed))
                return Reject(operation.RequestId, CellErrorCode.ReferencedDataElementNotFound, "Missing uploaded storage index.");
            var rawUpdates = snapshot?.Updates ?? StorageIndexPatch.Read(proposed);
            var currentMappings = new List<StorageIndexMapping>();
            var currentByKey = new Dictionary<IndexedMappingKey, IndexedStorageMapping>();
            foreach (var update in rawUpdates)
                if (before.StorageIndex is { } currentIndex &&
                    await currentSource.FindMappingAsync(scope, currentIndex, Key(update), cancellationToken) is { } current)
                {
                    currentByKey.Add(current.Key, current);
                    currentMappings.Add(Restore(current));
                }
            IReadOnlyList<StorageIndexMapping> expected = [];
            if (!put.ExpectedStorageIndex.IsNull)
            {
                var expectedId = IndexedDocumentGraph.Capture(put.ExpectedStorageIndex);
                if (!incoming.TryGetValue(expectedId, out var expectedElement))
                    return Reject(operation.RequestId, CellErrorCode.ReferencedDataElementNotFound, "Missing expected storage index in request package.");
                expected = StorageIndexPatch.Read(expectedElement);
            }
            var updates = rawUpdates;
            if (before.Kind == 0 && identity.Operation.Family == SaveOperationFamily.Protocol &&
                preparation.CurrentZipIndex?.MacroPackage is { ReadOnly: false } && expected.Count != 0)
                (updates, expected) = ResolveRevisionEchoes(scope, rawUpdates, expected, currentByKey);
            // Check coherency before resolving references. This also satisfies
            // Favor Coherency Failure Over Not Found (0x08): a missing referenced
            // element cannot mask an already demonstrable mapping conflict.
            if (!StorageIndexPatch.IsCoherent(currentMappings, updates, expected, (put.Flags & 1) != 0))
                return Reject(operation.RequestId, CellErrorCode.CoherencyFailure, "An affected storage-index mapping is no longer coherent.");
            var addedIds = incoming.Where(pair => pair.Value.DataElementType != DataElementType.StorageIndexDataElementData &&
                !existing.ContainsKey(pair.Key)).Select(pair => pair.Key).ToArray();
            var newChunks = streamed?.Elements.Where(element => !existing.ContainsKey(element.Id)).ToArray() ?? [];
            StorageLimits.Check("graph elements", checked(head.Counters.GraphElements + (long)addedIds.Length + newChunks.Length), limits.MaxGraphElements);
            StorageLimits.Check("graph bytes", checked(head.Counters.GraphBytes + addedIds.Sum(id => incoming[id].Data!.LongLength)
                + newChunks.Sum(element => element.Payload.Length)), limits.MaxGraphBytes);
            // MS-FSSHTTPB 2.2.2.1.4 applies only the selected index. Expected mappings
            // constrain target coherency; they do not create stored serial claims.
            // Validate submitted serial claims even when an echo reuses a persisted mapping.
            var claims = graphRead?.MappingClaims ?? await source.ReadMappingClaimsAsync(scope, rawUpdates.Where(mapping => !mapping.Serial.IsNull)
                .Select(mapping => new SerialId(mapping.Serial.Guid, mapping.Serial.Value)).Distinct().ToArray(), cancellationToken);
            ValidateMappingClaims(rawUpdates, claims);
            var selectedIndexData = ReferenceEquals(updates, rawUpdates) ? proposed.Data : StorageIndexPatch.Serialize(updates);
            ulong knowledge = before.Knowledge;
            foreach (var serial in incoming.Values.Select(element => element.SerialNumber).Concat(updates.Select(mapping => mapping.Serial)))
                if (serial.Guid == before.Identity.SerialGuid) knowledge = Math.Max(knowledge, serial.Value);
            // Serials depend on the current graph. Keep their wrappers local to this attempt.
            var admitted = new Dictionary<ExtendedId, DataElement>(incoming.Count);
            // The serial can change on reprepare. The owned payload and its hash cannot.
            var prepared = snapshot?.Payloads ?? new Dictionary<ExtendedId, PreparedContent>(incoming.Count);
            foreach (var (id, element) in incoming)
            {
                cancellationToken.ThrowIfCancellationRequested();
                StorageLimits.Check("graph object bytes", element.Data!.LongLength, limits.MaxObjectBytes);
                existing.TryGetValue(id, out var old);
                if ((old is not null || element.DataElementType != DataElementType.StorageIndexDataElementData) &&
                    !prepared.ContainsKey(id))
                    prepared.Add(id, new(element.Data));
                SerialNumber serial;
                if (old is not null)
                {
                    if (old.Type != (uint)element.DataElementType || old.Payload.Length != element.Data.LongLength ||
                        old.Payload.Sha256 != prepared[id].Handle.Sha256)
                        return Reject(operation.RequestId, CellErrorCode.InvalidObject, "An immutable element identity was reused for different content.");
                    serial = new(old.Serial.Guid, old.Serial.Value);
                }
                else serial = new(before.Identity.SerialGuid, checked(++knowledge));
                admitted.Add(id, WithSerial(element, serial));
            }
            if (writeContext is null && addedIds.Length == 0 && before.StorageIndex == IndexedDocumentGraph.Capture(put.StorageIndex) &&
                updates.All(update => currentByKey.TryGetValue(Key(update), out var current) &&
                    current.Target == IndexedDocumentGraph.Capture(update.Target) &&
                    current.Serial == new SerialId(update.Serial.Guid, update.Serial.Value)))
            {
                // A client can resend the current complete index before it has a receipt.
                // Validate immutable identities and mapping claims above, then preserve the current version.
                var unchanged = new DataElement(DataElementType.StorageIndexDataElementData, put.StorageIndex,
                    before.StorageIndexSerial is { } existingSerial ? new(existingSerial.Guid, existingSerial.Value) : SerialNumber.Null)
                    { Data = selectedIndexData };
                var known = existing.Values.Select(element => element.Serial).Concat(currentMappings.Select(mapping => new SerialId(mapping.Serial.Guid,mapping.Serial.Value)))
                    .Append(new(unchanged.SerialNumber.Guid,unchanged.SerialNumber.Value)).Where(serial => serial.Guid != Guid.Empty)
                    .Distinct().Select(serial => new GraphSerialRange(serial.Guid,serial.Value,serial.Value)).ToImmutableArray();
                return new(Response(operation.RequestId,before,put,unchanged,[],[],known,before.Knowledge));
            }
            incoming = admitted;
            var loader = new Loader(scope, source, content, limits, incoming, knownDescriptors);
            var proposedId = IndexedDocumentGraph.Capture(proposed.DataElementExtendedGuid);
            var proposedWithSerial = incoming[proposedId];
            // Request envelope identities belong to retry receipts. Every accepted map has a server-owned logical token.
            var selected = new DataElement(DataElementType.StorageIndexDataElementData, new(1, Guid.NewGuid()),
                proposedWithSerial.SerialNumber) { Data = selectedIndexData };
            var index = IndexedDocumentGraph.Capture(selected.DataElementExtendedGuid);
            var parsed = before.Kind == 0 ? new IndexedDocumentGraph.ParsedFileElements(ownsBuffers: true) : null;
            var records = incoming.Values.Where(element => element.DataElementType != DataElementType.StorageIndexDataElementData ||
                element.DataElementExtendedGuid.Equals(put.StorageIndex))
                .Select(element => element.DataElementType == DataElementType.StorageIndexDataElementData
                    ? new IndexedElementMetadata { Mappings = updates.Select(mapping => Capture(scope, proposedId, mapping)).ToImmutableArray() }
                    : IndexedDocumentGraph.ReadMetadata(scope, element, parsed)).ToArray();
            // Chunk payloads already have immutable handles. Resolve them through the same
            // metadata overlay, retaining the original server serial for reused groups.
            var streamedById = new Dictionary<ExtendedId, GraphElementState>();
            if (streamed is not null)
            {
                records = [.. records, .. streamed.Records];
                foreach (var group in streamed.Elements)
                {
                    if (incoming.ContainsKey(group.Id))
                        throw new InvalidDataException("A streamed group conflicts with a manifest element.");
                    if (existing.TryGetValue(group.Id, out var old))
                    {
                        if (group.Type != old.Type || group.Payload.Length != old.Payload.Length ||
                            group.Payload.Sha256 != old.Payload.Sha256)
                            throw new StorageCorruptionException("A stored file chunk has a conflicting immutable identity.");
                        streamedById.Add(group.Id, old);
                    }
                    else streamedById.Add(group.Id, group with { Serial = new(before.Identity.SerialGuid, checked(++knowledge)) });
                }
            }
            var overlay = new CandidateSource(scope, index, before.StorageIndex, updates,
                new IndexedGraphOverlaySource(scope, records, currentSource), currentSource, loader);
            var manifestMapping = await overlay.FindMappingAsync(scope, index, new(IndexedMappingKind.Manifest), cancellationToken);
            ProtocolStorageManifestRecord? storageManifest = null;
            if (manifestMapping is not null && !IsNull(manifestMapping.Target))
                storageManifest = IndexedGraphRecords.ReadStorageManifest(await loader.ReadAsync(manifestMapping.Target, cancellationToken));
            if (storageManifest is not null && OneNoteOnlineStore.IsOneNoteSchema(storageManifest.Schema))
                return Reject(operation.RequestId, CellErrorCode.RequestNotSupported, "OneNote revision store publication is unsupported.");
            if (storageManifest is null)
            {
                if (before.Kind == 0) throw new InvalidDataException("Missing storage manifest.");
                var retained = before.StorageIndex is null ? [] :
                    await source.ReadMappingsAsync(scope, before.PublicationSequence, cancellationToken);
                var effectiveMappings = retained.ToDictionary(mapping => mapping.Key, mapping => mapping.Target);
                foreach (var update in updates) effectiveMappings[Key(update)] = IndexedDocumentGraph.Capture(update.Target);
                if (effectiveMappings.Any(mapping => mapping.Key.Kind != IndexedMappingKind.Manifest && !IsNull(mapping.Value)))
                    throw new InvalidDataException("A graph without a storage manifest cannot contain active cell or revision mappings.");
            }
            var currentBindings = preparation.Partition.Bindings.ToLookup(binding => binding.Key.Cell);
            var cells = currentBindings.Select(group => group.Key)
                .Concat(updates.Where(mapping => mapping.Cell is not null).Select(mapping => IndexedDocumentGraph.Capture(mapping.Cell!)))
                .Concat(storageManifest?.Roots.Select(root => IndexedDocumentGraph.Capture(root.Cell)) ?? []).Distinct().ToArray();
            // A changed existing revision mapping may alter an ancestor of any current cell.
            // New revision keys cannot alter an already resolved base. Only redirections need a cold replay.
            var redirectsRevision = updates.Any(update => update.Revision is not null &&
                currentByKey.TryGetValue(Key(update), out var old) &&
                !IsNull(old.Target) && old.Target != IndexedDocumentGraph.Capture(update.Target));
            var bindings = ImmutableArray.CreateBuilder<IndexedObjectBinding>();
            var resolvedCells = new Dictionary<IndexedCellId, IndexedResolvedCell>();
            using (CellBridgeMetrics.Measure(CellBridgePhase.GraphResolve))
            {
                foreach (var cell in cells)
                {
                    var mapping = await overlay.FindMappingAsync(scope, index, new(IndexedMappingKind.Cell, Cell: cell), cancellationToken);
                    if (mapping is null || IsNull(mapping.Target)) continue;
                    var revision = IndexedDocumentGraph.Capture(IndexedGraphRecords.ReadCellRevision(
                        await loader.ReadAsync(mapping.Target, cancellationToken)));
                    var currentCell = before.StorageIndex is { } previousIndex
                        ? await currentSource.FindMappingAsync(scope, previousIndex, new(IndexedMappingKind.Cell, Cell: cell), cancellationToken) : null;
                    IndexedResolvedCell resolved;
                    if (!redirectsRevision && currentCell is not null && !IsNull(currentCell.Target))
                    {
                        var oldRevision = IndexedDocumentGraph.Capture(IndexedGraphRecords.ReadCellRevision(
                            await loader.ReadStoredAsync(currentCell.Target, cancellationToken)));
                        var baseline = new IndexedResolvedCell(scope, cell, oldRevision, [],
                            currentBindings[cell].ToImmutableArray());
                        resolved = await IndexedDocumentGraph.ResolveCellWithCurrentAsync(scope, index, cell, revision, overlay, baseline,
                            before.Kind == 0, limits.GraphTraversalLimits(), cancellationToken);
                    }
                    else resolved = before.Kind == 0
                        ? await IndexedDocumentGraph.ResolveFileCellAsync(scope, index, cell, revision, overlay,
                            limits.GraphTraversalLimits(), cancellationToken)
                        : await IndexedDocumentGraph.ResolveCellAsync(scope, index, cell, revision, overlay,
                            limits.GraphTraversalLimits(), cancellationToken);
                    resolvedCells.Add(cell, resolved); bindings.AddRange(resolved.Bindings);
                }
                if (storageManifest is not null)
                    foreach (var storageRoot in storageManifest.Roots)
                    {
                        var rootCell = IndexedDocumentGraph.Capture(storageRoot.Cell);
                        if (!resolvedCells.TryGetValue(rootCell, out var rootRevision) ||
                            !rootRevision.Roots.Any(root => root.Root == IndexedDocumentGraph.Capture(storageRoot.Root)))
                            throw new InvalidDataException("A storage root does not resolve to a declared cell revision root.");
                    }
                await ValidateNewReferencesAsync(scope, index, records, updates, addedIds, incoming, loader, overlay, parsed, before.Kind == 1, cancellationToken);
            }
            var effectiveBindings = bindings.ToImmutable();
            DocumentPackage? packageDescriptor = null;
            ValidatedZipIndex? zipIndex = null;
            Func<ChunkMapStream>? openWorkbook = null;
            if (before.Kind == 0)
            {
                using var materializationTiming = CellBridgeMetrics.Measure(CellBridgePhase.PackageMaterialization);
                if (storageManifest is null || storageManifest.Schema != StorageManifestBuilder.StorageManifestSchemaGuid)
                    throw new InvalidDataException("Missing or unsupported file storage manifest.");
                var storageRoot = storageManifest.Roots.FirstOrDefault(root =>
                    root.Root.Guid == StorageManifestBuilder.RootExtendedGuid && root.Root.Value == 2)
                    ?? throw new InvalidDataException("Missing distinguished file storage root.");
                var fileCell = IndexedDocumentGraph.Capture(storageRoot.Cell);
                if (!resolvedCells.TryGetValue(fileCell, out var resolved)) throw new InvalidDataException("Unmapped file cell.");
                var root = resolved.Roots.Single(root => root.Root == IndexedDocumentGraph.Capture(storageRoot.Root));
                var packageRoot = new DocumentPackageRoot(scope, index, fileCell, resolved.Revision, root.Object);

                var fileBindings = effectiveBindings.Where(b => b.Key.Cell == fileCell && b.Key.ObjectPartitionId == 1).ToArray();
                var fileGroupIds = fileBindings.Select(b => b.GroupElement).Distinct().ToArray();
                var fileGroups = new Dictionary<ExtendedId, ImmutableArray<IndexedObjectDefinition>>(fileGroupIds.Length);
                var fileBlobIds = new HashSet<ExtendedId>();
                foreach (var groupId in fileGroupIds)
                {
                    var groupObjects = await overlay.ReadGroupAsync(scope, groupId, cancellationToken);
                    if (groupObjects.IsDefault) throw new MissingReferencedElementException();
                    fileGroups[groupId] = groupObjects;
                }
                foreach (var binding in fileBindings)
                {
                    var group = fileGroups[binding.GroupElement];
                    if (binding.ObjectOrdinal < 0 || binding.ObjectOrdinal >= group.Length)
                        throw new StorageCorruptionException("Resolved object ordinal is outside its group.");
                    if (group[binding.ObjectOrdinal].BlobElement is { } blobId)
                        fileBlobIds.Add(blobId);
                }

                var fileBlobs = new Dictionary<ExtendedId, IndexedBlobMetadata>(fileBlobIds.Count);
                foreach (var record in records)
                    if (record.BlobMetadata is { } meta && fileBlobIds.Contains(meta.ElementId))
                        fileBlobs[meta.ElementId] = meta;
                if (graphRead is not null && !graphRead.CurrentBlobs.IsDefaultOrEmpty)
                    foreach (var meta in graphRead.CurrentBlobs)
                        if (fileBlobIds.Contains(meta.ElementId))
                            fileBlobs.TryAdd(meta.ElementId, meta);
                var missingBlobs = fileBlobIds.Where(id => !fileBlobs.ContainsKey(id)).ToArray();
                if (missingBlobs.Length > 0)
                {
                    var fetchedBlobs = await source.ReadBlobMetadataAsync(scope, missingBlobs, cancellationToken);
                    foreach (var meta in fetchedBlobs)
                        if (meta is not null && meta.Scope == scope)
                            fileBlobs[meta.ElementId] = meta;
                    if (missingBlobs.Any(id => !fileBlobs.ContainsKey(id)))
                        throw new MissingReferencedElementException();
                }

                // Resolve element handles without reading untouched payloads from IContentStore.
                var elementHandles = new Dictionary<ExtendedId, ContentHandle>(fileGroupIds.Length + fileBlobIds.Count);
                var inMemoryElements = new Dictionary<string, PreparedContent>(StringComparer.Ordinal);
                var storedIdsNeeded = new List<ExtendedId>();
                foreach (var elementId in fileGroupIds.Concat(fileBlobIds))
                {
                    if (streamedById.TryGetValue(elementId, out var group))
                        elementHandles[elementId] = group.Payload;
                    else if (prepared.TryGetValue(elementId, out var payload))
                    {
                        elementHandles[elementId] = payload.Handle;
                        inMemoryElements[payload.Handle.Key] = payload;
                    }
                    else
                    {
                        storedIdsNeeded.Add(elementId);
                    }
                }
                if (storedIdsNeeded.Count > 0)
                {
                    var storedDescriptors = await loader.GetDescriptorsAsync(storedIdsNeeded, cancellationToken);
                    foreach (var elementId in storedIdsNeeded)
                        elementHandles[elementId] = storedDescriptors[elementId].Payload;
                }

                FileChunkMap chunkMap;
                try
                {
                    chunkMap = IndexedDocumentGraph.BuildFileChunkMap(packageRoot, fileBindings, fileGroups,
                        elementHandles, fileBlobs, limits.MaxDocumentBytes, cancellationToken);
                }
                catch (GraphMaterializationLimitException)
                { throw new StorageQuotaExceededException("document bytes", checked(limits.MaxDocumentBytes + 1), limits.MaxDocumentBytes); }

                long length = chunkMap.TotalLength;
                string packageDigest = chunkMap.PackageDigest;
                string? flatSha256 = validatedFile?.Sha256;
                if (validatedFile is null)
                {
                    if (head.Package.ZipIndexSha256 is not null && preparation.CurrentZipIndex is null)
                        throw new StorageCorruptionException("The current package is missing its ZIP validation index.");
                    preparation.CurrentZipIndex?.ValidateFor(head.Package, limits.MaxDocumentBytes);
                    await using var chunkStream = new ChunkMapStream(chunkMap, content, limits.MaxObjectBytes, inMemoryElements);
                    if (hostExtension is null)
                    {
                        zipIndex = await OfficePackageValidation.ValidateChunkedDocumentAsync(
                            chunkStream, head.Path, limits.MaxDocumentBytes, preparation.CurrentZipIndex,
                            cancellationToken, collectCollaborationIds, head.Package);
                        if (collectCollaborationIds && preparation.CurrentZipIndex is not null &&
                            head.Path.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                            openWorkbook = () => new ChunkMapStream(chunkMap, content, limits.MaxObjectBytes, inMemoryElements);
                        await using var preserved = await PreservedMacroFile.PrepareAsync(preparation, chunkStream,
                            zipIndex.MacroPackage, head.Package.PackageDigest != packageDigest, source, content, limits, cancellationToken,
                            candidateIndex: zipIndex);
                        if (preserved is not null)
                        {
                            if (writeContext is not null || historicalPackage is not null || redirectsRevision ||
                                fileCell != head.Package.Root.Cell || resolvedCells.Count != 1)
                                throw new InvalidDataException("VBA preservation requires a new revision of a single file cell.");

                            var graph = new WholeFileGraph(fileCell);
                            var (replacement, elements, preservedDigest) = await graph.ReplaceFileRootFromDeltaAsync(
                                scope, operation.RequestId, chunkStream, preserved.DeltaPlan!,
                                put, incoming, rawUpdates, resolved.Revision, cancellationToken);
                            // The original request identifies the receipt. Revalidate the transformed graph and
                            // all mapping preconditions against this same snapshot, reusing verified media slices.
                            var preservedFile = new ValidatedWholeFile(head.Path, preserved.DeltaPlan!.TotalLength,
                                Sha256: null, ValidatedZip: null, PackageDigest: preservedDigest, ReuseIndex: zipIndex);
                            return await PrepareCoreAsync(preparation with { Graph = null }, replacement, elements, admission,
                                attributes, source, content, limits, cancellationToken, new(identity.Operation, identity.Digest),
                                canAppend, null, preservedFile);
                        }
                    }
                    else
                    {
                        if (preparation.CurrentZipIndex is not null)
                            throw new StorageCorruptionException("A standalone host file cannot have a ZIP validation index.");
                        if (historicalPackage is null || historicalPackage.PackageDigest != packageDigest ||
                            historicalPackage.Length != length ||
                            (!historicalPackage.IsOneNoteOnline && historicalPackage.ContentSha256 is null) ||
                            historicalPackage.HostFileExtension is { } extension && extension != hostExtension)
                            throw new StorageCorruptionException("The restored graph does not reproduce the selected standalone host file.");
                        if (historicalPackage.IsOneNoteOnline != head.Package.IsOneNoteOnline)
                            throw new StorageCorruptionException("The stored OneNote representation changed.");
                        if (historicalPackage.IsOneNoteOnline)
                        {
                            var store = await OneNoteOnlinePackage.ReadAsync(chunkStream, hostExtension, limits, cancellationToken);
                            if (store.PendingCells.Count != 0)
                                throw new InvalidDataException("A partially synchronized OneNote revision cannot be restored.");
                        }
                        else
                            await HostFileValidation.ValidateAsync(chunkStream, hostExtension, limits.MaxDocumentBytes, cancellationToken);
                        flatSha256 = historicalPackage.ContentSha256;
                    }
                }
                else
                {
                    if (head.Path != validatedFile.Value.Path || length != validatedFile.Value.Length)
                        throw new StorageCorruptionException("The resolved graph disagrees with the validated whole-file upload.");
                    if (validatedFile.Value.Sha256 is { } expectedFlatSha256)
                    {
                        if (streamed is not null)
                            await streamed.VerifyAsync(chunkMap, expectedFlatSha256, cancellationToken);
                        else
                        {
                            using var flatHash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
                            foreach (var slice in chunkMap.Slices)
                            {
                                var bytes = inMemoryElements.TryGetValue(slice.ElementHandle.Key, out var payload)
                                    ? payload.Bytes
                                    : await content.ReadVerifiedAsync(slice.ElementHandle, limits.MaxObjectBytes, cancellationToken);
                                flatHash.AppendData(bytes, slice.OffsetInElement, slice.Length);
                            }
                            if (Convert.ToHexStringLower(flatHash.GetHashAndReset()) != expectedFlatSha256)
                                throw new StorageCorruptionException("The resolved graph disagrees with the validated whole-file upload.");
                        }
                        zipIndex = validatedFile.Value.ValidatedZip?.ToIndex(chunkMap);
                        if ((zipIndex is null) != (hostExtension is not null))
                            throw new StorageCorruptionException("The whole-file validation does not match the document format.");
                    }
                    else
                    {
                        if (validatedFile.Value.PackageDigest != packageDigest)
                            throw new StorageCorruptionException("The resolved graph disagrees with the validated package.");
                        if (hostExtension is null)
                        {
                            await using var preservedStream = new ChunkMapStream(chunkMap, content, limits.MaxObjectBytes, inMemoryElements);
                            zipIndex = await OfficePackageValidation.ValidateChunkedDocumentAsync(
                                preservedStream, head.Path, limits.MaxDocumentBytes, validatedFile.Value.ReuseIndex, cancellationToken);
                        }
                        else if (!head.Package.IsOneNoteOnline)
                        {
                            throw new StorageCorruptionException("The whole-file validation does not match the document format.");
                        }
                    }
                }
                // Retained revisions share one index per package digest. Older revisions
                // authenticated the same entries without the derived macro summaries.
                string? recordedDigest = null;
                if (zipIndex?.MacroRelationshipScopeSha256 is not null)
                {
                    if (historicalPackage?.PackageDigest == packageDigest)
                        recordedDigest = historicalPackage.ZipIndexSha256;
                    else if (head.Package.PackageDigest == packageDigest)
                        recordedDigest = head.Package.ZipIndexSha256;
                    else if (head.LatestRevisionNumber > 1 && source is IDocumentRepository repository)
                    {
                        var retained = await repository.ReadPackageIndexAsync(head.ResourceId, head.LifecycleGeneration,
                            packageDigest, cancellationToken);
                        recordedDigest = retained?.ComputeDigest();
                    }
                    if (recordedDigest is not null)
                        zipIndex = zipIndex.ForRecordedDigest(recordedDigest);
                }
                var zipIndexDigest = recordedDigest ?? zipIndex?.ComputeDigest();
                packageDescriptor = new(head.ResourceId, head.LifecycleGeneration,
                    checked(head.LatestRevisionNumber + 1), DocumentPackage.CurrentReconstructionVersion,
                    packageRoot, length, packageDigest)
                {
                    ContentSha256 = flatSha256,
                    ZipIndexSha256 = zipIndexDigest,
                    ZipCollaborationIdsSha256 = zipIndex is not null &&
                        (validatedFile?.ValidatedZip?.CollectsCollaborationIds ?? collectCollaborationIds)
                        ? zipIndex.ComputeCollaborationIdsDigest(zipIndexDigest!) : null,
                    HostFileExtension = hostExtension,
                    IsOneNoteOnline = head.Package.IsOneNoteOnline,
                };
            }
            var required = new HashSet<ExtendedId>();
            if (writeContext?.Operation.Family == SaveOperationFamily.Restore && storageManifest is not null)
            {
                // Restore is an explicit cold operation. Include every wrapper in its selected
                // historical ancestry, even when intervening inline metadata retired that catalog.
                foreach (var cell in resolvedCells.Values)
                    required.UnionWith(await IndexedDocumentGraph.RequiredElementsAsync(scope,index,cell,overlay,
                        (_,id,ct) => loader.ReadAsync(id,ct),limits.GraphTraversalLimits(),cancellationToken));
            }
            // Ordinary saves reuse IDs visited while resolving and validating their candidate.
            // This does not walk older base chains already represented by current bindings.
            foreach (var group in overlay.ReferencedGroups.Concat(effectiveBindings.Select(binding => binding.GroupElement)).Distinct().ToArray())
                _ = await overlay.ReadGroupAsync(scope,group,cancellationToken);
            required.UnionWith(overlay.ReferencedElements);
            required.UnionWith(loader.LoadedIds);
            required.UnionWith(incoming.Where(pair => pair.Value.DataElementType != DataElementType.StorageIndexDataElementData).Select(pair => pair.Key));
            required.Remove(index);
            var visibleIds = (await source.ReadVisibleElementIdsAsync(scope,before.PublicationSequence,required.ToArray(),cancellationToken)).ToHashSet();
            var activationIds = required.Where(id => !visibleIds.Contains(id) && !incoming.ContainsKey(id) && !streamedById.ContainsKey(id)).ToArray();
            var reactivated = await source.ReadElementsAsync(scope,activationIds,cancellationToken);
            if (reactivated.Length != activationIds.Length) throw new InvalidDataException("Missing retained candidate closure.");
            var retainedRecords = new List<IndexedElementMetadata>();
            foreach (var descriptor in reactivated)
            {
                existing.Add(descriptor.Id,descriptor);
                retainedRecords.Add(IndexedDocumentGraph.ReadMetadata(scope, await loader.ReadAsync(descriptor.Id, cancellationToken), parsed));
            }
            if (retainedRecords.Count != 0) records = records.Concat(retainedRecords).ToArray();
            // Non-coalescing PutChanges returns conservative knowledge of accepted records only.
            // The protocol prohibits complete knowledge here; whole QueryChanges builds its own current knowledge.
            var ranges = IndexedDocumentGraph.NormalizeRanges(reactivated.Select(element => element.Serial)
                .Concat(streamedById.Values.Select(group => group.Serial))
                .Concat(incoming.Values.Where(element => element.DataElementType != DataElementType.StorageIndexDataElementData)
                    .Select(element => new SerialId(element.SerialNumber.Guid, element.SerialNumber.Value)))
                .Select(serial => new GraphSerialRange(serial.Guid, serial.Value, serial.Value))
                .Concat(updates.Where(mapping => !mapping.Serial.IsNull).Select(mapping => new GraphSerialRange(mapping.Serial.Guid, mapping.Serial.Value, mapping.Serial.Value)))
                .Append(new(selected.SerialNumber.Guid, selected.SerialNumber.Value, selected.SerialNumber.Value)));
            // A client cannot have knowledge of the server-generated elements in a rewritten file.
            var response = validatedFile is null || identity.Operation.Family != SaveOperationFamily.Protocol
                ? Response(operation.RequestId, before, put, selected, admitted.Values, addedIds, ranges, knowledge)
                : Response(operation.RequestId, before, put, selected, [], [], [], knowledge);
            if (canAppend is not null && !canAppend(response.DataElementPackage))
                return Reject(operation.RequestId, CellErrorCode.RequestNotSupported, "The save response exceeds the combined response budget.");
            var responseBytes = response.ToByteArray();
            StorageLimits.Check("save receipt bytes", responseBytes.LongLength, limits.MaxObjectBytes);
            var modified = control.UtcNow;
            if (attributes.ContainsKey("LastModifiedTime") && !CellSubRequestDataValidation.TryGetLastModifiedTime(attributes, out modified))
                return new(response, ErrorCode: "InvalidArgument");
            // Reject known publication limits before reserving or writing physical content.
            // With retention, the provider checks this count after pruning under its publication guard.
            if (limits.RetainLatestRevisions is null)
                StorageLimits.Check("history revisions", head.Counters.Revisions + 1L, limits.MaxHistoryRevisions);
            switch (identity.Operation.Family)
            {
                case SaveOperationFamily.Protocol:
                    StorageLimits.Check("save receipts", head.Counters.SaveReceipts + 1L, limits.MaxSaveReceipts);
                    break;
                case SaveOperationFamily.WholeFile:
                    StorageLimits.Check("whole-file save receipts", head.Counters.WholeFileSaveReceipts + 1L, limits.MaxWholeFileSaveReceipts);
                    break;
                case SaveOperationFamily.Restore:
                    StorageLimits.Check("restore receipts", head.Counters.RestoreReceipts + 1L, limits.MaxRestoreReceipts);
                    break;
            }
            if (before.Kind == 0 && head.Delivery is not null)
            {
                StorageLimits.Check("pending external revisions", head.Counters.PendingDeliveries + 1L, limits.MaxPendingExternalRevisions);
                StorageLimits.Check("pending external bytes", checked(head.Counters.PendingDeliveryBytes + packageDescriptor!.Length), limits.MaxPendingExternalBytes);
            }
            // These arrays are owned by this request. Validate the candidate before staging,
            // then let the content writer bound each physical transaction independently of publication.
            var storesResponse = identity.Operation.Family == SaveOperationFamily.Protocol;
            var payloads = new PreparedContent[addedIds.Length + (storesResponse ? 1 : 0)];
            for (int i = 0; i < addedIds.Length; i++) payloads[i] = prepared[addedIds[i]];
            if (storesResponse) payloads[^1] = new(responseBytes);
            using (CellBridgeMetrics.Measure(CellBridgePhase.ContentStaging))
            {
                // Avoid charging a known conflict. Publication still fences room changes under the document guard.
                if (validatedFile is { CheckPendingRoom: true } && source is ICollaborationRepository rooms)
                    await CheckPendingAsync(rooms, head.ResourceId, cancellationToken);
                if (streamed is not null)
                    await streamed.StageChangesAsync(newChunks, cancellationToken);
                await content.WritePreparedAsync(payloads, cancellationToken);
            }
            // Protocol acknowledgements share staging with canonical elements. Trusted whole-file
            // and restore operations retain their typed receipt without a binary response object.
            ContentHandle? responseHandle = storesResponse ? payloads[^1].Handle : null;
            var staged = ImmutableArray.CreateBuilder<GraphElementState>();
            staged.AddRange(reactivated);
            staged.AddRange(streamedById.Values);
            foreach (var (id, element) in incoming.Where(pair => pair.Value.DataElementType != DataElementType.StorageIndexDataElementData))
            {
                var handle = existing.TryGetValue(id, out var old) ? old.Payload : prepared[id].Handle;
                staged.Add(new(id, (uint)element.DataElementType, new(element.SerialNumber.Guid, element.SerialNumber.Value), handle)
                    { MappingSerials = [] });
            }
            var stagedElements = staged.ToImmutable();
            var sequence = checked(before.PublicationSequence + 1);
            var newlyStored = stagedElements.Where(element => !existing.ContainsKey(element.Id)).ToArray();
            var newlyVisible = stagedElements.Where(element => !visibleIds.Contains(element.Id)).ToArray();
            var after = before with { StorageIndex = index, StorageIndexSerial = new(selected.SerialNumber.Guid, selected.SerialNumber.Value), Knowledge = knowledge, PublicationSequence = sequence, InlineContent = [],
                ElementCount = checked(before.ElementCount + newlyVisible.Length),
                ElementBytes = checked(before.ElementBytes + newlyVisible.Sum(element => element.Payload.Length)) };
            var delta = IndexedDocumentGraph.Difference(scope, before.PublicationSequence, sequence,
                preparation.Partition.Bindings, effectiveBindings);
            var partition = new PreparedPartitionPublication(before, after, stagedElements, [],
                records.SelectMany(record => record.Mappings).ToImmutableArray(),
                records.Where(record => record.Revision is not null).Select(record => record.Revision!).ToImmutableArray(),
                records.SelectMany(record => record.Objects).ToImmutableArray(), delta)
            {
                Cells = records.Where(record => record.CellManifest is not null).Select(record => record.CellManifest!).ToImmutableArray(),
                StorageManifests = records.Where(record => record.StorageManifest is not null).Select(record => record.StorageManifest!).ToImmutableArray(),
                Blobs = records.Where(record => record.BlobMetadata is not null).Select(record => record.BlobMetadata!).ToImmutableArray(),
                MappingChanges = updates.Select(mapping => new IndexedMappingChange(Key(mapping), new(IndexedDocumentGraph.Capture(mapping.Target), new(mapping.Serial.Guid, mapping.Serial.Value)))).ToImmutableArray(),
                Checkpoint = IndexedDocumentGraph.RequiresCheckpoint(preparation.ReplayPosition, delta, IndexedCheckpointPolicy.Default)
                    ? IndexedDocumentGraph.Checkpoint(scope, sequence, effectiveBindings) : null,
            };
            var revisionNumber = checked(head.LatestRevisionNumber + 1);
            var version = before.Kind == 0 ? checked(head.ContentVersion + 1) : head.ContentVersion;
            var packageForRevision = packageDescriptor ?? head.Package with { RevisionNumber = revisionNumber };
            var changedPartitions = ImmutableArray.Create(partition);
            if (before.Kind == 0 && writeContext?.Operation.Family != SaveOperationFamily.Restore &&
                control.Partitions.Single(value => value.Kind == 1) is { StorageIndex: null } metadata)
            {
                var metadataScope = scope with { TargetPartition = 1 };
                var metadataSequence = checked(metadata.PublicationSequence + 1);
                var inline = System.Text.Encoding.UTF8.GetBytes(FormattableString.Invariant(
                    $"<Metadata ContentVersion=\"{version}\" Modified=\"{modified.Ticks}\" />")).ToImmutableArray();
                StorageLimits.Check("metadata partition bytes", inline.Length, limits.MaxObjectBytes);
                var metadataAfter = metadata with { InlineContent = inline, Knowledge = checked(metadata.Knowledge + 1),
                    PublicationSequence = metadataSequence };
                changedPartitions = changedPartitions.Add(new(metadata,metadataAfter,[],[],[],[],[],
                    IndexedDocumentGraph.Difference(metadataScope,metadata.PublicationSequence,metadataSequence,[],[]))
                    { Checkpoint = IndexedDocumentGraph.Checkpoint(metadataScope,metadataSequence,[]) });
            }
            var application = new DocumentRevisionRecord(head.ResourceId, head.LifecycleGeneration, revisionNumber,
                version, modified, admission.Actor, packageForRevision,
                control.Partitions.Where(value => value.Kind != 2).Select(value => changedPartitions.SingleOrDefault(change => change.After.Kind == value.Kind)?.After ?? value).ToImmutableArray());
            var expectedKeys = expected.Select(Key).ToHashSet();
            var expectations = updates.Select(Key).Select(key => new MappingExpectation(key, currentByKey.GetValueOrDefault(key))
                { EnforceCoherency = expectedKeys.Contains(key) || (put.Flags & 1) != 0 }).ToImmutableArray();
            var fence = new DocumentPublicationFence(head.LifecycleGeneration, head.AuthorityGeneration, control.Coordination.Generation,
                head.StateVersion, head.ContentVersion, expectations) { ExpectedEtag = attributes.GetValueOrDefault("Etag"), ExpectedRevisionNumber = writeContext?.ExpectedRevisionNumber,
                PreparedCoordination = DocumentControlReducer.ExpireForPublication(control).Current.Coordination };
            var receipt = new DocumentOperationReceipt(identity.Operation, identity.Digest, admission.Actor.Subject,
                version, revisionNumber, before.Kind == 1 ? index : null, responseHandle);
            return new(response, new(head.ResourceId, admission, fence, receipt, changedPartitions)
            {
                Package = packageForRevision, Revision = application, RequestedModifiedUtc = modified,
                LockAttributes = attributes.ToImmutableDictionary(StringComparer.Ordinal),
                HostLockToken = writeContext?.HostLockToken,
                NewDocumentReferences = stagedElements.Select(element => element.Payload).Concat(responseHandle is null ? [] : new[] { responseHandle }).DistinctBy(handle => handle.Key).ToImmutableArray(),
                CounterChange = new() { GraphElements = newlyStored.Length, GraphBytes = newlyStored.Sum(element => element.Payload.Length) },
                DeliveryOperationId = before.Kind == 0 ? Guid.NewGuid() : null,
                ZipIndex = zipIndex,
            }) { OpenWorkbook = openWorkbook };
        }
        catch (MissingReferencedElementException error)
        { return Reject(operation.RequestId, CellErrorCode.ReferencedDataElementNotFound, error.Message); }
        catch (Exception error) when (error is InvalidDataException or EndOfStreamException or ArgumentException or OverflowException)
        { return Reject(operation.RequestId, CellErrorCode.InvalidObject, error.Message); }
    }

    private static Dictionary<ExtendedId, DataElement> IndexElements(DataElementPackage package, bool copy)
    {
        var result = new Dictionary<ExtendedId, DataElement>();
        foreach (var element in package.DataElements)
        {
            if (element.DataElementExtendedGuid.IsNull || element.Data is null) throw new InvalidDataException("Graph elements need an identifier and payload.");
            var id = IndexedDocumentGraph.Capture(element.DataElementExtendedGuid);
            if (result.TryGetValue(id, out var old))
            {
                if (old.DataElementType != element.DataElementType || !old.SerialNumber.Equals(element.SerialNumber) || !old.Data.AsSpan().SequenceEqual(element.Data))
                    throw new InvalidDataException("Conflicting duplicate graph elements.");
                continue;
            }
            result.Add(id, copy ? new(element.DataElementType, IndexedDocumentGraph.Restore(id),
                new(element.SerialNumber.Guid, element.SerialNumber.Value)) { Data = element.Data.ToArray() } : element);
        }
        return result;
    }

    private static DataElement WithSerial(DataElement element, SerialNumber serial) =>
        new(element.DataElementType, element.DataElementExtendedGuid, serial) { Data = element.Data };

    private static ImmutableArray<GraphElementState> MergeKnownElements(IEnumerable<GraphElementState> submitted,
        IEnumerable<GraphElementState> current)
    {
        var result = new Dictionary<ExtendedId, GraphElementState>();
        foreach (var element in submitted.Concat(current))
        {
            if (result.TryGetValue(element.Id, out var existing)) IndexedDocumentGraph.ValidateIdentity(existing, element);
            else result.Add(element.Id, element);
        }
        return result.Values.ToImmutableArray();
    }

    private static IndexedMappingKey Key(StorageIndexMapping mapping) => new(
        mapping.Type == StreamObjectTypeHeaderStart.StorageIndexManifestMapping ? IndexedMappingKind.Manifest :
        mapping.Type == StreamObjectTypeHeaderStart.StorageIndexCellMapping ? IndexedMappingKind.Cell : IndexedMappingKind.Revision,
        mapping.Cell is null ? null : IndexedDocumentGraph.Capture(mapping.Cell),
        mapping.Revision is null ? null : IndexedDocumentGraph.Capture(mapping.Revision));
    private static IndexedStorageMapping Capture(IndexedGraphScope scope, ExtendedId index, StorageIndexMapping mapping) =>
        new(scope, index, Key(mapping), IndexedDocumentGraph.Capture(mapping.Target), new(mapping.Serial.Guid, mapping.Serial.Value));

    private static bool IsNull(ExtendedId id) => id.Guid == Guid.Empty && id.Value == 0;
    private static StorageIndexMapping Restore(IndexedStorageMapping mapping) => new(
        mapping.Key.Kind == IndexedMappingKind.Manifest ? StreamObjectTypeHeaderStart.StorageIndexManifestMapping :
        mapping.Key.Kind == IndexedMappingKind.Cell ? StreamObjectTypeHeaderStart.StorageIndexCellMapping : StreamObjectTypeHeaderStart.StorageIndexRevisionMapping,
        mapping.Key.Revision is { } revision ? IndexedDocumentGraph.Restore(revision) : null,
        mapping.Key.Cell is { } cell ? IndexedDocumentGraph.Restore(cell) : null,
        IndexedDocumentGraph.Restore(mapping.Target), new(mapping.Serial.Guid, mapping.Serial.Value));

    private static (IReadOnlyList<StorageIndexMapping> Updates, IReadOnlyList<StorageIndexMapping> Expected) ResolveRevisionEchoes(
        IndexedGraphScope scope, IReadOnlyList<StorageIndexMapping> updates, IReadOnlyList<StorageIndexMapping> expected,
        IReadOnlyDictionary<IndexedMappingKey, IndexedStorageMapping> currentByKey)
    {
        Dictionary<IndexedMappingKey, int>? expectedPositions = null;
        StorageIndexMapping[]? restoredUpdates = null;
        StorageIndexMapping[]? restoredExpected = null;
        for (int i = 0; i < updates.Count; i++)
        {
            var update = updates[i];
            if (update.Revision is null || update.Target.IsNull) continue;
            var key = Key(update);
            if (!currentByKey.TryGetValue(key, out var current) || IsNull(current.Target) ||
                current.Serial.Guid == Guid.Empty || current.Target == IndexedDocumentGraph.Capture(update.Target)) continue;

            // Only an identical proposal and expectation can be an unchanged echo.
            expectedPositions ??= Enumerable.Range(0, expected.Count).ToDictionary(position => Key(expected[position]));
            if (!expectedPositions.TryGetValue(key, out int position) || expected[position] != update) continue;
            var persisted = Restore(current);
            if (!WholeFileGraph.NormalizedRevisionTarget(scope, update, persisted.Serial).Equals(persisted.Target)) continue;

            (restoredUpdates ??= updates.ToArray())[i] = persisted;
            (restoredExpected ??= expected.ToArray())[position] = persisted;
        }
        return (restoredUpdates ?? updates, restoredExpected ?? expected);
    }

    // Preparation contains only affected keys. Missing entries still require a provider lookup;
    // successful lookups (including absence) are stable under this immutable logical index.
    private sealed class PreparedGraphSource(IndexedGraphScope scope, ExtendedId? index,
        ImmutableArray<IndexedStorageMapping> prepared, IIndexedGraphSource source, SaveGraphRead? graph,
        IEnumerable<ExtendedId> currentGroupIds, ImmutableArray<IndexedMappingKey> preparedKeys) : IIndexedGraphSource
    {
        private readonly Dictionary<IndexedMappingKey, IndexedStorageMapping?> mappings = SeedMappings(scope, index, prepared, preparedKeys);
        private readonly Dictionary<ExtendedId, ImmutableArray<IndexedObjectDefinition>> groups = SeedGroups(graph, currentGroupIds);

        private static Dictionary<IndexedMappingKey, IndexedStorageMapping?> SeedMappings(IndexedGraphScope scope,
            ExtendedId? index, ImmutableArray<IndexedStorageMapping> prepared, ImmutableArray<IndexedMappingKey> preparedKeys)
        {
            var seeded = new Dictionary<IndexedMappingKey, IndexedStorageMapping?>();
            if (!preparedKeys.IsDefaultOrEmpty)
                foreach (var key in preparedKeys.Distinct()) seeded[key] = null;
            foreach (var mapping in prepared.Where(mapping => mapping.Scope == scope && mapping.StorageIndex == index))
                seeded[mapping.Key] = mapping;
            return seeded;
        }

        public async ValueTask<IndexedStorageMapping?> FindMappingAsync(IndexedGraphScope requestedScope, ExtendedId selectedIndex,
            IndexedMappingKey key, CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (requestedScope != scope || selectedIndex != index)
                return await source.FindMappingAsync(requestedScope, selectedIndex, key, cancellationToken);
            if (mappings.TryGetValue(key, out var value)) return value;
            value = await source.FindMappingAsync(scope, selectedIndex, key, cancellationToken);
            mappings.Add(key, value);
            return value;
        }

        // Successful immutable metadata can be shared by resolution and closure validation.
        // Keep the provider's arrays directly; absent records are never memoized.
        private Dictionary<ExtendedId, IndexedRevisionManifest>? revisions;
        private static Dictionary<ExtendedId, ImmutableArray<IndexedObjectDefinition>> SeedGroups(SaveGraphRead? graph,
            IEnumerable<ExtendedId> currentGroupIds)
        {
            var seeded = new Dictionary<ExtendedId, ImmutableArray<IndexedObjectDefinition>>();
            if (graph is null) return seeded;
            var headers = graph.CurrentElements.Where(element => element.Type == (uint)DataElementType.ObjectGroupDataElementData)
                .ToDictionary(element => element.Id);
            var objects = graph.CurrentObjects.GroupBy(obj => obj.GroupElement)
                .ToDictionary(group => group.Key, group => group.ToImmutableArray());
            foreach (var group in currentGroupIds.Distinct())
                if (headers.ContainsKey(group))
                    seeded.Add(group, objects.GetValueOrDefault(group, []));
            return seeded;
        }

        public async ValueTask<IndexedRevisionManifest?> ReadRevisionAsync(IndexedGraphScope requestedScope, ExtendedId manifest,
            CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (requestedScope != scope)
                return await source.ReadRevisionAsync(requestedScope, manifest, cancellationToken);
            if (revisions is not null && revisions.TryGetValue(manifest, out var cached)) return cached;
            var value = await source.ReadRevisionAsync(scope, manifest, cancellationToken);
            if (value is not null) (revisions ??= []).Add(manifest, value);
            return value;
        }
        public async ValueTask<ImmutableArray<IndexedObjectDefinition>> ReadGroupAsync(IndexedGraphScope requestedScope, ExtendedId group,
            CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (requestedScope != scope)
                return await source.ReadGroupAsync(requestedScope, group, cancellationToken);
            if (groups.TryGetValue(group, out var cached)) return cached;
            var value = await source.ReadGroupAsync(scope, group, cancellationToken);
            if (!value.IsDefault) groups.Add(group, value);
            return value;
        }
    }

    private sealed class CandidateSource(IndexedGraphScope scope, ExtendedId index, ExtendedId? previousIndex,
        IReadOnlyList<StorageIndexMapping> updates, IIndexedGraphSource metadata, IIndexedGraphSource current, Loader loader) : IIndexedGraphSource
    {
        private readonly Dictionary<IndexedMappingKey, StorageIndexMapping> changed = updates.ToDictionary(Key);
        public HashSet<ExtendedId> ReferencedElements { get; } = [];
        public HashSet<ExtendedId> ReferencedGroups { get; } = [];
        public async ValueTask<IndexedStorageMapping?> FindMappingAsync(IndexedGraphScope requestedScope, ExtendedId selectedIndex,
            IndexedMappingKey key, CancellationToken cancellationToken = default)
        {
            if (requestedScope != scope || selectedIndex != index)
                return await current.FindMappingAsync(requestedScope, selectedIndex, key, cancellationToken);
            if (changed.TryGetValue(key, out var update)) return update.Target.IsNull ? null : Capture(scope, index, update);
            var value = previousIndex is null ? null : await current.FindMappingAsync(scope, previousIndex, key, cancellationToken);
            return value is null ? null : value with { StorageIndex = index };
        }
        public async ValueTask<IndexedRevisionManifest?> ReadRevisionAsync(IndexedGraphScope scope, ExtendedId manifest, CancellationToken cancellationToken = default)
        {
            var revision = await metadata.ReadRevisionAsync(scope,manifest,cancellationToken);
            if (revision is null)
            {
                // Distinguish an absent immutable element from one with the wrong type.
                _ = await loader.ReadAsync(manifest, cancellationToken);
                throw new InvalidDataException("A revision reference does not identify a revision manifest.");
            }
            if (revision is not null)
            {
                ReferencedElements.Add(revision.ElementId);
                ReferencedElements.UnionWith(revision.ObjectGroups);
                ReferencedGroups.UnionWith(revision.ObjectGroups);
            }
            return revision;
        }
        public async ValueTask<ImmutableArray<IndexedObjectDefinition>> ReadGroupAsync(IndexedGraphScope scope, ExtendedId group, CancellationToken cancellationToken = default)
        {
            var objects = await metadata.ReadGroupAsync(scope,group,cancellationToken);
            if (objects.IsDefault)
            {
                _ = await loader.ReadAsync(group, cancellationToken);
                throw new InvalidDataException("An object group reference does not identify an object group.");
            }
            ReferencedElements.Add(group);
            ReferencedGroups.Add(group);
            if (!objects.IsDefault)
                foreach (var obj in objects) if (obj.BlobElement is { } blob) ReferencedElements.Add(blob);
            return objects;
        }
    }

    private static void ValidateMappingClaims(IEnumerable<StorageIndexMapping> incoming, IEnumerable<IndexedStorageMapping> stored)
    {
        var meanings = new Dictionary<SerialId, (IndexedMappingKey Key, ExtendedId Target)>();
        foreach (var mapping in stored)
        {
            var meaning = (mapping.Key, mapping.Target);
            if (meanings.TryGetValue(mapping.Serial, out var prior) && prior != meaning)
                throw new InvalidDataException("Persisted mapping serial identities disagree.");
            meanings[mapping.Serial] = meaning;
        }
        foreach (var mapping in incoming.Where(mapping => !mapping.Serial.IsNull))
        {
            var serial = new SerialId(mapping.Serial.Guid, mapping.Serial.Value);
            var meaning = (Key(mapping), IndexedDocumentGraph.Capture(mapping.Target));
            if (meanings.TryGetValue(serial, out var previous) && previous != meaning)
                throw new InvalidDataException("A mapping serial was reused for a different mapping.");
            meanings[serial] = meaning;
        }
    }

    private static async ValueTask ValidateNewReferencesAsync(IndexedGraphScope scope, ExtendedId index,
        IndexedElementMetadata[] records, IReadOnlyList<StorageIndexMapping> mappings, ExtendedId[] addedIds,
        IReadOnlyDictionary<ExtendedId, DataElement> incoming,
        Loader loader, IIndexedGraphSource source, IndexedDocumentGraph.ParsedFileElements? parsed,
        bool complete, CancellationToken cancellationToken)
    {
        var rooted = mappings.Where(mapping => !mapping.Target.IsNull).Select(mapping => IndexedDocumentGraph.Capture(mapping.Target)).ToHashSet();
        foreach (var mapping in mappings.Where(mapping => mapping.Revision is not null && !mapping.Target.IsNull))
        {
            var target = IndexedDocumentGraph.Capture(mapping.Target);
            var revision = await source.ReadRevisionAsync(scope, target, cancellationToken);
            if (revision is null || revision.Scope != scope || revision.ElementId != target ||
                revision.RevisionId != IndexedDocumentGraph.Capture(mapping.Revision!))
                throw new InvalidDataException("A revision mapping does not match its immutable target.");
        }
        var existingBlobsToVerify = new List<ExtendedId>();
        foreach (var record in records.Where(record => record.Revision is not null))
        {
            var revision = record.Revision!;
            var mapping = await source.FindMappingAsync(scope, index, new(IndexedMappingKind.Revision, Revision: revision.RevisionId), cancellationToken);
            if (mapping?.Target != revision.ElementId) continue;
            rooted.Add(revision.ElementId);
            foreach (var group in revision.ObjectGroups)
            {
                rooted.Add(group);
                var objects = await source.ReadGroupAsync(scope, group, cancellationToken);
                if (objects.IsDefault) throw new InvalidDataException("Missing revision object group.");
                foreach (var obj in objects)
                    if (obj.BlobElement is { } blob)
                    {
                        rooted.Add(blob);
                        if (incoming.TryGetValue(blob, out var incBlob))
                            _ = parsed?.ReadBlob(blob, incBlob) ?? IndexedGraphRecords.ReadBlobView(incBlob);
                        else
                            existingBlobsToVerify.Add(blob);
                    }
            }
        }
        if (existingBlobsToVerify.Count > 0)
        {
            var descriptors = await loader.GetDescriptorsAsync(existingBlobsToVerify, cancellationToken);
            foreach (var blob in existingBlobsToVerify)
                if (descriptors[blob].Type != (uint)DataElementType.ObjectDataBLOBDataElementData)
                    throw new InvalidDataException("A BLOB reference does not identify an object data BLOB element.");
        }
        if (complete && addedIds.Any(id => !rooted.Contains(id)))
            throw new InvalidDataException("A complete metadata upload contains an unrooted new element.");
    }

    private static FsshttpbResponse Response(ulong requestId, PartitionHead partition, PutChangesSubRequestData put,
        DataElement selected, IEnumerable<DataElement> admitted, IEnumerable<ExtendedId> added,
        ImmutableArray<GraphSerialRange> ranges, ulong knowledge)
    {
        DataElement? responseIndex = null;
        if ((put.AdditionalFlagsBits & 1) != 0)
        {
            // Keep the owned snapshot private when returning a mutable response package.
            responseIndex = new(selected.DataElementType,
                new(selected.DataElementExtendedGuid.Value, selected.DataElementExtendedGuid.Guid),
                new(selected.SerialNumber.Guid, selected.SerialNumber.Value)) { Data = selected.Data!.ToArray() };
        }
        var applied = new PutChangesResponse { AppliedStorageIndexID = responseIndex?.DataElementExtendedGuid ?? ExGuid.Null };
        applied.DataElementAdded.AddRange(added.Select(IndexedDocumentGraph.Restore));
        var knowledgeBytes = BinaryKnowledgeBuilder.FromRanges(ranges.Select(range => (range.Namespace, range.First, range.Last)),
            IndexedDocumentGraph.Restore(partition.Identity.CellShort), 0);
        var response = new FsshttpbResponse
        {
            SubResponses = { new() { RequestId = requestId, RequestType = RequestTypes.PutChanges,
                Data = new PutChangesSubResponseData { PutChangesResponse = applied,
                    SerialNumberReassignAllBytes = PutChangesSerialReassignments.Serialize(admitted), KnowledgeBytes = knowledgeBytes } } },
        };
        if (responseIndex is not null)
        {
            response.DataElementPackage = new();
            response.DataElementPackage.DataElements.Add(responseIndex);
        }
        return response;
    }

    private static IndexedPreparedSave Reject(ulong requestId, CellErrorCode code, string message) => new(new()
    { SubResponses = { new() { RequestId = requestId, RequestType = RequestTypes.PutChanges, Status = true,
        Error = new(ErrorType.Cell, (ulong)code, message) } } });

    private sealed class MissingReferencedElementException() : Exception("Missing referenced immutable graph element.");

    private sealed class Loader(IndexedGraphScope scope, IIndexedSaveSource source, IContentStore content,
        StorageLimits limits, IReadOnlyDictionary<ExtendedId, DataElement> incoming, IEnumerable<GraphElementState> known)
    {
        private readonly Dictionary<ExtendedId, GraphElementState> descriptors = known.ToDictionary(element => element.Id);
        private readonly Dictionary<ExtendedId, DataElement> loaded = [];
        public IEnumerable<ExtendedId> LoadedIds => loaded.Keys;
        public ValueTask<DataElement> ReadAsync(ExtendedId id, CancellationToken ct) => incoming.TryGetValue(id, out var element)
            ? ValueTask.FromResult(element) : ReadStoredAsync(id, ct);

        public async ValueTask<IReadOnlyDictionary<ExtendedId, GraphElementState>> GetDescriptorsAsync(
            IEnumerable<ExtendedId> ids, CancellationToken ct)
        {
            var distinct = ids.Distinct().ToArray();
            var missing = distinct.Where(id => !descriptors.ContainsKey(id)).ToArray();
            if (missing.Length > 0)
            {
                var requested = missing.ToHashSet();
                var returned = await source.ReadElementsAsync(scope, missing, ct);
                var byId = new Dictionary<ExtendedId, GraphElementState>(returned.Length);
                foreach (var descriptor in returned)
                {
                    if (!requested.Contains(descriptor.Id) || !byId.TryAdd(descriptor.Id, descriptor))
                        throw new InvalidDataException("Immutable element lookup returned an unexpected identity.");
                }
                foreach (var id in missing)
                {
                    if (!byId.TryGetValue(id, out var descriptor))
                        throw new MissingReferencedElementException();
                    descriptors.Add(id, descriptor);
                }
            }
            return distinct.ToDictionary(id => id, id => descriptors[id]);
        }

        public async ValueTask<DataElement> ReadStoredAsync(ExtendedId id, CancellationToken ct)
        {
            if (loaded.TryGetValue(id, out var element)) return element;
            if (!descriptors.TryGetValue(id, out var descriptor))
            {
                descriptor = (await source.ReadElementsAsync(scope, [id], ct)).SingleOrDefault(value => value.Id == id)
                    ?? throw new MissingReferencedElementException();
                descriptors.Add(id, descriptor);
            }
            var bytes = await content.ReadVerifiedAsync(descriptor.Payload, limits.MaxObjectBytes, ct);
            element = new((DataElementType)descriptor.Type, IndexedDocumentGraph.Restore(id),
                new(descriptor.Serial.Guid, descriptor.Serial.Value)) { Data = bytes };
            loaded.Add(id, element);
            return element;
        }
    }
}
