namespace CellBridge.FssHttpB;

/// <summary>
/// Builds the data elements needed for a Query Changes response so that a
/// protocol client (Word desktop) can download a file's content.
///
/// The wire layouts follow the reference implementation in
/// Interop-TestSuites (SharedAdapter/Stack/FSSHTTPB/BasicType/DataPackage)
/// and the [MS-FSSHTTPB] v20240820 spec sections 2.2.1.12.3 through
/// 2.2.1.12.8 and 2.2.3.1.2.
///
/// A complete file download is described by a small graph of data elements:
/// <list type="bullet">
/// <item>Storage Manifest (root) — declares the schema and the root cell.</item>
/// <item>Cell Manifest — points at the current revision of the cell.</item>
/// <item>Revision Manifest — links the revision to its object group.</item>
/// <item>Object Group — declares the object and carries its raw bytes.</item>
/// <item>Storage Index — identifies the returned cell storage.</item>
/// </list>
/// </summary>
public static class StorageManifestBuilder
{
    /// <summary>
    /// Builds the compact StorageIndex data element used by SharePoint's
    /// 13/11 knowledge-sensitive QueryChanges responses.  A response that
    /// already has the requested partition in its knowledge contains this
    /// element only; it does not repeat the manifest or object data graph.
    /// </summary>
    /// <param name="dataElementGuid">The storage-index data-element ID.</param>
    /// <param name="serialNumber">The data-element serial number.</param>
    /// <param name="emitNullManifestMapping">When true, emits the two-byte
    /// null manifest mapping used by the captured Metadata response.  When
    /// false, emits the empty mapping used by the captured FileContents
    /// response.</param>
    public static DataElement BuildStorageIndexDataElement(
        ExGuid dataElementGuid,
        SerialNumber serialNumber,
        bool emitNullManifestMapping = true)
    {
        ArgumentNullException.ThrowIfNull(dataElementGuid);
        ArgumentNullException.ThrowIfNull(serialNumber);

        // A FileContents StorageIndexDataElementData has no manifest mapping
        // object at all.  SharePoint's captured 13/11 response starts the
        // data payload with the next mapping/end marker; emitting a zero
        // length StorageIndexManifestMapping header (even with an empty
        // payload) shifts the remainder of the response and is rejected by
        // Word.  Metadata responses use the explicit null mapping.
        byte[] data = [];
        if (emitNullManifestMapping)
        {
            const int mappingLength = 2; // The null ExGUID and serial each occupy one byte.
            var payload = new BinaryWriterEx(sizeof(ushort) + mappingLength);
            StreamObjectHeaderStart.WriteStart16Bit(payload, StreamObjectTypeHeaderStart.StorageIndexManifestMapping,
                mappingLength);
            payload.WriteByte(0);
            payload.WriteByte(0);
            data = payload.MoveToArray();
        }

        return new DataElement(
            DataElementType.StorageIndexDataElementData,
            dataElementGuid,
            serialNumber)
        {
            Data = data,
        };
    }

    /// <summary>
    /// Builds a StorageIndex that resolves the manifest, cell, and revision
    /// elements in one QueryChanges graph.
    /// </summary>
    public static DataElement BuildStorageIndexDataElement(
        ExGuid dataElementGuid,
        SerialNumber serialNumber,
        ExGuid manifestMapping,
        SerialNumber manifestMappingSerial,
        CellId cellId,
        ExGuid cellMapping,
        SerialNumber cellMappingSerial,
        ExGuid revision,
        ExGuid revisionMapping,
        SerialNumber revisionMappingSerial)
    {
        ArgumentNullException.ThrowIfNull(dataElementGuid);
        ArgumentNullException.ThrowIfNull(serialNumber);
        ArgumentNullException.ThrowIfNull(manifestMapping);
        ArgumentNullException.ThrowIfNull(manifestMappingSerial);
        ArgumentNullException.ThrowIfNull(cellId);
        ArgumentNullException.ThrowIfNull(cellMapping);
        ArgumentNullException.ThrowIfNull(cellMappingSerial);
        ArgumentNullException.ThrowIfNull(revision);
        ArgumentNullException.ThrowIfNull(revisionMapping);
        ArgumentNullException.ThrowIfNull(revisionMappingSerial);

        int manifestLength = manifestMapping.GetSerializedLength() + manifestMappingSerial.GetSerializedLength();
        int cellLength = cellId.GetSerializedLength() + cellMapping.GetSerializedLength()
            + cellMappingSerial.GetSerializedLength();
        int revisionLength = revision.GetSerializedLength() + revisionMapping.GetSerializedLength()
            + revisionMappingSerial.GetSerializedLength();
        var payload = new BinaryWriterEx(3 * sizeof(ushort) + manifestLength + cellLength + revisionLength);

        StreamObjectHeaderStart.WriteStart16Bit(payload, StreamObjectTypeHeaderStart.StorageIndexManifestMapping, manifestLength);
        manifestMapping.Serialize(payload);
        manifestMappingSerial.Serialize(payload);

        StreamObjectHeaderStart.WriteStart16Bit(payload, StreamObjectTypeHeaderStart.StorageIndexCellMapping, cellLength);
        cellId.Serialize(payload);
        cellMapping.Serialize(payload);
        cellMappingSerial.Serialize(payload);

        StreamObjectHeaderStart.WriteStart16Bit(payload, StreamObjectTypeHeaderStart.StorageIndexRevisionMapping, revisionLength);
        revision.Serialize(payload);
        revisionMapping.Serialize(payload);
        revisionMappingSerial.Serialize(payload);

        return new DataElement(
            DataElementType.StorageIndexDataElementData,
            dataElementGuid,
            serialNumber)
        {
            Data = payload.MoveToArray(),
        };
    }

    /// <summary>Creates the data-element-only 13/11 response shape.</summary>
    public static FsshttpbResponse BuildStorageIndexOnlyQueryChangesResponse(
        ulong requestId,
        ExGuid storageIndex,
        ulong knowledgeSequence,
        bool emitNullManifestMapping = true,
        bool includeCellKnowledge = true,
        ExGuid? waterlineCellStorage = null)
    {
        ArgumentNullException.ThrowIfNull(storageIndex);
        var serialGuid = storageIndex.Guid == Guid.Empty ? Guid.NewGuid() : storageIndex.Guid;
        var element = BuildStorageIndexDataElement(
            storageIndex,
            new SerialNumber(serialGuid, storageIndex.Value + 1),
            emitNullManifestMapping);

        return new FsshttpbResponse
        {
            ProtocolVersion = 13,
            MinimumVersion = 11,
            DataElementPackage = new DataElementPackage { DataElements = { element } },
            SubResponses =
            {
                new FsshttpbSubResponse
                {
                    RequestId = requestId,
                    RequestType = RequestTypes.QueryChanges,
                    Status = false,
                    Data = new QueryChangesSubResponseData
                    {
                        StorageIndexExtendedGuid = storageIndex,
                        CellKnowledgeCellGuid = storageIndex.Guid,
                        CellKnowledgeTo = knowledgeSequence,
                        IncludeCellKnowledge = includeCellKnowledge,
                        WaterlineCellStorageExtendedGuid = waterlineCellStorage,
                        Waterline = knowledgeSequence,
                    },
                },
            },
        };
    }

    /// <summary>Stable identifiers supplied by a document store.</summary>
    public sealed record StableIdentity(
        ExGuid StorageManifestGuid,
        ExGuid CellManifestGuid,
        ExGuid RevisionManifestGuid,
        ExGuid ObjectGroupGuid,
        ExGuid ObjectDataBlobGuid,
        ExGuid ObjectGuid,
        ExGuid RevisionId,
        CellId CellId,
        Guid SerialGuid);

    public static FsshttpbResponse BuildQueryChangesResponse(
        ulong requestId,
        byte[] fileContent,
        StableIdentity identity,
        ulong knowledgeSequence)
        => BuildQueryChangesResponse(requestId, fileContent,
            identity.StorageManifestGuid,
            identity.CellManifestGuid,
            identity.RevisionManifestGuid,
            identity.ObjectGroupGuid,
            identity.ObjectDataBlobGuid,
            identity.ObjectGuid,
            identity.RevisionId,
            identity.CellId,
            identity.SerialGuid,
            knowledgeSequence);

    /// <summary>
    /// The storage manifest schema GUID used by SharePoint and by the
    /// MS-FSSHTTPB interop stack. This is a protocol identity, rather than a
    /// per-document value.
    /// </summary>
    public static readonly Guid StorageManifestSchemaGuid =
        new("0EB93394-571D-41E9-AAD3-880D92D31955");

    /// <summary>The fixed root GUID used by the storage and revision manifests.</summary>
    public static readonly Guid RootExtendedGuid =
        new("84DEFAB9-AAA3-4A0D-A3A8-520C77AC7073");

    /// <summary>The fixed second extended GUID used by the root cell ID.</summary>
    public static readonly Guid CellSecondExtendedGuid =
        new("6F2A4665-42C8-46C7-BAB4-E28FDCE1E32B");

    /// <summary>
    /// Builds an Object Data BLOB data element whose payload is the raw file
    /// content. [MS-FSSHTTPB] section 2.2.1.12.8.
    ///
    /// Wire layout of the data element payload:
    /// <code>
    /// Object Data BLOB (16/32-bit Stream Object Header, type 0x02)
    /// Data (variable): the raw file bytes
    /// </code>
    /// </summary>
    /// <param name="dataElementGuid">The extended GUID identifying this data element.</param>
    /// <param name="serialNumber">The serial number of this data element.</param>
    /// <param name="content">The raw file bytes to serve.</param>
    /// <returns>A data element of type <see cref="DataElementType.ObjectDataBLOBDataElementData"/>.</returns>
    public static DataElement BuildObjectDataBlobDataElement(
        ExGuid dataElementGuid,
        SerialNumber serialNumber,
        byte[] content)
    {
        ArgumentNullException.ThrowIfNull(content);

        // Object Data BLOB stream object: header + raw data.
        int headerSize = StreamObjectHeaderStart.Get32BitHeaderSize(content.Length);
        var payloadWriter = new BinaryWriterEx(checked(headerSize + content.Length));
        StreamObjectHeaderStart.WriteStart32Bit(payloadWriter, StreamObjectTypeHeaderStart.ObjectDataBLOB, content.Length);
        payloadWriter.WriteBytes(content);

        return new DataElement(
            DataElementType.ObjectDataBLOBDataElementData,
            dataElementGuid,
            serialNumber)
        {
            Data = payloadWriter.MoveToArray(),
        };
    }

    /// <summary>
    /// Builds a Storage Manifest data element. [MS-FSSHTTPB] section 2.2.1.12.3.
    ///
    /// Wire layout of the data element payload:
    /// <code>
    /// Storage Manifest Schema GUID (16-bit header, type 0x0C) + GUID (16 bytes)
    /// Storage Manifest Root Declare (16-bit header, type 0x07)
    ///   Root Extended GUID (variable)
    ///   Cell ID (variable)
    /// </code>
    /// </summary>
    /// <param name="dataElementGuid">The extended GUID identifying this data element.</param>
    /// <param name="serialNumber">The serial number of this data element.</param>
    /// <param name="rootDeclare">The root storage manifest extended GUID.</param>
    /// <param name="cellId">The cell identifier for the root declare.</param>
    /// <returns>A data element of type <see cref="DataElementType.StorageManifestDataElementData"/>.</returns>
    public static DataElement BuildStorageManifestDataElement(
        ExGuid dataElementGuid,
        SerialNumber serialNumber,
        ExGuid rootDeclare,
        CellId cellId)
    {
        const int schemaLength = 16;
        int rootLength = rootDeclare.GetSerializedLength() + cellId.GetSerializedLength();
        var payloadWriter = new BinaryWriterEx(2 * sizeof(ushort) + schemaLength + rootLength);

        // Storage Manifest Schema GUID: 16-bit header + 16 raw GUID bytes.
        StreamObjectHeaderStart.WriteStart16Bit(payloadWriter,
            StreamObjectTypeHeaderStart.StorageManifestSchemaGUID, schemaLength);
        ExGuid.WriteGuid(payloadWriter, StorageManifestSchemaGuid);

        // Storage Manifest Root Declare: 16-bit header + Root ExGuid + Cell ID.
        StreamObjectHeaderStart.WriteStart16Bit(payloadWriter, StreamObjectTypeHeaderStart.StorageManifestRootDeclare, rootLength);
        rootDeclare.Serialize(payloadWriter);
        cellId.Serialize(payloadWriter);

        return new DataElement(
            DataElementType.StorageManifestDataElementData,
            dataElementGuid,
            serialNumber)
        {
            Data = payloadWriter.MoveToArray(),
        };
    }

    /// <summary>
    /// Builds a Cell Manifest data element. [MS-FSSHTTPB] section 2.2.1.12.4.
    ///
    /// Wire layout of the data element payload:
    /// <code>
    /// Cell Manifest Current Revision (16-bit header, type 0x0B)
    ///   Cell Manifest Current Revision Extended GUID (variable)
    /// </code>
    /// </summary>
    /// <param name="dataElementGuid">The extended GUID identifying this data element.</param>
    /// <param name="serialNumber">The serial number of this data element.</param>
    /// <param name="currentRevision">The extended GUID of the current revision.</param>
    /// <returns>A data element of type <see cref="DataElementType.CellManifestDataElementData"/>.</returns>
    public static DataElement BuildCellManifestDataElement(
        ExGuid dataElementGuid,
        SerialNumber serialNumber,
        ExGuid currentRevision)
    {
        // Cell Manifest Current Revision: 16-bit header + revision ExGuid.
        int revisionLength = currentRevision.GetSerializedLength();
        var payloadWriter = new BinaryWriterEx(sizeof(ushort) + revisionLength);
        StreamObjectHeaderStart.WriteStart16Bit(payloadWriter,
            StreamObjectTypeHeaderStart.CellManifestCurrentRevision, revisionLength);
        currentRevision.Serialize(payloadWriter);

        return new DataElement(
            DataElementType.CellManifestDataElementData,
            dataElementGuid,
            serialNumber)
        {
            Data = payloadWriter.MoveToArray(),
        };
    }

    /// <summary>
    /// Builds a Revision Manifest data element. [MS-FSSHTTPB] section 2.2.1.12.5.
    ///
    /// Wire layout of the data element payload:
    /// <code>
    /// Revision Manifest (16-bit header, type 0x1A)
    ///   Revision ID (variable)
    ///   Base Revision ID (variable)
    /// Revision Manifest Root Declare (16-bit header, type 0x0A)
    ///   Root Extended GUID (variable)
    ///   Object Extended GUID (variable)
    /// Revision Manifest Object Group References (16-bit header, type 0x19)
    ///   Object Group Extended GUID (variable)
    /// </code>
    /// </summary>
    /// <param name="dataElementGuid">The extended GUID identifying this data element.</param>
    /// <param name="serialNumber">The serial number of this data element.</param>
    /// <param name="revisionId">The revision identifier this element represents.</param>
    /// <param name="baseRevisionId">The base revision identifier (may be <see cref="ExGuid.Null"/>).</param>
    /// <param name="rootDeclare">The root revision extended GUID.</param>
    /// <param name="objectDeclare">The object extended GUID for the root declare.</param>
    /// <param name="objectGroup">The object group extended GUID reference.</param>
    /// <returns>A data element of type <see cref="DataElementType.RevisionManifestDataElementData"/>.</returns>
    public static DataElement BuildRevisionManifestDataElement(
        ExGuid dataElementGuid,
        SerialNumber serialNumber,
        ExGuid revisionId,
        ExGuid baseRevisionId,
        ExGuid rootDeclare,
        ExGuid objectDeclare,
        ExGuid objectGroup)
        => BuildRevisionManifestDataElement(
            dataElementGuid, serialNumber, revisionId, baseRevisionId,
            rootDeclare, objectDeclare, new[] { objectGroup });

    /// <summary>Builds a revision manifest with all referenced object groups.</summary>
    public static DataElement BuildRevisionManifestDataElement(
        ExGuid dataElementGuid,
        SerialNumber serialNumber,
        ExGuid revisionId,
        ExGuid baseRevisionId,
        ExGuid rootDeclare,
        ExGuid objectDeclare,
        IEnumerable<ExGuid> objectGroups)
        => BuildRevisionManifestDataElement(dataElementGuid, serialNumber, revisionId, baseRevisionId,
            [new RevisionRootReference(rootDeclare, objectDeclare)], objectGroups);

    internal static DataElement BuildRevisionManifestDataElement(
        ExGuid dataElementGuid, SerialNumber serialNumber, ExGuid revisionId, ExGuid baseRevisionId,
        IEnumerable<RevisionRootReference> roots, IEnumerable<ExGuid> objectGroups)
    {
        ArgumentNullException.ThrowIfNull(objectGroups);
        var payloadWriter = new BinaryWriterEx();

        // Revision Manifest: 16-bit header + Revision ID + Base Revision ID.
        int manifestLength = revisionId.GetSerializedLength() + baseRevisionId.GetSerializedLength();
        StreamObjectHeaderStart.WriteStart16Bit(payloadWriter, StreamObjectTypeHeaderStart.RevisionManifest, manifestLength);
        revisionId.Serialize(payloadWriter);
        baseRevisionId.Serialize(payloadWriter);

        // Revision Manifest Root Declare: 16-bit header + Root ExGuid + Object ExGuid.
        foreach (var (rootDeclare, objectDeclare) in roots)
        {
            int rootLength = rootDeclare.GetSerializedLength() + objectDeclare.GetSerializedLength();
            StreamObjectHeaderStart.WriteStart16Bit(payloadWriter, StreamObjectTypeHeaderStart.RevisionManifestRootDeclare, rootLength);
            rootDeclare.Serialize(payloadWriter);
            objectDeclare.Serialize(payloadWriter);
        }

        // Revision Manifest Object Group References: one object-group ExGuid
        // per reference, in the order supplied by the caller.
        foreach (var objectGroup in objectGroups)
        {
            ArgumentNullException.ThrowIfNull(objectGroup);
            StreamObjectHeaderStart.WriteStart16Bit(payloadWriter,
                StreamObjectTypeHeaderStart.RevisionManifestObjectGroupReferences,
                objectGroup.GetSerializedLength());
            objectGroup.Serialize(payloadWriter);
        }

        return new DataElement(
            DataElementType.RevisionManifestDataElementData,
            dataElementGuid,
            serialNumber)
        {
            Data = payloadWriter.MoveToArray(),
        };
    }

    /// <summary>
    /// Builds an Object Group data element. [MS-FSSHTTPB] section 2.2.1.12.6.
    ///
    /// Wire layout of the data element payload:
    /// <code>
    /// Object Group Declarations (compound, type 0x1D)
    ///   Object Group Object Declare (16-bit header, type 0x18)
    ///     Object Extended GUID, Object Partition ID, Object Data Size,
    ///     Object References Count, Cell References Count
    ///   Object Group Declarations End (8-bit header, type 0x1D)
    /// Object Group Data (compound, type 0x1E)
    ///   Object Group Object Data (16/32-bit header, type 0x16)
    ///     Object Extended GUID Array, Cell ID Array, Data (Binary Item)
    ///   Object Group Data End (8-bit header, type 0x1E)
    /// </code>
    /// </summary>
    /// <param name="dataElementGuid">The extended GUID identifying this data element.</param>
    /// <param name="serialNumber">The serial number of this data element.</param>
    /// <param name="objectGuid">The extended GUID of the declared object.</param>
    /// <param name="objectDataSize">The size in bytes of the object's binary data.</param>
    /// <param name="objectData">The object's binary data (opaque to this protocol).</param>
    /// <returns>A data element of type <see cref="DataElementType.ObjectGroupDataElementData"/>.</returns>
    public static DataElement BuildObjectGroupDataElement(
        ExGuid dataElementGuid,
        SerialNumber serialNumber,
        ExGuid objectGuid,
        ulong objectDataSize,
        byte[] objectData)
    {
        ArgumentNullException.ThrowIfNull(objectData);

        return new DataElement(DataElementType.ObjectGroupDataElementData, dataElementGuid, serialNumber)
        {
            Data = FileObjectGroupSerializer.SerializeOpaque(objectGuid, objectDataSize, objectData),
        };
    }

    /// <summary>
    /// Builds a complete Query Changes response that serves the given file
    /// content. [MS-FSSHTTPB] sections 2.2.1.12.3 through 2.2.1.12.8 and
    /// 2.2.3.1.2.
    ///
    /// The response contains a single sub-response of type
    /// <see cref="RequestTypes.QueryChanges"/> whose
    /// <see cref="QueryChangesSubResponseData.StorageIndexExtendedGuid"/>
    /// identifies the cell storage whose knowledge is returned. The
    /// <see cref="FsshttpbResponse.DataElementPackage"/> carries the full
    /// data element graph:
    /// <list type="number">
    /// <item>Storage Manifest (root) — schema GUID + root cell declare.</item>
    /// <item>Cell Manifest — current revision.</item>
    /// <item>Revision Manifest — revision + object group reference.</item>
    /// <item>Object Group — object declaration + raw file bytes.</item>
    /// <item>Storage Index — identifies the returned cell storage.</item>
    /// </list>
    /// All extended GUIDs and serial numbers are freshly generated.
    /// </summary>
    /// <param name="requestId">The ID of the sub-request this response answers.</param>
    /// <param name="fileContent">The raw file bytes to serve.</param>
    /// <returns>A complete <see cref="FsshttpbResponse"/>.</returns>
    public static FsshttpbResponse BuildQueryChangesResponse(
        ulong requestId,
        byte[] fileContent)
        => BuildQueryChangesResponse(requestId, fileContent, null, null, null, null, null, null, null, null, null, null);

    /// <summary>Builds a response using stable document protocol identity.</summary>
    public static FsshttpbResponse BuildQueryChangesResponse(
        ulong requestId,
        byte[] fileContent,
        ExGuid? storageManifestGuid,
        ExGuid? cellManifestGuid,
        ExGuid? revisionManifestGuid,
        ExGuid? objectGroupGuid,
        ExGuid? objectDataBlobGuid,
        ExGuid? objectGuid,
        ExGuid? revisionId,
        CellId? cellId,
        Guid? serialGuid,
        ulong? knowledgeSequence)
    {
        ArgumentNullException.ThrowIfNull(fileContent);

        var identity = new StableIdentity(
            storageManifestGuid ?? new ExGuid(1, Guid.NewGuid()),
            cellManifestGuid ?? new ExGuid(2, Guid.NewGuid()),
            revisionManifestGuid ?? new ExGuid(3, Guid.NewGuid()),
            objectGroupGuid ?? new ExGuid(4, Guid.NewGuid()),
            objectDataBlobGuid ?? new ExGuid(5, Guid.NewGuid()),
            objectGuid ?? new ExGuid(6, Guid.NewGuid()),
            revisionId ?? new ExGuid(7, Guid.NewGuid()),
            cellId ?? new CellId(new ExGuid(1, RootExtendedGuid), new ExGuid(1, CellSecondExtendedGuid)),
            serialGuid ?? Guid.NewGuid());
        var group = FileObjectGroupSerializer.SerializeOpaque(identity.ObjectGuid, (ulong)fileContent.Length, fileContent);
        return BuildResponse(requestId, identity, knowledgeSequence ?? (ulong)fileContent.Length, group);
    }

    // File nodes and opaque objects share the same manifest and index. Build only the selected group.
    internal static FsshttpbResponse BuildResponse(ulong requestId, StableIdentity identity,
        ulong knowledgeSequence, byte[] objectGroupData, IReadOnlyList<ExGuid>? additionalGroupIds = null,
        IReadOnlyList<DataElement>? additionalGroups = null)
    {
        var (storageManifest, cellManifest, revisionManifest, objectGroup, objectDataBlob, objectIdentifier,
            revision, cell, serial) = identity;
        // The example Knowledge entries use the 3-byte compact integer form.
        ulong responseKnowledge = Math.Max(knowledgeSequence, 73507UL);

        // The manifest data-element IDs are document-specific, but the root
        // declared by both StorageManifest and RevisionManifest is the fixed
        // protocol root. SharePoint emits ExGuid(2, RootExtendedGuid) here.
        var manifestRoot = new ExGuid(2, RootExtendedGuid);

        var storageManifestSerial = new SerialNumber(serial, 1);
        var cellManifestSerial = new SerialNumber(serial, 2);
        var revisionManifestSerial = new SerialNumber(serial, 3);
        var objectGroupSerial = new SerialNumber(serial, 4);
        var objectDataBlobSerial = new SerialNumber(serial, 5UL + (ulong)(additionalGroupIds?.Count ?? 0));

        var storageManifestElement = BuildStorageManifestDataElement(
            storageManifest, storageManifestSerial, manifestRoot, cell);

        var cellManifestElement = BuildCellManifestDataElement(
            cellManifest, cellManifestSerial, revision);

        var revisionManifestElement = BuildRevisionManifestDataElement(
            revisionManifest, revisionManifestSerial,
            revision, ExGuid.Null,
            manifestRoot, objectIdentifier, additionalGroupIds is null ? [objectGroup] : additionalGroupIds.Prepend(objectGroup));

        var objectGroupElement = new DataElement(DataElementType.ObjectGroupDataElementData, objectGroup, objectGroupSerial)
        {
            Data = objectGroupData,
        };

        // The file bytes are carried by ObjectGroupObjectData. An
        // ObjectDataBLOB is a different graph form and must not be appended
        // as an orphan element: SharePoint's QueryChanges graph references
        // the object group from the revision manifest and the object group
        // carries the object data itself.
        var storageIndexElement = BuildStorageIndexDataElement(
            objectDataBlob,
            objectDataBlobSerial,
            storageManifest,
            storageManifestSerial,
            cell,
            cellManifest,
            cellManifestSerial,
            revision,
            revisionManifest,
            revisionManifestSerial);

        var package = new DataElementPackage
        {
            DataElements =
            {
                storageManifestElement,
                cellManifestElement,
                revisionManifestElement,
                objectGroupElement,
            },
        };
        if (additionalGroups is not null) package.DataElements.AddRange(additionalGroups);
        package.DataElements.Add(storageIndexElement);

        // Build the sub-response.
        var subResponse = new FsshttpbSubResponse
        {
            RequestId = requestId,
            RequestType = RequestTypes.QueryChanges,
            Status = false,
            Data = new QueryChangesSubResponseData
            {
                StorageIndexExtendedGuid = objectDataBlob,
                CellKnowledgeCellGuid = cell.LongId.Guid,
                CellKnowledgeTo = responseKnowledge,
                Waterline = responseKnowledge + 2000,
            },
        };

        return new FsshttpbResponse
        {
            Status = false,
            DataElementPackage = package,
            SubResponses = { subResponse },
        };
    }
}
