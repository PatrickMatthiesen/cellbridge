namespace CellBridge.FssHttpB;

/// <summary>
/// The FSSHTTPB response — the binary payload of the SOAP Cell subresponse.
/// [MS-FSSHTTPB] section 2.2.2.2.1.
/// Wire layout: ProtocolVersion (2), MinimumVersion (2), Signature (8),
/// ResponseStart header, Status byte, optional DataElementPackage,
/// sub-responses, ResponseEnd header.
/// </summary>
public sealed class FsshttpbResponse
{
    private const int ResponsePrefixLength = 2 + 2 + 8 + 4 + 1;

    /// <summary>Constant response signature.</summary>
    public const ulong ResponseSignature = 0x9B069439F329CF9D;

    /// <summary>Creates an empty response with the required header values.</summary>
    public FsshttpbResponse()
    {
        ProtocolVersion = FsshttpbCellRequest.CurrentProtocolVersion;
        MinimumVersion = FsshttpbCellRequest.MinimumProtocolVersion;
        Signature = ResponseSignature;
        SubResponses = new List<FsshttpbSubResponse>();
    }

    /// <summary>Protocol schema version (MUST be 12).</summary>
    public ushort ProtocolVersion { get; set; }

    /// <summary>Oldest compatible schema version (MUST be 11).</summary>
    public ushort MinimumVersion { get; set; }

    /// <summary>Constant response signature (0x9B069439F329CF9D).</summary>
    public ulong Signature { get; set; }

    /// <summary>True when the whole response failed and a ResponseError follows.</summary>
    public bool Status { get; set; }

    /// <summary>The response error when <see cref="Status"/> is true.</summary>
    public ResponseError? Error { get; set; }

    /// <summary>Optional data element package carrying data for Query Changes responses.</summary>
    public DataElementPackage? DataElementPackage { get; set; }

    /// <summary>The sub-responses, one per sub-request.</summary>
    public List<FsshttpbSubResponse> SubResponses { get; set; }

    /// <summary>Serializes the response to the writer.</summary>
    public void Serialize(BinaryWriterEx writer) => Serialize(writer, FsshttpbSerializationProfile.Current);

    /// <summary>Serializes the response using the selected wire profile.</summary>
    public void Serialize(BinaryWriterEx writer, FsshttpbSerializationProfile profile)
    {
        SerializePrefix(writer, profile);
        if (!Status)
            DataElementPackage?.Serialize(writer, profile);
        SerializeSuffix(writer);
    }

    private void SerializePrefix(BinaryWriterEx writer, FsshttpbSerializationProfile profile)
    {
        writer.WriteUInt16(profile.ProtocolVersion());
        writer.WriteUInt16(profile.MinimumVersion());
        writer.WriteUInt64(Signature);

        // Response compound object start (Length 1 = the status byte).
        StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.FsshttpbResponse, 1);

        // Status byte: bit 0 = status, bits 1-7 reserved.
        writer.WriteByte(Status ? (byte)0x01 : (byte)0x00);
    }

    private void SerializeSuffix(BinaryWriterEx writer)
    {
        if (Status)
        {
            if (Error is null)
            {
                throw new InvalidOperationException("A failed response MUST include a ResponseError.");
            }

            Error.Serialize(writer);
        }
        else
        {
            foreach (var subResponse in SubResponses)
            {
                subResponse.Serialize(writer);
            }
        }

        // Response compound object end.
        StreamObjectHeaderEnd.WriteEnd16Bit(writer, StreamObjectTypeHeaderEnd.Response);
    }

    private bool OwnsWriter() => Status || SubResponses.TrueForAll(static subResponse => subResponse.Status || subResponse.Data is
            null or QueryAccessSubResponseData or QueryChangesSubResponseData or PutChangesSubResponseData
                or AllocateExtendedGuidRangeSubResponseData or GetCollabVectorClockResponseData or UnknownSubResponseData);

    /// <summary>Prepares wire framing and borrows element buffers until the caller finishes writing.</summary>
    public IReadOnlyList<ReadOnlyMemory<byte>> PrepareSegments(
        FsshttpbSerializationProfile profile = FsshttpbSerializationProfile.Current)
    {
        // Third-party subresponses can inspect or retain the complete writer.
        if (!OwnsWriter()) return [ToByteArray(profile)];
        var framing = new BinaryWriterEx();
        var borrowed = new List<(int Offset, ReadOnlyMemory<byte> Payload)>();
        SerializePrefix(framing, profile);
        if (!Status)
            DataElementPackage?.Serialize(framing, profile, borrowed);
        SerializeSuffix(framing);

        // Take slices only after all writes, as the framing buffer can grow.
        var metadata = framing.WrittenMemory;
        var segments = new ReadOnlyMemory<byte>[borrowed.Count * 2 + 1];
        int start = 0, index = 0;
        foreach (var (offset, payload) in borrowed)
        {
            segments[index++] = metadata[start..offset];
            segments[index++] = payload;
            start = offset;
        }
        segments[index] = metadata[start..];
        return segments;
    }

    // Prepare all framing before exposing the message. The payload source owns
    // the bytes and can write them without materializing the full package.
    internal (long Length, Func<Stream, CancellationToken, ValueTask> Write) PrepareStreamedPackage(
        FsshttpbSerializationProfile profile, Func<DataElement, long> payloadLength,
        Func<DataElement, Stream, CancellationToken, ValueTask> writePayload, CancellationToken cancellationToken)
    {
        if (Status || DataElementPackage is null || !OwnsWriter())
            throw new InvalidOperationException("Streaming requires a successful response with a data element package and built-in operations.");

        var framing = new BinaryWriterEx();
        bool legacy = profile.UsesSharePointLegacyDataElementFraming();
        SerializePrefix(framing, profile);
        FssHttpB.DataElementPackage.WritePrefix(framing, legacy);
        var payloads = new List<(int Offset, DataElement Element)>(DataElementPackage.DataElements.Count);
        long length = 0;
        foreach (var element in DataElementPackage.DataElements)
        {
            cancellationToken.ThrowIfCancellationRequested();
            element.WritePrefix(framing, legacy);
            long size = payloadLength(element);
            if (size != 0) payloads.Add((framing.Length, element));
            length = checked(length + size);
            DataElement.WriteEnd(framing, legacy);
        }
        FssHttpB.DataElementPackage.WriteEnd(framing, legacy);
        SerializeSuffix(framing);
        var metadata = framing.WrittenMemory;
        return (checked(length + metadata.Length), Write);

        async ValueTask Write(Stream destination, CancellationToken token)
        {
            int start = 0;
            foreach (var (offset, element) in payloads)
            {
                token.ThrowIfCancellationRequested();
                await destination.WriteAsync(metadata[start..offset], token).ConfigureAwait(false);
                await writePayload(element, destination, token).ConfigureAwait(false);
                start = offset;
            }
            token.ThrowIfCancellationRequested();
            await destination.WriteAsync(metadata[start..], token).ConfigureAwait(false);
        }
    }

    /// <summary>Writes the response at the current stream position and leaves the stream open.</summary>
    public async ValueTask WriteToAsync(Stream destination,
        FsshttpbSerializationProfile profile = FsshttpbSerializationProfile.Current,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(destination);
        cancellationToken.ThrowIfCancellationRequested();
        foreach (var segment in PrepareSegments(profile))
        {
            cancellationToken.ThrowIfCancellationRequested();
            await destination.WriteAsync(segment, cancellationToken).ConfigureAwait(false);
        }
    }

    /// <summary>Serializes the response to a byte array.</summary>
    public byte[] ToByteArray() => ToByteArray(FsshttpbSerializationProfile.Current);

    /// <summary>Serializes the response using the selected wire profile.</summary>
    public byte[] ToByteArray(FsshttpbSerializationProfile profile)
    {
        _ = profile.ProtocolVersion();
        int initialCapacity = EstimateInitialCapacity(out long packageCapacity);
        bool ownsWriter = OwnsWriter();
        if (ownsWriter && initialCapacity > 0 && packageCapacity >= DataElementPackage.LargePackageThreshold
            && DataElementPackage is { } package
            && TrySerializeLargePackage(profile, package, initialCapacity - (int)packageCapacity) is { } bytes)
        {
            return bytes;
        }

        var writer = new BinaryWriterEx(initialCapacity);
        Serialize(writer, profile);
        // A custom payload can inspect and retain the complete writer.
        return ownsWriter ? writer.MoveToArray() : writer.ToArray();
    }

    private byte[]? TrySerializeLargePackage(
        FsshttpbSerializationProfile profile, DataElementPackage package, int suffixCapacity)
    {
        long packageLength = package.GetSerializedLength(profile);
        if (packageLength < DataElementPackage.LargePackageThreshold)
            return null;

        var suffix = new BinaryWriterEx(suffixCapacity);
        SerializeSuffix(suffix);

        long length = ResponsePrefixLength + packageLength + suffix.Length;
        if (length > Array.MaxLength)
            return null;

        var writer = new BinaryWriterEx((int)length);
        SerializePrefix(writer, profile);
        package.Serialize(writer, profile);
        suffix.CopyTo(writer);
        return writer.MoveToArray();
    }

    /// <summary>Serializes the response to a base64 string (as used in the SOAP payload).</summary>
    public string ToBase64() => ToBase64(FsshttpbSerializationProfile.Current);

    /// <summary>Serializes the response as base64 using the selected profile.</summary>
    public string ToBase64(FsshttpbSerializationProfile profile)
    {
        _ = profile.ProtocolVersion();
        var writer = new BinaryWriterEx(EstimateInitialCapacity(out _));
        Serialize(writer, profile);
        return Convert.ToBase64String(writer.WrittenSpan);
    }

    private int EstimateInitialCapacity(out long packageCapacity)
    {
        packageCapacity = 0;
        if (Status)
            return 0;

        // Count already encoded payloads without another serialization pass.
        // Leave small variable headers to the growable writer.
        packageCapacity = DataElementPackage?.EstimateCapacity() ?? 0;
        long estimate = 32 + packageCapacity + SubResponses.Count * 128L;
        foreach (var response in SubResponses)
        {
            if (response.Data is QueryChangesSubResponseData query)
                estimate += query.KnowledgeBytes?.Length ?? 0;
            else if (response.Data is PutChangesSubResponseData put)
            {
                estimate += put.KnowledgeBytes?.Length ?? 0;
                estimate += put.SerialNumberReassignAllBytes?.Length ?? 0;
                estimate += put.PutChangesResponse?.RawBytes?.Length ?? 0;
            }
        }
        return estimate <= Array.MaxLength ? (int)estimate : 0;
    }

    /// <summary>Deserializes one complete binary response, with no trailing bytes.</summary>
    public static FsshttpbResponse FromBytes(ReadOnlyMemory<byte> bytes)
    {
        var reader = new BinaryReaderEx(bytes);
        var response = Deserialize(reader);
        if (reader.Remaining != 0)
            throw new InvalidDataException("Unexpected bytes after the FSSHTTPB response.");
        return response;
    }

    /// <summary>Deserializes a response from the reader.</summary>
    public static FsshttpbResponse Deserialize(BinaryReaderEx reader)
    {
        var response = new FsshttpbResponse
        {
            ProtocolVersion = reader.ReadUInt16(),
            MinimumVersion = reader.ReadUInt16(),
            Signature = reader.ReadUInt64(),
        };

        if (response.Signature != ResponseSignature)
        {
            throw new InvalidDataException(
                $"Invalid response signature 0x{response.Signature:X16}; expected 0x{ResponseSignature:X16}.");
        }

        var responseStart = StreamObjectHeaderStart.Parse(reader);
        if (responseStart.Type != StreamObjectTypeHeaderStart.FsshttpbResponse)
        {
            throw new InvalidDataException($"Expected FsshttpbResponse header, got {responseStart.Type}.");
        }

        if (responseStart.Length != 1)
            throw new InvalidDataException($"FsshttpbResponse must have a one-byte fixed payload, got {responseStart.Length}.");

        byte statusByte = reader.ReadByte();
        response.Status = (statusByte & 0x1) == 0x1;

        if (response.Status)
        {
            response.Error = ResponseError.Deserialize(reader);
        }
        else
        {
            while (!StreamObjectHeaderEnd.IsNext(reader))
            {
                var header = StreamObjectHeaderStart.Parse(reader);
                if (header.Type == StreamObjectTypeHeaderStart.DataElementPackage &&
                    response.DataElementPackage is null && response.SubResponses.Count == 0)
                {
                    response.DataElementPackage = DataElementPackage.Deserialize(reader, header);
                }
                else if (header.Type == StreamObjectTypeHeaderStart.FsshttpbSubResponse)
                {
                    response.SubResponses.Add(FsshttpbSubResponse.Deserialize(reader, header));
                }
                else
                {
                    throw new InvalidDataException($"Unexpected {header.Type} in FsshttpbResponse.");
                }
            }
        }

        var end = StreamObjectHeaderEnd.Parse(reader);
        if (end.Type != StreamObjectTypeHeaderEnd.Response)
        {
            throw new InvalidDataException($"Expected Response end header, got {end.Type}.");
        }

        return response;
    }
}

/// <summary>
/// A sub-response within an FSSHTTPB response, one per sub-request.
/// [MS-FSSHTTPB] section 2.2.2.2.1.1.
/// </summary>
public sealed class FsshttpbSubResponse
{
    /// <summary>The ID of the sub-request this response is for.</summary>
    public ulong RequestId { get; set; }

    /// <summary>The request type this response matches.</summary>
    public RequestTypes RequestType { get; set; }

    /// <summary>True when the sub-request failed and an error follows.</summary>
    public bool Status { get; set; }

    /// <summary>The error when <see cref="Status"/> is true.</summary>
    public ResponseError? Error { get; set; }

    /// <summary>The type-specific response data when <see cref="Status"/> is false.</summary>
    public ISubResponseData? Data { get; set; }

    /// <summary>Serializes the sub-response to the writer.</summary>
    public void Serialize(BinaryWriterEx writer)
    {
        int payloadLength = Compact64bitInt.GetSerializedLength(RequestId)
            + Compact64bitInt.GetSerializedLength((ulong)RequestType)
            + 1;

        // The compound sub-response header length covers only the fixed
        // request ID, request type, and status fields. The ResponseError or
        // type-specific response data is a child stream object after that
        // fixed payload, not part of the declared length.
        StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.FsshttpbSubResponse, payloadLength);
        Compact64bitInt.Write(writer, RequestId);
        Compact64bitInt.Write(writer, (ulong)RequestType);
        writer.WriteByte(Status ? (byte)0x01 : (byte)0x00);

        if (Status)
        {
            Error!.Serialize(writer);
        }
        else
        {
            Data?.Serialize(writer);
        }

        StreamObjectHeaderEnd.WriteEnd16Bit(writer, StreamObjectTypeHeaderEnd.SubResponse);
    }

    /// <summary>Deserializes a sub-response from the reader.</summary>
    public static FsshttpbSubResponse Deserialize(BinaryReaderEx reader) =>
        Deserialize(reader, StreamObjectHeaderStart.Parse(reader));

    internal static FsshttpbSubResponse Deserialize(BinaryReaderEx reader, StreamObjectHeaderStart start)
    {
        if (start.Type != StreamObjectTypeHeaderStart.FsshttpbSubResponse)
        {
            throw new InvalidDataException($"Expected FsshttpbSubResponse header, got {start.Type}.");
        }

        var payload = new BinaryReaderEx(reader.ReadMemory(start.Length));

        var subResponse = new FsshttpbSubResponse
        {
            RequestId = Compact64bitInt.ReadValue(payload),
            RequestType = (RequestTypes)Compact64bitInt.ReadValue(payload),
        };

        byte statusByte = payload.ReadByte();
        subResponse.Status = (statusByte & 0x1) == 0x1;

        if (payload.Remaining != 0)
            throw new InvalidDataException("Unexpected bytes in the FsshttpbSubResponse fixed payload.");

        if (subResponse.Status)
        {
            subResponse.Error = ResponseError.Deserialize(reader);
        }
        else
        {
            subResponse.Data = SubResponseDataFactory.Create(subResponse.RequestType, reader);
        }

        var end = StreamObjectHeaderEnd.Parse(reader);
        if (end.Type != StreamObjectTypeHeaderEnd.SubResponse)
        {
            throw new InvalidDataException($"Expected SubResponse end header, got {end.Type}.");
        }

        return subResponse;
    }
}

/// <summary>
/// Marker interface for sub-response data payloads.
/// </summary>
public interface ISubResponseData
{
    /// <summary>Serializes the payload to the writer.</summary>
    void Serialize(BinaryWriterEx writer);
}

/// <summary>
/// Creates the type-specific sub-response data for a request type.
/// </summary>
public static class SubResponseDataFactory
{
    /// <summary>Creates and deserializes the sub-response data for the given request type.</summary>
    public static ISubResponseData Create(RequestTypes requestType, BinaryReaderEx reader) => requestType switch
    {
        RequestTypes.QueryAccess => QueryAccessSubResponseData.Deserialize(reader),
        RequestTypes.QueryChanges => QueryChangesSubResponseData.Deserialize(reader),
        RequestTypes.PutChanges => PutChangesSubResponseData.Deserialize(reader),
        RequestTypes.GetCollabVectorClock => GetCollabVectorClockResponseData.Deserialize(reader),
        RequestTypes.AllocateExtendedGuidRange => AllocateExtendedGuidRangeSubResponseData.Deserialize(reader),
        _ => new UnknownSubResponseData(),
    };
}

/// <summary>
/// Query Access sub-response data. [MS-FSSHTTPB] section 2.2.2.2.2.
/// Wire layout: ReadAccessResponse header (length 0), mandatory ResponseError
/// child, WriteAccessResponse header (length 0), and mandatory ResponseError
/// child. HRESULT 0 indicates that the requested access was granted.
/// </summary>
public sealed class QueryAccessSubResponseData : ISubResponseData
{
    private const StreamObjectTypeHeaderStart AdditionalAccessResponseType = (StreamObjectTypeHeaderStart)0xA4;

    /// <summary>The complete optional access response extension observed in SharePoint traffic.</summary>
    public byte[]? AdditionalAccessResponseBytes { get; private set; }

    // A successful HRESULT can itself carry a chained status. Preserve both on re-encoding.
    private ResponseError? _readStatus;
    private ResponseError? _writeStatus;

    /// <summary>Read access error (null = access granted).</summary>
    public ResponseError? ReadAccessError
    {
        get => _readStatus is { Type: ErrorType.HResult, ErrorCode: 0 } ? null : _readStatus;
        set => _readStatus = value;
    }

    /// <summary>Write access error (null = access granted).</summary>
    public ResponseError? WriteAccessError
    {
        get => _writeStatus is { Type: ErrorType.HResult, ErrorCode: 0 } ? null : _writeStatus;
        set => _writeStatus = value;
    }

    /// <summary>Serializes the payload to the writer.</summary>
    public void Serialize(BinaryWriterEx writer)
    {
        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.ReadAccessResponse, 0)
            .Serialize(writer);
        (_readStatus ?? new ResponseError(ErrorType.HResult, 0)).Serialize(writer);
        new StreamObjectHeaderEnd16Bit(StreamObjectTypeHeaderEnd.ReadAccessResponse).Serialize(writer);

        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.WriteAccessResponse, 0)
            .Serialize(writer);
        (_writeStatus ?? new ResponseError(ErrorType.HResult, 0)).Serialize(writer);
        new StreamObjectHeaderEnd16Bit(StreamObjectTypeHeaderEnd.WriteAccessResponse).Serialize(writer);
        if (AdditionalAccessResponseBytes is { } extension)
            writer.WriteBytes(extension);
    }

    /// <summary>Deserializes the payload from the reader.</summary>
    public static QueryAccessSubResponseData Deserialize(BinaryReaderEx reader)
    {
        var data = new QueryAccessSubResponseData();

        var readHeader = StreamObjectHeaderStart.Parse(reader);
        if (readHeader.Type != StreamObjectTypeHeaderStart.ReadAccessResponse)
        {
            throw new InvalidDataException($"Expected ReadAccessResponse header, got {readHeader.Type}.");
        }

        if (readHeader.Length != 0)
            throw new InvalidDataException($"ReadAccessResponse must have a zero fixed payload length, got {readHeader.Length}.");

        data._readStatus = ResponseError.Deserialize(reader);
        var readEnd = StreamObjectHeaderEnd.Parse(reader);
        if (readEnd.Type != StreamObjectTypeHeaderEnd.ReadAccessResponse)
            throw new InvalidDataException($"Expected ReadAccessResponse end, got {readEnd.Type}.");

        var writeHeader = StreamObjectHeaderStart.Parse(reader);
        if (writeHeader.Type != StreamObjectTypeHeaderStart.WriteAccessResponse)
        {
            throw new InvalidDataException($"Expected WriteAccessResponse header, got {writeHeader.Type}.");
        }

        if (writeHeader.Length != 0)
            throw new InvalidDataException($"WriteAccessResponse must have a zero fixed payload length, got {writeHeader.Length}.");

        data._writeStatus = ResponseError.Deserialize(reader);
        var writeEnd = StreamObjectHeaderEnd.Parse(reader);
        if (writeEnd.Type != StreamObjectTypeHeaderEnd.WriteAccessResponse)
            throw new InvalidDataException($"Expected WriteAccessResponse end, got {writeEnd.Type}.");

        if (reader.Remaining > 0 && !StreamObjectHeaderEnd.IsNext(reader))
        {
            int position = reader.Position;
            var header = StreamObjectHeaderStart.Parse(reader);
            if (header.Type == AdditionalAccessResponseType)
                data.AdditionalAccessResponseBytes = StreamObjectHeaderStart.ReadFramedObject(reader, header, position).ToArray();
            else
                reader.Position = position;
        }
        return data;
    }
}

/// <summary>
/// Query Changes sub-response data. [MS-FSSHTTPB] sections 2.2.2.2.3 and
/// 2.2.1.13.
/// The data element package carrying the manifest is a sibling of this
/// sub-response; it is not declared inside the QueryChanges payload.
/// </summary>
public sealed class QueryChangesSubResponseData : ISubResponseData
{
    private static readonly Guid CellKnowledgeGuid = new("327A35F6-0761-4414-9686-51E900667A4D");
    private static readonly Guid WaterlineKnowledgeGuid = new("3A76E90E-8032-4D0C-B9DD-F3C65029433E");
    private static readonly Guid ContentTagKnowledgeGuid = new("10091F13-C882-40FB-9886-6533F934C21D");
    private static readonly Guid FragmentKnowledgeGuid = new("0ABE4F35-01DF-4134-A24A-7C79F0859844");
    private static readonly Guid VersionTokenKnowledgeGuid = new("BF12E2C1-E64F-4959-8282-73B9A24A7C44");

    /// <summary>The cell storage whose waterline is returned.</summary>
    public ExGuid StorageIndexExtendedGuid { get; set; } = ExGuid.Null;

    /// <summary>Whether the query result is partial.</summary>
    public bool PartialResult { get; set; }

    /// <summary>The cell storage identifier represented in cell knowledge.</summary>
    public Guid CellKnowledgeCellGuid { get; set; }

    /// <summary>The upper bound in the last decoded cell knowledge entry.</summary>
    public ulong CellKnowledgeTo { get; set; }

    /// <summary>Whether to emit the optional CellKnowledge block.</summary>
    public bool IncludeCellKnowledge { get; set; } = true;

    /// <summary>
    /// Complete Knowledge object retained on decode and written verbatim.
    /// Clear this property to rebuild knowledge from the scalar summary fields.
    /// </summary>
    public byte[]? KnowledgeBytes { get; set; }

    /// <summary>The cell storage identifier in the first Waterline entry, if any.</summary>
    public ExGuid? WaterlineCellStorageExtendedGuid { get; set; }

    /// <summary>The server waterline in the first Waterline entry, if any.</summary>
    public ulong Waterline { get; set; }

    /// <summary>Serializes the payload to the writer.</summary>
    public void Serialize(BinaryWriterEx writer)
    {
        // ExGuid uses a variable-width index, so the QueryChangesResponse
        // payload length must follow the encoded value rather than assume a
        // 5-bit index.
        int payloadLength = StorageIndexExtendedGuid.GetSerializedLength() + 1;
        StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.QueryChangesResponse, payloadLength);
        StorageIndexExtendedGuid.Serialize(writer);
        writer.WriteByte(PartialResult ? (byte)1 : (byte)0);

        SerializeKnowledge(writer);
    }

    /// <summary>Writes the shared Knowledge structure used by query and put responses.</summary>
    public void SerializeKnowledge(BinaryWriterEx writer)
    {
        if (KnowledgeBytes is { Length: > 0 })
        {
            writer.WriteBytes(KnowledgeBytes);
            return;
        }

        StreamObjectHeaderStart.WriteStart16Bit(writer, StreamObjectTypeHeaderStart.Knowledge, 0);

        if (IncludeCellKnowledge)
        {
            StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.SpecializedKnowledge, 16);
            ExGuid.WriteGuid(writer, CellKnowledgeGuid);
            StreamObjectHeaderStart.WriteStart16Bit(writer, StreamObjectTypeHeaderStart.CellKnowledge, 0);
            int rangeLength = 16 + 1 + Compact64bitInt.GetSerializedLength(CellKnowledgeTo);
            StreamObjectHeaderStart.WriteStart16Bit(writer, StreamObjectTypeHeaderStart.CellKnowledgeRange, rangeLength);
            ExGuid.WriteGuid(writer, CellKnowledgeCellGuid);
            Compact64bitInt.Write(writer, 0);
            Compact64bitInt.Write(writer, CellKnowledgeTo);
            StreamObjectHeaderEnd.WriteEnd8Bit(writer, StreamObjectTypeHeaderEnd.CellKnowledge);
            StreamObjectHeaderEnd.WriteEnd16Bit(writer, StreamObjectTypeHeaderEnd.SpecializedKnowledge);
        }

        var waterlineStorageId = WaterlineCellStorageExtendedGuid ?? StorageIndexExtendedGuid;
        StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.SpecializedKnowledge, 16);
        ExGuid.WriteGuid(writer, WaterlineKnowledgeGuid);
        StreamObjectHeaderStart.WriteStart16Bit(writer, StreamObjectTypeHeaderStart.WaterlineKnowledge, 0);
        int entryLength = waterlineStorageId.GetSerializedLength()
            + Compact64bitInt.GetSerializedLength(Waterline)
            + 1;
        StreamObjectHeaderStart.WriteStart16Bit(writer, StreamObjectTypeHeaderStart.WaterlineKnowledgeEntry, entryLength);
        waterlineStorageId.Serialize(writer);
        Compact64bitInt.Write(writer, Waterline);
        Compact64bitInt.Write(writer, 0);
        StreamObjectHeaderEnd.WriteEnd8Bit(writer, StreamObjectTypeHeaderEnd.WaterlineKnowledge);
        StreamObjectHeaderEnd.WriteEnd16Bit(writer, StreamObjectTypeHeaderEnd.SpecializedKnowledge);
        StreamObjectHeaderEnd.WriteEnd8Bit(writer, StreamObjectTypeHeaderEnd.Knowledge);
    }

    /// <summary>Deserializes the payload and retains the complete Knowledge object.</summary>
    public static QueryChangesSubResponseData Deserialize(BinaryReaderEx reader)
    {
        var data = new QueryChangesSubResponseData { IncludeCellKnowledge = false };

        var header = StreamObjectHeaderStart.Parse(reader);
        if (header.Type != StreamObjectTypeHeaderStart.QueryChangesResponse)
        {
            throw new InvalidDataException($"Expected QueryChangesResponse header, got {header.Type}.");
        }

        var payload = new BinaryReaderEx(reader.ReadMemory(header.Length));
        data.StorageIndexExtendedGuid = ExGuid.Deserialize(payload);
        data.PartialResult = (payload.ReadByte() & 1) != 0;
        if (payload.Remaining != 0)
        {
            _ = BinaryItem.Deserialize(payload);
            if (payload.Remaining != 0)
            {
                throw new InvalidDataException(
                    $"QueryChangesResponse length {header.Length} does not match encoded payload length {header.Length - payload.Remaining}.");
            }
        }

        int knowledgeStart = reader.Position;
        var knowledge = StreamObjectHeaderStart.Parse(reader);
        if (knowledge.Type != StreamObjectTypeHeaderStart.Knowledge || knowledge.Length != 0)
        {
            throw new InvalidDataException($"Expected Knowledge header, got {knowledge.Type}.");
        }

        while (!StreamObjectHeaderEnd.IsNext(reader))
        {
            var specialized = StreamObjectHeaderStart.Parse(reader);
            if (specialized.Type != StreamObjectTypeHeaderStart.SpecializedKnowledge || specialized.Length != 16)
            {
                throw new InvalidDataException($"Expected SpecializedKnowledge header, got {specialized.Type}.");
            }

            var specializedGuid = ExGuid.ReadGuid(reader);
            if (specializedGuid == CellKnowledgeGuid)
            {
                data.IncludeCellKnowledge = true;
                ParseCellKnowledge(reader, data);
            }
            else if (specializedGuid == WaterlineKnowledgeGuid)
            {
                ParseWaterlineKnowledge(reader, data);
            }
            else
            {
                // These specializations are retained in KnowledgeBytes for a subsequent query.
                var type = specializedGuid == ContentTagKnowledgeGuid ? StreamObjectTypeHeaderStart.ContentTagKnowledge
                    : specializedGuid == FragmentKnowledgeGuid ? StreamObjectTypeHeaderStart.FragmentKnowledge
                    : specializedGuid == VersionTokenKnowledgeGuid ? StreamObjectTypeHeaderStart.VersionTokenKnowledge
                    : throw new InvalidDataException($"Unsupported specialized knowledge GUID {specializedGuid}.");
                StreamObjectHeaderStart.SkipFramedObject(reader, type);
            }

            var specializedEnd = StreamObjectHeaderEnd.Parse(reader);
            if (specializedEnd.Type != StreamObjectTypeHeaderEnd.SpecializedKnowledge)
            {
                throw new InvalidDataException($"Expected SpecializedKnowledge end, got {specializedEnd.Type}.");
            }
        }

        var knowledgeEnd = StreamObjectHeaderEnd.Parse(reader);
        if (knowledgeEnd.Type != StreamObjectTypeHeaderEnd.Knowledge)
        {
            throw new InvalidDataException($"Expected Knowledge end, got {knowledgeEnd.Type}.");
        }

        int knowledgeLength = reader.Position - knowledgeStart;
        reader.Position = knowledgeStart;
        data.KnowledgeBytes = reader.ReadBytes(knowledgeLength);
        return data;
    }

    private static void ParseCellKnowledge(BinaryReaderEx reader, QueryChangesSubResponseData data)
    {
        var cellKnowledge = StreamObjectHeaderStart.Parse(reader);
        if (cellKnowledge.Type != StreamObjectTypeHeaderStart.CellKnowledge || cellKnowledge.Length != 0)
        {
            throw new InvalidDataException($"Expected CellKnowledge header, got {cellKnowledge.Type}.");
        }

        while (!StreamObjectHeaderEnd.IsNext(reader))
        {
            var entry = StreamObjectHeaderStart.Parse(reader);
            var payload = new BinaryReaderEx(reader.ReadMemory(entry.Length));
            if (entry.Type == StreamObjectTypeHeaderStart.CellKnowledgeRange)
            {
                data.CellKnowledgeCellGuid = ExGuid.ReadGuid(payload);
                ulong from = Compact64bitInt.ReadValue(payload);
                data.CellKnowledgeTo = Compact64bitInt.ReadValue(payload);
                if (from > data.CellKnowledgeTo)
                    throw new InvalidDataException("Invalid CellKnowledgeRange bounds.");
            }
            else if (entry.Type == StreamObjectTypeHeaderStart.CellKnowledgeEntry)
            {
                var serial = SerialNumber.Deserialize(payload);
                data.CellKnowledgeCellGuid = serial.Guid;
                data.CellKnowledgeTo = serial.Value;
            }
            else
            {
                throw new InvalidDataException("Expected a CellKnowledgeRange or CellKnowledgeEntry.");
            }
            if (payload.Remaining != 0)
                throw new InvalidDataException("Unexpected bytes in the CellKnowledge entry.");
        }

        var cellEnd = StreamObjectHeaderEnd.Parse(reader);
        if (cellEnd.Type != StreamObjectTypeHeaderEnd.CellKnowledge)
        {
            throw new InvalidDataException($"Expected CellKnowledge end, got {cellEnd.Type}.");
        }
    }

    private static void ParseWaterlineKnowledge(BinaryReaderEx reader, QueryChangesSubResponseData data)
    {
        var waterlineKnowledge = StreamObjectHeaderStart.Parse(reader);
        if (waterlineKnowledge.Type != StreamObjectTypeHeaderStart.WaterlineKnowledge || waterlineKnowledge.Length != 0)
        {
            throw new InvalidDataException($"Expected WaterlineKnowledge header, got {waterlineKnowledge.Type}.");
        }

        while (!StreamObjectHeaderEnd.IsNext(reader))
        {
            var entry = StreamObjectHeaderStart.Parse(reader);
            if (entry.Type != StreamObjectTypeHeaderStart.WaterlineKnowledgeEntry)
                throw new InvalidDataException("Expected a WaterlineKnowledgeEntry.");

            var payload = new BinaryReaderEx(reader.ReadMemory(entry.Length));
            var storageId = ExGuid.Deserialize(payload);
            ulong waterline = Compact64bitInt.ReadValue(payload);
            _ = Compact64bitInt.ReadValue(payload); // Reserved.
            if (payload.Remaining != 0)
                throw new InvalidDataException("Unexpected bytes in the WaterlineKnowledgeEntry.");
            if (data.WaterlineCellStorageExtendedGuid is null)
            {
                data.WaterlineCellStorageExtendedGuid = storageId;
                data.Waterline = waterline;
            }
        }

        var waterlineEnd = StreamObjectHeaderEnd.Parse(reader);
        if (waterlineEnd.Type != StreamObjectTypeHeaderEnd.WaterlineKnowledge)
        {
            throw new InvalidDataException($"Expected WaterlineKnowledge end, got {waterlineEnd.Type}.");
        }
    }
}

/// <summary>
/// Put Changes sub-response data. [MS-FSSHTTPB] section 2.2.2.2.4.
/// </summary>
/// <remarks>
/// The response is a sequence, rather than the fabricated flags/root object
/// that this type used to emit.  The sequence is an optional serial-number
/// reassignment object, an optional <see cref="PutChangesResponse"/>, the
/// mandatory Knowledge object, and an optional diagnostic output object.
/// Knowledge can contain server-specific specializations, so it is retained
/// as its complete framed stream object until a typed model is justified by a
/// capture or the specification.
/// </remarks>
public sealed class PutChangesSubResponseData : ISubResponseData
{
    /// <summary>Raw optional PutChangesResponseSerialNumberReassignAll object.</summary>
    public byte[]? SerialNumberReassignAllBytes { get; set; }

    /// <summary>The optional applied-index and added-data-element response.</summary>
    public PutChangesResponse? PutChangesResponse { get; set; }

    /// <summary>
    /// The mandatory Knowledge stream object, including its start and end
    /// headers.  It is intentionally opaque because the wire allows several
    /// specialization graphs.
    /// </summary>
    public byte[]? KnowledgeBytes { get; set; }

    /// <summary>The optional diagnostic request option output.</summary>
    public DiagnosticRequestOptionOutput? DiagnosticRequestOptionOutput { get; set; }

    /// <summary>Serializes the response sequence to the writer.</summary>
    public void Serialize(BinaryWriterEx writer)
    {
        ArgumentNullException.ThrowIfNull(writer);

        if (SerialNumberReassignAllBytes is { Length: > 0 })
            writer.WriteBytes(SerialNumberReassignAllBytes);

        PutChangesResponse?.Serialize(writer);

        if (KnowledgeBytes is not { Length: > 0 })
        {
            throw new InvalidOperationException(
                "A PutChanges response MUST include the server Knowledge stream object; " +
                "provide KnowledgeBytes from a decoded or captured response.");
        }

        writer.WriteBytes(KnowledgeBytes);
        DiagnosticRequestOptionOutput?.Serialize(writer);
    }

    /// <summary>Deserializes the response sequence from the reader.</summary>
    public static PutChangesSubResponseData Deserialize(BinaryReaderEx reader)
    {
        ArgumentNullException.ThrowIfNull(reader);
        var data = new PutChangesSubResponseData();
        BinaryWriterEx? serials = null;

        while (reader.Remaining > 0)
        {
            int start = reader.Position;
            var header = StreamObjectHeaderStart.Read(reader, required: false);
            if (header is null)
                break;

            switch (header.Type)
            {
                case StreamObjectTypeHeaderStart.PutChangesResponseSerialNumberReassignAll:
                    serials = new BinaryWriterEx();
                    serials.WriteBytes(StreamObjectHeaderStart.ReadFramedObject(reader, header, start).Span);
                    break;

                case StreamObjectTypeHeaderStart.PutChangesResponseSerialNumberReassign:
                    if (serials is null)
                        throw new InvalidDataException("Serial reassignment entry has no reassignment header.");
                    serials.WriteBytes(StreamObjectHeaderStart.ReadFramedObject(reader, header, start).Span);
                    break;

                case StreamObjectTypeHeaderStart.PutChangesResponse:
                    data.PutChangesResponse = PutChangesResponse.Deserialize(reader, header, start);
                    break;

                case StreamObjectTypeHeaderStart.Knowledge:
                    data.KnowledgeBytes = StreamObjectHeaderStart.ReadFramedObject(reader, header, start).ToArray();
                    break;

                case StreamObjectTypeHeaderStart.DiagnosticRequestOptionOutput:
                    data.DiagnosticRequestOptionOutput = DiagnosticRequestOptionOutput.Deserialize(reader, header);
                    break;

                default:
                    throw new InvalidDataException(
                        $"Unexpected PutChanges response object {header.Type} ({(int)header.Type}).");
            }
        }

        if (data.KnowledgeBytes is null)
        {
            throw new InvalidDataException(
                "PutChangesSubResponseData is missing its mandatory Knowledge object.");
        }

        data.SerialNumberReassignAllBytes = serials?.ToArray();
        return data;
    }
}

/// <summary>
/// The optional PutChangesResponse stream object.  It contains the applied
/// storage-index identifier and an ExGUID array of added data elements.
/// </summary>
public sealed class PutChangesResponse
{
    /// <summary>The storage index applied by the server, or null.</summary>
    public ExGuid AppliedStorageIndexID { get; set; } = ExGuid.Null;

    /// <summary>Data-element identifiers returned by the server.</summary>
    public List<ExGuid> DataElementAdded { get; } = [];

    /// <summary>
    /// Any bytes after the decoded ExGUID array inside the declared object
    /// payload.  SharePoint emits these in the captured save response; keep
    /// them so a capture can be replayed byte-for-byte.
    /// </summary>
    public byte[] TrailingPayloadBytes { get; private set; } = [];

    /// <summary>The original framed object, when this value was decoded.</summary>
    public byte[]? RawBytes { get; private set; }

    /// <summary>Serializes the object, retaining original framing when available.</summary>
    public void Serialize(BinaryWriterEx writer)
    {
        ArgumentNullException.ThrowIfNull(writer);
        if (RawBytes is { Length: > 0 })
        {
            writer.WriteBytes(RawBytes);
            return;
        }

        var payload = new BinaryWriterEx();
        AppliedStorageIndexID.Serialize(payload);
        new Compact64bitInt((ulong)DataElementAdded.Count).Serialize(payload);
        foreach (var id in DataElementAdded)
            id.Serialize(payload);
        payload.WriteBytes(TrailingPayloadBytes);

        byte[] bytes = payload.ToArray();
        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.PutChangesResponse, bytes.Length)
            .Serialize(writer);
        writer.WriteBytes(bytes);
    }

    /// <summary>Deserializes one PutChangesResponse stream object.</summary>
    public static PutChangesResponse Deserialize(BinaryReaderEx reader)
    {
        ArgumentNullException.ThrowIfNull(reader);
        int start = reader.Position;
        return Deserialize(reader, StreamObjectHeaderStart.Parse(reader), start);
    }

    internal static PutChangesResponse Deserialize(BinaryReaderEx reader, StreamObjectHeaderStart header, int start)
    {
        if (header.Type != StreamObjectTypeHeaderStart.PutChangesResponse)
            throw new InvalidDataException($"Expected PutChangesResponse header, got {header.Type}.");

        var payload = new BinaryReaderEx(reader.ReadMemory(header.Length));
        int payloadEnd = reader.Position;
        reader.Position = start;
        var result = new PutChangesResponse { RawBytes = reader.ReadBytes(payloadEnd - start) };
        result.AppliedStorageIndexID = ExGuid.Deserialize(payload);
        ulong count = Compact64bitInt.ReadValue(payload);
        if (count > (ulong)payload.Remaining)
            throw new InvalidDataException($"PutChangesResponse ExGUID array exceeds the payload: {count}.");
        for (ulong i = 0; i < count; i++)
            result.DataElementAdded.Add(ExGuid.Deserialize(payload));
        result.TrailingPayloadBytes = payload.ReadBytes(payload.Remaining);
        return result;
    }
}

/// <summary>The optional DiagnosticRequestOptionOutput stream object.</summary>
public sealed class DiagnosticRequestOptionOutput
{
    /// <summary>Whether diagnostic output was requested.</summary>
    public bool IsDiagnosticRequestOptionOutput { get; set; }

    /// <summary>Reserved bits, retained for round-trip fidelity.</summary>
    public byte Reserved { get; set; }

    /// <summary>Serializes the one-byte diagnostic option object.</summary>
    public void Serialize(BinaryWriterEx writer)
    {
        byte flags = (byte)((IsDiagnosticRequestOptionOutput ? 1 : 0) | (Reserved & 0xFE));
        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.DiagnosticRequestOptionOutput, 1)
            .Serialize(writer);
        writer.WriteByte(flags);
    }

    /// <summary>Deserializes the one-byte diagnostic option object.</summary>
    public static DiagnosticRequestOptionOutput Deserialize(BinaryReaderEx reader) =>
        Deserialize(reader, StreamObjectHeaderStart.Parse(reader));

    internal static DiagnosticRequestOptionOutput Deserialize(BinaryReaderEx reader, StreamObjectHeaderStart header)
    {
        if (header.Type != StreamObjectTypeHeaderStart.DiagnosticRequestOptionOutput)
            throw new InvalidDataException($"Expected DiagnosticRequestOptionOutput header, got {header.Type}.");
        if (header.Length != 1)
            throw new InvalidDataException($"DiagnosticRequestOptionOutput length must be 1, got {header.Length}.");

        byte flags = reader.ReadByte();
        return new DiagnosticRequestOptionOutput
        {
            IsDiagnosticRequestOptionOutput = (flags & 1) != 0,
            Reserved = (byte)(flags & 0xFE),
        };
    }
}

/// <summary>
/// Placeholder for sub-response data types not yet implemented.
/// </summary>
public sealed class UnknownSubResponseData : ISubResponseData
{
    /// <summary>Serializes nothing to the writer.</summary>
    public void Serialize(BinaryWriterEx writer)
    {
    }
}
