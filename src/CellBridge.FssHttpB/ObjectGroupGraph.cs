using System.Security.Cryptography;

namespace CellBridge.FssHttpB;

/// <summary>
/// The payload kind carried by an object in an object-group data element.
/// </summary>
public enum ObjectGroupPayloadKind
{
    Raw,
    IntermediateNode,
    LeafNode,
}

/// <summary>Metadata declared for one object in an object group.</summary>
public sealed record ObjectGroupObjectDeclaration(
    ExGuid ObjectGuid,
    ulong PartitionId,
    ulong DataSize,
    ulong ObjectReferencesCount,
    ulong CellReferencesCount)
{
    /// <summary>The externally stored payload, when this is a BLOB declaration.</summary>
    public ExGuid? BlobReference { get; init; }
}

/// <summary>The parsed FSSHTTPD node envelope, when an object contains one.</summary>
public sealed record ObjectGroupNode(
    ObjectGroupPayloadKind Kind,
    byte[] Signature,
    ulong RepresentedDataSize,
    byte[]? DataHash);

/// <summary>
/// One object declaration and its corresponding object data record.
/// Object data records are associated with declarations by wire order. The
/// extended GUID array in ObjectGroupObjectData is the child-reference array;
/// it does not identify the object which owns the record.
/// </summary>
public sealed record ObjectGroupObject(
    ObjectGroupObjectDeclaration Declaration,
    IReadOnlyList<ExGuid> ObjectReferences,
    IReadOnlyList<CellId> CellReferences,
    byte[] Content,
    ObjectGroupPayloadKind PayloadKind,
    ObjectGroupNode? Node)
{
    public ExGuid ObjectGuid => Declaration.ObjectGuid;
}

// The content borrows the element buffer. Public parsers detach it before returning.
internal readonly record struct ObjectGroupObjectView(
    ObjectGroupObjectDeclaration Declaration,
    IReadOnlyList<ExGuid> ObjectReferences,
    IReadOnlyList<CellId> CellReferences,
    ReadOnlyMemory<byte> Content,
    int ContentOffset = 0);

/// <summary>One parsed ObjectGroupDataElementData payload.</summary>
public sealed class ObjectGroupDataElement
{
    private ObjectGroupDataElement(
        ExGuid dataElementGuid,
        SerialNumber serialNumber,
        IReadOnlyList<ObjectGroupObject> objects, IEnumerable<ulong> changeFrequencies)
    {
        DataElementGuid = dataElementGuid;
        SerialNumber = serialNumber;
        Objects = objects;
        ChangeFrequencies = Array.AsReadOnly(changeFrequencies.ToArray());
    }

    public ExGuid DataElementGuid { get; }
    public SerialNumber SerialNumber { get; }
    public IReadOnlyList<ObjectGroupObject> Objects { get; }
    /// <summary>Optional metadata in wire order. Values at least 4 are custom frequencies.</summary>
    public IReadOnlyList<ulong> ChangeFrequencies { get; }

    /// <summary>
    /// Parses the object-group payload retained by <see cref="DataElement"/>.
    /// Object-data BLOB references are rejected because resolving them needs
    /// the surrounding response's BLOB data elements.
    /// </summary>
    public static ObjectGroupDataElement Parse(DataElement element) => Parse(element, interpretFileNodes: true);

    /// <summary>Parses opaque object partitions without interpreting their user data as file nodes.</summary>
    public static ObjectGroupDataElement ParseOpaque(DataElement element) => ParseOpaque(element, new(100_000, 1_000_000));

    internal static ObjectGroupDataElement ParseOpaque(DataElement element, ObjectGroupParsingBudget budget) =>
        Parse(element, interpretFileNodes: false, budget);

    private static ObjectGroupDataElement Parse(DataElement element, bool interpretFileNodes, ObjectGroupParsingBudget? budget = null)
    {
        var objects = ParseObjects(element, interpretFileNodes, budget, Detach, out var frequencies);
        return new ObjectGroupDataElement(element.DataElementExtendedGuid, element.SerialNumber, objects, frequencies);

        static ObjectGroupObject Detach(ObjectGroupObjectView obj, bool interpretFileNodes)
        {
            var content = obj.Content.ToArray();
            var (kind, node) = interpretFileNodes ? ParseNode(content) : (ObjectGroupPayloadKind.Raw, null);
            return new(obj.Declaration, obj.ObjectReferences, obj.CellReferences, content, kind, node);
        }
    }

    internal static IReadOnlyList<ObjectGroupObjectView> ParseOpaqueViews(DataElement element, bool detachContent = false) =>
        ParseObjects<ObjectGroupObjectView>(element, false, new(100_000, 1_000_000),
            detachContent ? static (obj, _) => obj with { Content = obj.Content.ToArray() } : static (obj, _) => obj, out _);

    private static List<T> ParseObjects<T>(DataElement element, bool interpretFileNodes, ObjectGroupParsingBudget? budget,
        Func<ObjectGroupObjectView, bool, T> create, out IReadOnlyList<ulong> frequencies)
    {
        ArgumentNullException.ThrowIfNull(element);
        if (element.DataElementType != DataElementType.ObjectGroupDataElementData)
            throw new ArgumentException("The data element is not an object group.", nameof(element));
        if (element.Data is null)
            throw new InvalidDataException("The object group has no payload.");

        var reader = new BinaryReaderEx(element.Data);
        RequireStart(StreamObjectHeaderStart.Parse(reader), StreamObjectTypeHeaderStart.ObjectGroupDeclarations, strict: !interpretFileNodes);

        var declarations = new List<ObjectGroupObjectDeclaration>();
        while (IsStart(reader))
        {
            var header = StreamObjectHeaderStart.Parse(reader);
            if (!interpretFileNodes && header.Compound != 0)
                throw new InvalidDataException("Opaque object declarations must not be compound.");
            bool blobDeclaration = header.Type == StreamObjectTypeHeaderStart.ObjectGroupObjectBLOBDataDeclaration;
            if (header.Type != StreamObjectTypeHeaderStart.ObjectGroupObjectDeclare && !blobDeclaration)
            {
                throw new InvalidDataException($"Unexpected {header.Type} in object-group declarations.");
            }
            if (blobDeclaration && interpretFileNodes)
                throw new InvalidDataException("Object-data BLOB declarations are not supported by the file-node reader.");

            if (declarations.Count >= 100_000)
                throw new InvalidDataException("Object declaration count limit exceeded.");
            budget?.Object();
            var body = ReadBody(reader, header, "object declaration");
            var bodyReader = new BinaryReaderEx(body);
            var objectGuid = ExGuid.Deserialize(bodyReader);
            var blobGuid = blobDeclaration ? ExGuid.Deserialize(bodyReader) : null;
            var declaration = new ObjectGroupObjectDeclaration(
                objectGuid,
                Compact64bitInt.ReadValue(bodyReader),
                blobDeclaration ? 0 : Compact64bitInt.ReadValue(bodyReader),
                Compact64bitInt.ReadValue(bodyReader),
                Compact64bitInt.ReadValue(bodyReader)) { BlobReference = blobGuid };
            RequireEmpty(bodyReader, "object declaration");
            declarations.Add(declaration);
        }

        RequireEnd(reader, StreamObjectTypeHeaderEnd.ObjectGroupDeclarations);

        // MS-FSSHTTPB 2.2.1.12.6.3.1 defines a change-frequency integer, with no references.
        frequencies = [];
        var container = StreamObjectHeaderStart.Parse(reader);
        if (container.Type == StreamObjectTypeHeaderStart.ObjectGroupMetadataDeclarations)
        {
            frequencies = ReadMetadataDeclarations(reader, container);
            container = StreamObjectHeaderStart.Parse(reader);
        }

        RequireStart(container, StreamObjectTypeHeaderStart.ObjectGroupData, strict: !interpretFileNodes);
        var objects = new List<T>(declarations.Count);
        while (IsStart(reader))
        {
            var header = StreamObjectHeaderStart.Parse(reader);
            if (!interpretFileNodes && header.Compound != 0)
                throw new InvalidDataException("Opaque object data records must not be compound.");
            bool blobData = header.Type == StreamObjectTypeHeaderStart.ObjectGroupObjectDataBLOBReference;
            if (header.Type != StreamObjectTypeHeaderStart.ObjectGroupObjectData && !blobData)
                throw new InvalidDataException($"Unexpected {header.Type} in object-group data.");
            if (blobData && interpretFileNodes)
                throw new InvalidDataException("Object-data BLOB references are not supported by the file-node reader.");

            if (objects.Count == declarations.Count)
                throw new InvalidDataException("Object group contains more data records than declarations.");

            int bodyStart = reader.Position;
            var body = ReadBody(reader, header, "object data");
            var bodyReader = new BinaryReaderEx(body);
            var objectReferences = ReadExtendedGuids(bodyReader, "object references", budget);
            var cellReferences = ReadCellIds(bodyReader, budget);
            var declaration = declarations[objects.Count];
            if (blobData != (declaration.BlobReference is not null))
                throw new InvalidDataException("Object data kind does not match its declaration.");
            if (declaration.ObjectReferencesCount != (ulong)objectReferences.Count ||
                declaration.CellReferencesCount != (ulong)cellReferences.Count)
                throw new InvalidDataException("Object reference counts do not match the declaration.");
            ReadOnlyMemory<byte> content;
            int contentOffset = 0;
            if (blobData)
            {
                budget?.References(1);
                var reference = ExGuid.Deserialize(bodyReader);
                if (reference.IsNull || !reference.Equals(declaration.BlobReference))
                    throw new InvalidDataException("Object BLOB reference does not match its declaration.");
                content = default;
            }
            else
            {
                var dataSize = Compact64bitInt.ReadValue(bodyReader);
                if (dataSize > int.MaxValue)
                    throw new InvalidDataException($"Object data size {dataSize} exceeds the supported buffer size.");
                contentOffset = bodyStart + bodyReader.Position;
                content = dataSize == 0 ? default : bodyReader.ReadMemory((int)dataSize);
            }
            RequireEmpty(bodyReader, "object data");

            objects.Add(create(new(declaration, objectReferences, cellReferences, content, contentOffset), interpretFileNodes));
        }

        RequireEnd(reader, StreamObjectTypeHeaderEnd.ObjectGroupData);
        RequireEmpty(reader, "object-group data element");
        if (objects.Count != declarations.Count)
            throw new InvalidDataException($"Object group declares {declarations.Count} objects but contains {objects.Count} data records.");

        return objects;
    }

    private static IReadOnlyList<ulong> ReadMetadataDeclarations(BinaryReaderEx reader, StreamObjectHeaderStart start)
    {
        if (start.Type != StreamObjectTypeHeaderStart.ObjectGroupMetadataDeclarations || start.Compound != 1 || start.Length != 0)
            throw new InvalidDataException("Invalid object metadata declarations header.");
        var frequencies = new List<ulong>();
        while (IsStart(reader))
        {
            var header = StreamObjectHeaderStart.Parse(reader);
            if (header.Type != (StreamObjectTypeHeaderStart)0x78 || header.Compound != 0)
                throw new InvalidDataException($"Unexpected {header.Type} in object-group metadata declarations.");
            if (frequencies.Count >= 100_000) throw new InvalidDataException("Object metadata count limit exceeded.");
            var body = new BinaryReaderEx(reader.ReadMemory(header.Length));
            frequencies.Add(Compact64bitInt.ReadValue(body));
            RequireEmpty(body, "object metadata");
        }
        RequireEnd(reader, StreamObjectTypeHeaderEnd.ObjectGroupMetadataDeclarations);
        return frequencies;
    }

    private static IReadOnlyList<ExGuid> ReadExtendedGuids(BinaryReaderEx reader, string field, ObjectGroupParsingBudget? budget)
    {
        var count = Compact64bitInt.ReadValue(reader);
        if (count > 100_000 || count > (ulong)reader.Remaining)
            throw new InvalidDataException($"{field} count {count} exceeds the supported buffer size.");
        budget?.References((int)count);
        var result = new List<ExGuid>();
        for (var i = 0; i < (int)count; i++)
            result.Add(ExGuid.Deserialize(reader));
        return result;
    }

    private static IReadOnlyList<CellId> ReadCellIds(BinaryReaderEx reader, ObjectGroupParsingBudget? budget)
    {
        var count = Compact64bitInt.ReadValue(reader);
        if (count > 100_000 || count > (ulong)reader.Remaining)
            throw new InvalidDataException($"Cell reference count {count} exceeds the supported buffer size.");
        budget?.References((int)count);
        var result = new List<CellId>();
        for (var i = 0; i < (int)count; i++)
            result.Add(CellId.Deserialize(reader));
        return result;
    }

    internal static (ObjectGroupPayloadKind Kind, ObjectGroupNode? Node) ParseNode(byte[] content) =>
        ParseNode(content.AsMemory());

    internal static bool TryParseNode(ReadOnlyMemory<byte> content, out ObjectGroupNode? node, out bool malformed)
    {
        try
        {
            (_, node) = ParseNode(content);
            malformed = false;
            return node is not null;
        }
        catch (Exception error) when (error is InvalidDataException or EndOfStreamException)
        {
            node = null;
            malformed = true;
            return false;
        }
    }

    internal static (ObjectGroupPayloadKind Kind, ObjectGroupNode? Node) ParseNode(ReadOnlyMemory<byte> content)
    {
        var start = StreamObjectHeaderStart.Decode(content.Span, required: false);
        if (start.Type is not (StreamObjectTypeHeaderStart.IntermediateNodeObject or StreamObjectTypeHeaderStart.LeafNodeObject))
            return (ObjectGroupPayloadKind.Raw, null);

        var reader = new BinaryReaderEx(content);
        reader.Skip(start.Size);
        // Older SharePoint node streams use a zero-length compound start and
        // terminate the node with its end header. Newer streams put the
        // nested body length in the start header. Keep the outer reader for
        // the legacy form so its nested records remain visible.
        var boundedBody = start.Length > 0;
        var bodyReader = boundedBody
            ? new BinaryReaderEx(ReadBody(reader, start.Length, "FSSHTTPD node"))
            : reader;
        var signatureHeader = StreamObjectHeaderStart.Parse(bodyReader);
        if (signatureHeader.Type != StreamObjectTypeHeaderStart.SignatureObject)
            throw new InvalidDataException($"Expected SignatureObject, got {signatureHeader.Type}.");
        var signature = BinaryItem.Deserialize(new BinaryReaderEx(ReadBody(bodyReader, signatureHeader, "node signature")));
        var sizeHeader = StreamObjectHeaderStart.Parse(bodyReader);
        if (sizeHeader.Type != StreamObjectTypeHeaderStart.DataSizeObject)
            throw new InvalidDataException($"Expected DataSizeObject, got {sizeHeader.Type}.");
        var sizeBody = ReadBody(bodyReader, sizeHeader, "node data size");
        var sizeReader = new BinaryReaderEx(sizeBody);
        var representedSize = sizeReader.ReadUInt64();
        RequireEmpty(sizeReader, "node data size");
        byte[]? hash = null;
        if (bodyReader.Remaining > 0 && IsStart(bodyReader))
        {
            // MS-FSSHTTPD permits an optional leaf hash. The current captures
            // and generated file graph do not use it; preserve it when its
            // standard header is present and reject other trailing structures.
            var hashHeader = StreamObjectHeaderStart.Parse(bodyReader);
            if (hashHeader.Type != (StreamObjectTypeHeaderStart)0x2F)
                throw new InvalidDataException($"Unsupported trailing {hashHeader.Type} in FSSHTTPD node.");
            hash = BinaryItem.Deserialize(new BinaryReaderEx(ReadBody(bodyReader, hashHeader, "leaf data hash"))).Content;
        }
        if (boundedBody)
            RequireEmpty(bodyReader, "FSSHTTPD node body");

        var end = StreamObjectHeaderEnd.Parse(reader);
        var expectedEnd = start.Type == StreamObjectTypeHeaderStart.LeafNodeObject
            ? StreamObjectTypeHeaderEnd.IntermediateNodeEnd
            : StreamObjectTypeHeaderEnd.RootNodeEnd;
        if (end.Type != expectedEnd)
            throw new InvalidDataException($"Expected {expectedEnd} for {start.Type}, got {end.Type}.");
        RequireEmpty(reader, "FSSHTTPD node");

        var kind = start.Type == StreamObjectTypeHeaderStart.LeafNodeObject
            ? ObjectGroupPayloadKind.LeafNode
            : ObjectGroupPayloadKind.IntermediateNode;
        return (kind, new ObjectGroupNode(kind, signature.Content, representedSize, hash));
    }

    private static ReadOnlyMemory<byte> ReadBody(BinaryReaderEx reader, StreamObjectHeaderStart header, string description)
        => ReadBody(reader, header.Length, description);

    private static ReadOnlyMemory<byte> ReadBody(BinaryReaderEx reader, int length, string description)
    {
        if (length < 0 || length > reader.Remaining)
            throw new InvalidDataException($"{description} header length {length} exceeds the remaining payload.");
        return reader.ReadMemory(length);
    }

    private static void RequireStart(StreamObjectHeaderStart header, StreamObjectTypeHeaderStart expected, bool strict)
    {
        if (header.Type != expected)
            throw new InvalidDataException($"Expected {expected}, got {header.Type}.");
        if (strict && (header.Compound != 1 || header.Length != 0))
            throw new InvalidDataException("Opaque object containers must be compound with a zero fixed length.");
    }

    private static void RequireEnd(BinaryReaderEx reader, StreamObjectTypeHeaderEnd expected)
    {
        var header = StreamObjectHeaderEnd.Parse(reader);
        if (header.Type != expected)
            throw new InvalidDataException($"Expected {expected}, got {header.Type}.");
    }

    private static void RequireEmpty(BinaryReaderEx reader, string description)
    {
        if (reader.Remaining != 0)
            throw new InvalidDataException($"{description} has {reader.Remaining} trailing bytes.");
    }

    private static bool IsStart(BinaryReaderEx reader) => reader.Remaining > 0 && !StreamObjectHeaderEnd.IsNext(reader);
}

internal sealed class ObjectGroupParsingBudget(int objects, int references)
{
    public void Object()
    {
        if (objects-- <= 0) throw new InvalidDataException("Opaque object parsing budget exceeded.");
    }
    public void References(int count)
    {
        if (count > references) throw new InvalidDataException("Opaque reference parsing budget exceeded.");
        references -= count;
    }
}

/// <summary>
/// Merges object-group records and materializes a root by following its child
/// references in order. This is intentionally independent of document storage
/// so PutChanges callers can validate a graph before committing it.
/// </summary>
public sealed class ObjectGroupGraph
{
    private readonly Dictionary<ExGuid, ObjectGroupObject> _objects = new();

    public IReadOnlyDictionary<ExGuid, ObjectGroupObject> Objects => _objects;

    /// <summary>Adapts resolved file-data partitions without treating application metadata as file bytes.</summary>
    internal static ObjectGroupGraph FromOpaqueObjects(IEnumerable<ObjectGroupObject> objects)
    {
        var graph = new ObjectGroupGraph();
        foreach (var obj in objects.Where(o => o.Declaration.PartitionId == 1))
        {
            var (kind, node) = ObjectGroupDataElement.ParseNode(obj.Content);
            graph.AddObject(obj with { PayloadKind = kind, Node = node });
        }
        return graph;
    }

    public static ObjectGroupGraph FromDataElements(IEnumerable<DataElement> elements)
    {
        ArgumentNullException.ThrowIfNull(elements);
        var graph = new ObjectGroupGraph();
        foreach (var element in elements.Where(x => x.DataElementType == DataElementType.ObjectGroupDataElementData))
        {
            foreach (var obj in ObjectGroupDataElement.Parse(element).Objects)
                graph.AddObject(obj);
        }
        return graph;
    }

    public void Add(ObjectGroupDataElement element)
    {
        ArgumentNullException.ThrowIfNull(element);
        foreach (var obj in element.Objects)
            AddObject(obj);
    }

    private void AddObject(ObjectGroupObject obj)
    {
        if (_objects.TryGetValue(obj.ObjectGuid, out var previous) &&
            (previous.Declaration != obj.Declaration ||
             !previous.ObjectReferences.SequenceEqual(obj.ObjectReferences) ||
             !previous.CellReferences.SequenceEqual(obj.CellReferences) ||
             !previous.Content.SequenceEqual(obj.Content)))
            throw new InvalidDataException("The selected revision declares an object identifier with conflicting contents.");
        _objects[obj.ObjectGuid] = obj;
    }

    public byte[] Materialize(ExGuid rootObjectGuid, long maxBytes = int.MaxValue)
    {
        var plan = PlanMaterialization(rootObjectGuid, Math.Min(maxBytes, Array.MaxLength));
        return plan.ToArray();
    }

    internal bool ContentEquals(ExGuid rootObjectGuid, ReadOnlySpan<byte> expected, long maxBytes)
    {
        var plan = PlanMaterialization(rootObjectGuid, Math.Min(maxBytes, Array.MaxLength));
        if (plan.Length != expected.Length) return false;
        foreach (var chunk in plan.Chunks)
        {
            if (!expected.StartsWith(chunk.Span)) return false;
            expected = expected[chunk.Length..];
        }
        return true;
    }

    internal (long Length, string Sha256) GetContentDigest(ExGuid rootObjectGuid, long maxBytes)
    {
        var plan = PlanMaterialization(rootObjectGuid, Math.Min(maxBytes, Array.MaxLength));
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        foreach (var chunk in plan.Chunks)
            hash.AppendData(chunk.Span);
        return (plan.Length, Convert.ToHexStringLower(hash.GetHashAndReset()));
    }

    internal (long Length, string PackageDigest) GetPackageDigest(ExGuid rootObjectGuid, long maxBytes)
    {
        var plan = PlanMaterialization(rootObjectGuid, Math.Min(maxBytes, Array.MaxLength));
        return (plan.Length, ChunkTreeDigest.Compute(plan.Chunks.Select(chunk =>
            (chunk.Length, Convert.ToHexStringLower(SHA256.HashData(chunk.Span))))));
    }

    /// <summary>
    /// Validates the complete selected graph before writing bytes to a writable stream.
    /// The destination need not support seeking and remains open. Destination I/O failures
    /// can leave partial output; structural and byte-limit failures leave it untouched.
    /// Callers must not mutate this graph during materialization.
    /// </summary>
    public long MaterializeTo(Stream destination, ExGuid rootObjectGuid, long maxBytes = int.MaxValue)
    {
        RequireWritable(destination);
        var plan = PlanMaterialization(rootObjectGuid, maxBytes);
        foreach (var chunk in plan.Chunks) destination.Write(chunk.Span);
        return plan.Length;
    }

    /// <summary>
    /// Asynchronously writes a validated graph without seeking or closing the destination.
    /// Cancellation and destination I/O failures can leave partial output.
    /// Callers must not mutate this graph during materialization.
    /// </summary>
    public async ValueTask<long> MaterializeToAsync(Stream destination, ExGuid rootObjectGuid,
        long maxBytes = int.MaxValue, CancellationToken cancellationToken = default)
    {
        RequireWritable(destination);
        var plan = PlanMaterialization(rootObjectGuid, maxBytes, cancellationToken);
        return await plan.WriteToAsync(destination, cancellationToken);
    }

    internal static void RequireWritable(Stream destination)
    {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite)
            throw new ArgumentException("The destination stream must be writable.", nameof(destination));
    }

    internal readonly record struct FileObject(IReadOnlyList<ExGuid> ObjectReferences,
        ReadOnlyMemory<byte> Content, ObjectGroupNode? Node);

    internal FileObject Lookup(ExGuid id) => _objects.TryGetValue(id, out var obj)
        ? new(obj.ObjectReferences, obj.Content, obj.Node)
        : throw new InvalidDataException($"Object reference {id} is unresolved.");

    private MaterializationPlan PlanMaterialization(ExGuid rootObjectGuid, long maxBytes,
        CancellationToken cancellationToken = default) =>
        PlanMaterialization(rootObjectGuid, maxBytes, cancellationToken, Lookup);

    internal static MaterializationPlan PlanMaterialization(ExGuid rootObjectGuid, long maxBytes,
        CancellationToken cancellationToken, Func<ExGuid, FileObject> lookup)
    {
        ArgumentNullException.ThrowIfNull(rootObjectGuid);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxBytes);
        var chunks = new List<ReadOnlyMemory<byte>>();
        var active = new HashSet<ExGuid>();
        long length = 0;
        int visits = 0;
        Visit(rootObjectGuid);
        return new(length, chunks);

        void Visit(ExGuid objectGuid)
        {
            cancellationToken.ThrowIfCancellationRequested();
            // Repeated child references can expand a small DAG exponentially, including
            // zero-byte leaves that never reach the byte budget.
            if (++visits > 1_000_000)
                throw new InvalidDataException("Object graph traversal limit exceeded.");
            var obj = lookup(objectGuid);
            if (!active.Add(objectGuid))
                throw new InvalidDataException($"Object graph contains a cycle at {objectGuid}.");
            if (active.Count > 256) throw new InvalidDataException("Object graph nesting limit exceeded.");
            if (obj.Node is not null && obj.Node.RepresentedDataSize > (ulong)maxBytes)
                throw new GraphMaterializationLimitException(maxBytes);

            var before = length;
            if (obj.ObjectReferences.Count == 0)
            {
                if (obj.Content.Length > maxBytes - length)
                    throw new GraphMaterializationLimitException(maxBytes);
                if (obj.Content.Length != 0) chunks.Add(obj.Content);
                length += obj.Content.Length;
            }
            else
            {
                foreach (var reference in obj.ObjectReferences) Visit(reference);
            }

            var materialized = (ulong)(length - before);
            if (obj.Node is not null && obj.Node.RepresentedDataSize != materialized)
                throw new InvalidDataException(
                    $"Object {objectGuid} represents {obj.Node.RepresentedDataSize} bytes but its references materialize {materialized} bytes.");
            active.Remove(objectGuid);
        }
    }

    internal sealed record MaterializationPlan(long Length, IReadOnlyList<ReadOnlyMemory<byte>> Chunks)
    {
        internal byte[] ToArray()
        {
            var output = GC.AllocateUninitializedArray<byte>((int)Length);
            int position = 0;
            foreach (var chunk in Chunks)
            {
                chunk.Span.CopyTo(output.AsSpan(position));
                position += chunk.Length;
            }
            return output;
        }

        internal async ValueTask<long> WriteToAsync(Stream destination, CancellationToken cancellationToken)
        {
            foreach (var chunk in Chunks)
                await destination.WriteAsync(chunk, cancellationToken);
            return Length;
        }
    }
}

public sealed class GraphMaterializationLimitException(long limit)
    : IOException($"Materialized graph exceeds the {limit}-byte limit.");
