namespace CellBridge.FssHttpB;

internal static class FileObjectGroupSerializer
{
    internal readonly record struct FileObject(ExGuid Id, ReadOnlyMemory<byte> Content, IReadOnlyList<ExGuid> References);

    internal static byte[] SerializeOpaque(ExGuid id, ulong declaredSize, byte[] content) =>
        Serialize([new(id, content, [])], declaredSize);

    internal static byte[] Serialize(ReadOnlySpan<FileObject> objects) => Serialize(objects, null);

    private static byte[] Serialize(ReadOnlySpan<FileObject> objects, ulong? opaqueSize)
    {
        var declarations = new BinaryWriterEx();
        var bodyLengths = new int[objects.Length];
        int dataLength = 1; // ObjectGroupData end marker.
        StreamObjectHeaderStart.WriteStart32Bit(declarations, StreamObjectTypeHeaderStart.ObjectGroupDeclarations, 0);
        for (int i = 0; i < objects.Length; i++)
        {
            var item = objects[i];
            // Partition ID (1) and the empty cell-reference count each occupy one byte.
            ulong size = opaqueSize ?? (ulong)item.Content.Length;
            int length = item.Id.GetSerializedLength() + Compact64bitInt.GetSerializedLength(size) +
                Compact64bitInt.GetSerializedLength((ulong)item.References.Count) + 2;
            // The single opaque object uses a short declaration. File nodes use long declarations.
            if (opaqueSize.HasValue)
                StreamObjectHeaderStart.WriteStart16Bit(declarations, StreamObjectTypeHeaderStart.ObjectGroupObjectDeclare, length);
            else
                StreamObjectHeaderStart.WriteStart32Bit(declarations, StreamObjectTypeHeaderStart.ObjectGroupObjectDeclare, length);
            item.Id.Serialize(declarations);
            Compact64bitInt.Write(declarations, 1);
            Compact64bitInt.Write(declarations, size);
            Compact64bitInt.Write(declarations, (ulong)item.References.Count);
            Compact64bitInt.Write(declarations, 0);

            // Reference count and GUIDs, empty cell-reference count, and the BinaryItem.
            int bodyLength = checked(Compact64bitInt.GetSerializedLength((ulong)item.References.Count) + 1 +
                Compact64bitInt.GetSerializedLength((ulong)item.Content.Length) + item.Content.Length);
            foreach (var reference in item.References)
                bodyLength = checked(bodyLength + reference.GetSerializedLength());

            bodyLengths[i] = bodyLength;
            dataLength = checked(dataLength + StreamObjectHeaderStart.Get32BitHeaderSize(bodyLength) + bodyLength);
        }
        StreamObjectHeaderEnd.WriteEnd8Bit(declarations, StreamObjectTypeHeaderEnd.ObjectGroupDeclarations);
        StreamObjectHeaderStart.WriteStart32Bit(declarations, StreamObjectTypeHeaderStart.ObjectGroupData, 0);

        // Write the file bytes only once, directly into the final group.
        var writer = new BinaryWriterEx(checked(declarations.Length + dataLength));
        declarations.CopyTo(writer);
        for (int i = 0; i < objects.Length; i++)
        {
            var item = objects[i];
            StreamObjectHeaderStart.WriteStart32Bit(writer, StreamObjectTypeHeaderStart.ObjectGroupObjectData, bodyLengths[i]);
            Compact64bitInt.Write(writer, (ulong)item.References.Count);
            foreach (var reference in item.References)
                reference.Serialize(writer);
            Compact64bitInt.Write(writer, 0);
            Compact64bitInt.Write(writer, (ulong)item.Content.Length);
            writer.WriteBytes(item.Content.Span);
        }
        StreamObjectHeaderEnd.WriteEnd8Bit(writer, StreamObjectTypeHeaderEnd.ObjectGroupData);
        return writer.MoveToArray();
    }
}
