namespace CellBridge.Storage.Shared;

internal sealed class SchemaVersionRow
{
    public bool Singleton { get; set; } = true;
    public int Version { get; set; }
}
internal sealed class ObjectRow
{
    public required string ObjectKey { get; set; }
    public long Length { get; set; }
    public required string Sha256 { get; set; }
}
internal sealed class ChunkRow
{
    public required string ObjectKey { get; set; }
    public int Ordinal { get; set; }
    public required byte[] Bytes { get; set; }
}
internal sealed class RecoverySchemaRow { public int Version { get; set; } }
internal sealed class RecoveryReceiptRow
{
    public Guid OperationId { get; set; }
    public required string ReceiptJson { get; set; }
}
