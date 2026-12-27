#if CELLBRIDGE_SQLSERVER
namespace CellBridge.Lists.SqlServer;
#else
namespace CellBridge.Lists.PostgreSql;
#endif

internal sealed class RecordRevisionRow
{
    public Guid WorkspaceId { get; set; }
    public Guid ListId { get; set; }
    public Guid RecordId { get; set; }
    public long Revision { get; set; }
    public long SchemaVersion { get; set; }
    public long Number { get; set; }
    public string ValuesJson { get; set; } = null!;
    public DateTimeOffset CreatedUtc { get; set; }
    public DateTimeOffset ModifiedUtc { get; set; }
    public string CreatedBy { get; set; } = null!;
    public string ModifiedBy { get; set; } = null!;
    public long StoredBytes { get; set; }
}

internal sealed class DeletedRecordRow
{
    public Guid WorkspaceId { get; set; }
    public Guid ListId { get; set; }
    public Guid RecordId { get; set; }
    public long Revision { get; set; }
    public long Number { get; set; }
    public DateTimeOffset DeletedUtc { get; set; }
    public string DeletedBy { get; set; } = null!;
    public long StoredBytes { get; set; }
}
