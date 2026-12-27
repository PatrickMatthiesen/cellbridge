using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.SqlServer;

/// <summary>Library-owned SQL Server document model, configured by the consumer.</summary>
public sealed partial class SqlServerDocumentDbContext(DbContextOptions<SqlServerDocumentDbContext> options) : DbContext(options)
{
    public const string Schema = "cellbridge_documents";
    public const string MigrationsHistoryTable = "__CellBridgeDocumentMigrationsHistory";
    internal DbSet<ObjectRow> Objects => Set<ObjectRow>();
    internal DbSet<ChunkRow> Chunks => Set<ChunkRow>();
    internal DbSet<RecoveryReceiptRow> RecoveryReceipts => Set<RecoveryReceiptRow>();
    internal DbSet<DocumentSchema> SchemaVersions => Set<DocumentSchema>();
    internal static long ByteLength(string value) => throw new NotSupportedException("Database translation only.");

    protected override void OnModelCreating(ModelBuilder modelBuilder)
    {
        RepositoryModel.Configure(modelBuilder, false);
        modelBuilder.HasDefaultSchema(Schema);
        modelBuilder.Entity<RepositoryHeadRow>(entity =>
        {
            entity.Property<string>("PathPrefix").IsRequired().HasColumnType("nvarchar(384)")
                .UseCollation("Latin1_General_100_BIN2")
                .HasComputedColumnSql("ISNULL(CONVERT(nvarchar(384), [PathKey]), N'') COLLATE Latin1_General_100_BIN2");
            entity.HasIndex("PathPrefix", nameof(RepositoryHeadRow.ResourceId))
                .HasDatabaseName("IX_repository_heads_catalog").HasFilter("[IsDeleted] = 0");
        });
        modelBuilder.Entity<ObjectRow>(entity =>
        {
            entity.ToTable("objects", table => table.HasCheckConstraint("objects_length", "[Length] >= 0"));
            entity.HasKey(row => row.ObjectKey);
            entity.Property(row => row.ObjectKey).HasColumnName("Key").HasColumnType("char(64)").UseCollation("Latin1_General_100_BIN2");
            entity.Property(row => row.Sha256).HasColumnType("char(64)").UseCollation("Latin1_General_100_BIN2");
        });
        modelBuilder.Entity<ChunkRow>(entity =>
        {
            entity.ToTable("chunks", table =>
            {
                table.HasCheckConstraint("chunks_ordinal", "[Ordinal] >= 0");
                table.HasCheckConstraint("chunks_length", "DATALENGTH([Bytes]) BETWEEN 1 AND 65536");
            });
            entity.HasKey(row => new { row.ObjectKey, row.Ordinal });
            entity.Property(row => row.ObjectKey).HasColumnName("Key").HasColumnType("char(64)").UseCollation("Latin1_General_100_BIN2");
            entity.Property(row => row.Bytes).HasColumnType("varbinary(max)");
            entity.HasOne<ObjectRow>().WithMany().HasForeignKey(row => row.ObjectKey).OnDelete(DeleteBehavior.NoAction).HasConstraintName("FK_chunks_objects_Key");
        });
        modelBuilder.HasDbFunction(() => DocumentSql.ByteLength(default!))
            .HasName("DATALENGTH").IsBuiltIn();
        modelBuilder.HasDbFunction(() => DocumentSql.ClockUtc())
            .HasName("SYSUTCDATETIME").IsBuiltIn();
        modelBuilder.HasDbFunction(() => ByteLength(default!)).HasName("DATALENGTH").IsBuiltIn();
        modelBuilder.Entity<RecoveryReceiptRow>(entity =>
        {
            entity.Property(row => row.ReceiptJson).HasColumnName("Data").HasConversion(value => DocumentEncoding.Encode(value), value => DocumentEncoding.Decode(value)).HasColumnType("varbinary(max)");
            entity.ToTable("recovery_receipts");
            entity.HasKey(row => row.OperationId);
            entity.Property(row => row.OperationId).ValueGeneratedNever();
        });
        modelBuilder.Entity<DocumentSchema>(entity =>
        {
            entity.ToTable("schema_version", table => table.HasCheckConstraint("schema_singleton", "[Id] = 1"));
            entity.HasKey(row => row.Id);
            entity.Property(row => row.Id).ValueGeneratedNever();
            entity.HasData(new DocumentSchema { Id = 1, Version = 1 });
        });
    }
}
