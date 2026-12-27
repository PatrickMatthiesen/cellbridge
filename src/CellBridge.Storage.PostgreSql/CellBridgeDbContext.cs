using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.PostgreSql;

/// <summary>The library-owned EF Core context for CellBridge document storage.</summary>
public sealed class CellBridgeDbContext(DbContextOptions<CellBridgeDbContext> options) : DbContext(options)
{
    internal const string MigrationsHistoryTable = "__CellBridgeDocumentMigrationsHistory";
    internal DbSet<SchemaVersionRow> SchemaVersions => Set<SchemaVersionRow>();
    internal DbSet<ObjectRow> Objects => Set<ObjectRow>();
    internal DbSet<ChunkRow> Chunks => Set<ChunkRow>();
    internal DbSet<RecoverySchemaRow> RecoverySchema => Set<RecoverySchemaRow>();
    internal DbSet<RecoveryReceiptRow> RecoveryReceipts => Set<RecoveryReceiptRow>();
    internal static int OctetLength(string value) => throw new InvalidOperationException("Database translation only.");

    protected override void OnModelCreating(ModelBuilder modelBuilder)
    {
        RepositoryModel.Configure(modelBuilder, true);
        modelBuilder.HasDbFunction(() => DocumentSql.ClockUtc())
            .HasName("clock_timestamp").IsBuiltIn();
        modelBuilder.HasDbFunction(() => DocumentSql.ByteLength(default!))
            .HasName("octet_length").IsBuiltIn();
        modelBuilder.HasDbFunction(() => OctetLength(default!)).HasName("octet_length").IsBuiltIn();
        modelBuilder.Entity<SchemaVersionRow>(entity =>
        {
            entity.ToTable("cellbridge_schema");
            entity.HasKey(row => row.Version).HasName("cellbridge_schema_pkey");
            entity.Property(row => row.Version).HasColumnName("version").ValueGeneratedNever();
        });
        modelBuilder.Entity<ObjectRow>(entity =>
        {
            entity.ToTable("cellbridge_objects", table => table.HasCheckConstraint(
                "cellbridge_objects_length_check", "length >= 0"));
            entity.HasKey(row => row.ObjectKey).HasName("cellbridge_objects_pkey");
            entity.Property(row => row.ObjectKey).HasColumnName("object_key");
            entity.Property(row => row.Length).HasColumnName("length");
            entity.Property(row => row.Sha256).HasColumnName("sha256");
        });
        modelBuilder.Entity<ChunkRow>(entity =>
        {
            entity.ToTable("cellbridge_chunks");
            entity.HasKey(row => new { row.ObjectKey, row.Ordinal }).HasName("cellbridge_chunks_pkey");
            entity.Property(row => row.ObjectKey).HasColumnName("object_key");
            entity.Property(row => row.Ordinal).HasColumnName("ordinal");
            entity.Property(row => row.Bytes).HasColumnName("bytes");
            entity.HasOne<ObjectRow>().WithMany().HasForeignKey(row => row.ObjectKey)
                .OnDelete(DeleteBehavior.NoAction).HasConstraintName("cellbridge_chunks_object_key_fkey");
        });
        modelBuilder.Entity<RecoverySchemaRow>(entity =>
        {
            entity.ToTable("cellbridge_recovery_schema");
            entity.HasKey(row => row.Version).HasName("cellbridge_recovery_schema_pkey");
            entity.Property(row => row.Version).HasColumnName("version").ValueGeneratedNever();
        });
        modelBuilder.Entity<RecoveryReceiptRow>(entity =>
        {
            entity.ToTable("cellbridge_recovery_receipts");
            entity.HasKey(row => row.OperationId).HasName("cellbridge_recovery_receipts_pkey");
            entity.Property(row => row.OperationId).HasColumnName("operation_id").ValueGeneratedNever();
            entity.Property(row => row.ReceiptJson).HasColumnName("receipt_json");
        });
    }
}
