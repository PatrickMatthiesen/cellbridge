using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.PostgreSql;

/// <summary>The library-owned EF Core context for CellBridge document storage.</summary>
public sealed class CellBridgeDbContext(DbContextOptions<CellBridgeDbContext> options) : DbContext(options)
{
    internal const string MigrationsHistoryTable = "__CellBridgeDocumentMigrationsHistory";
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
            entity.ToTable("cellbridge_schema", table =>
                table.HasCheckConstraint("cellbridge_schema_singleton_check", "singleton"));
            entity.HasKey(row => row.Singleton).HasName("cellbridge_schema_pkey");
            entity.Property(row => row.Singleton).HasColumnName("singleton").HasDefaultValue(true);
            entity.Property(row => row.Version).HasColumnName("version").ValueGeneratedNever();
        });
        modelBuilder.Entity<ObjectRow>(entity =>
        {
            entity.ToTable("cellbridge_objects", table =>
            {
                table.HasCheckConstraint("cellbridge_objects_length_check", "length >= 0");
                table.HasCheckConstraint("cellbridge_objects_object_key_check", """object_key COLLATE "C" ~ '^[0-9a-f]{64}$'""");
                table.HasCheckConstraint("cellbridge_objects_sha256_check", """sha256 COLLATE "C" ~ '^[0-9a-f]{64}$'""");
            });
            entity.HasKey(row => row.ObjectKey).HasName("cellbridge_objects_pkey");
            entity.Property(row => row.ObjectKey).HasColumnName("object_key").HasMaxLength(64);
            entity.Property(row => row.Length).HasColumnName("length");
            entity.Property(row => row.Sha256).HasColumnName("sha256").HasMaxLength(64);
        });
        modelBuilder.Entity<ChunkRow>(entity =>
        {
            entity.ToTable("cellbridge_chunks", table =>
            {
                table.HasCheckConstraint("cellbridge_chunks_ordinal_check", "ordinal >= 0");
                table.HasCheckConstraint("cellbridge_chunks_length_check", "octet_length(bytes) BETWEEN 1 AND 65536");
            });
            entity.HasKey(row => new { row.ObjectKey, row.Ordinal }).HasName("cellbridge_chunks_pkey");
            entity.Property(row => row.ObjectKey).HasColumnName("object_key").HasMaxLength(64);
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
