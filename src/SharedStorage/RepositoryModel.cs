using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.ChangeTracking;
using Microsoft.EntityFrameworkCore.Storage.ValueConversion;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Storage.Shared;

internal static class RepositoryModel
{
    internal const string BinaryKeyCollation = "Latin1_General_100_BIN2";
    // The fingerprint uses the original Package object text from canonical JSON.
    // PostgreSQL json preserves that text. SQL Server receives ASCII JSON from the serializer.
    private const string PostgreSqlRevisionProjectionCheck = """
        COALESCE(
            "RevisionNumber" > 0
            AND ("Json"::json ->> 'ResourceId') = "ResourceId"::text
            AND ("Json"::json ->> 'LifecycleGeneration') = "Lifecycle"::text
            AND ("Json"::json ->> 'RevisionNumber') = "RevisionNumber"::text
            AND "PackageDigest" COLLATE "C" ~ '^[0-9a-f]{64}$'
            AND ("Json"::json -> 'Package' ->> 'PackageDigest') = "PackageDigest"
            AND "PackageIdentityHash" = encode(sha256(convert_to(
                ("Json"::json ->> 'ContentVersion') || ':' || ("Json"::json -> 'Package')::text, 'UTF8')), 'hex'),
            false)
        """;
    private const string SqlServerRevisionProjectionCheck = """
        CASE WHEN [RevisionNumber] > 0
            AND JSON_VALUE(CONVERT(varchar(max), [Json]), '$.ResourceId') = LOWER(CONVERT(char(36), [ResourceId]))
            AND JSON_VALUE(CONVERT(varchar(max), [Json]), '$.LifecycleGeneration') = CONVERT(varchar(20), [Lifecycle])
            AND JSON_VALUE(CONVERT(varchar(max), [Json]), '$.RevisionNumber') = CONVERT(varchar(20), [RevisionNumber])
            AND LEN([PackageDigest]) = 64 AND [PackageDigest] NOT LIKE '%[^0-9a-f]%'
            AND DATALENGTH(JSON_VALUE(CONVERT(varchar(max), [Json]), '$.Package.PackageDigest')) = 128
            AND JSON_VALUE(CONVERT(varchar(max), [Json]), '$.Package.PackageDigest') COLLATE Latin1_General_100_BIN2 = [PackageDigest]
            AND [PackageIdentityHash] = LOWER(CONVERT(char(64), HASHBYTES('SHA2_256',
                CONVERT(varchar(max), JSON_VALUE(CONVERT(varchar(max), [Json]), '$.ContentVersion')) + ':' +
                CONVERT(varchar(max), JSON_QUERY(CONVERT(varchar(max), [Json]), '$.Package'))), 2))
            THEN 1 ELSE 0 END = 1
        """;

    internal static readonly (Type Type, string Table)[] Tables =
    [
        (typeof(RepositoryHeadRow), "heads"), (typeof(RepositoryCoordinationRow), "coordination"),
        (typeof(RepositoryEditorRow), "editors"), (typeof(RepositoryPartitionRow), "partitions"),
        (typeof(RepositoryElementRow), "elements"), (typeof(RepositoryVisibilityRow), "visibility"),
        (typeof(RepositoryGraphRow), "graph"), (typeof(RepositoryBindingRow), "bindings"),
        (typeof(RepositoryBindingChangeRow), "binding_changes"), (typeof(RepositoryCheckpointRow), "checkpoints"),
        (typeof(RepositoryRevisionRow), "revisions"), (typeof(RepositoryReceiptRow), "receipts"),
        (typeof(RepositoryPathRow), "paths"), (typeof(RepositoryDeliveryRow), "deliveries"),
        (typeof(RepositoryReferenceRow), "references"), (typeof(RepositoryDeltaRow), "deltas"),
        (typeof(RepositoryMappingRow), "mappings"), (typeof(RepositoryMappingIntervalRow), "mapping_intervals"),
        (typeof(RepositoryMappingRootRow), "mapping_roots"), (typeof(RepositoryMappingClaimRow), "mapping_claims"),
        (typeof(RepositoryPackageIndexRow), "package_indexes"),
        (typeof(RepositoryCollaborationRow), "collaboration"),
        (typeof(RepositoryCollaborationPageRow), "collaboration_pages"),
    ];

    internal static void Configure(ModelBuilder model, bool postgres)
    {
        foreach (var (type, table) in Tables)
        {
            var entity = model.Entity(type);
            entity.ToTable((postgres ? "cellbridge_repository_" : "repository_") + table);
            foreach (var property in type.GetProperties())
            {
                var column = entity.Property(property.PropertyType, property.Name);
                if (property.PropertyType == typeof(string))
                {
                    column.IsRequired();
                    if (property.Name == "Json")
                    {
                        column.HasColumnType(postgres ? "text" : "varbinary(max)");
                        if (!postgres) column.HasConversion(new ValueConverter<string, byte[]>(value => DocumentEncoding.Encode(value), value => DocumentEncoding.Decode(value)));
                    }
                    if (property.Name == "PathKey") column.HasColumnType(postgres ? "text" : "nvarchar(max)");
                    if (property.Name is not ("Json" or "PathKey")) column.HasMaxLength(property.Name == "Kind" ? 16 : 64).IsUnicode(false);
                    if (property.Name == "PathKey") column.UseCollation(postgres ? "C" : BinaryKeyCollation);
                    if (!postgres && property.Name is not ("Json" or "PathKey" or "Kind"))
                    {
                        column.UseCollation(BinaryKeyCollation);
                        if (property.Name is "PathHash" or "OperationHash" or "Sha256" or "PackageDigest" or "PackageIdentityHash") column.IsFixedLength();
                    }
                }
                if (property.PropertyType == typeof(decimal) || property.PropertyType == typeof(decimal?)) column.HasPrecision(20, 0);
                if (property.PropertyType == typeof(Guid)) column.ValueGeneratedNever();
            }
        }
        model.Entity<RepositoryHeadRow>().HasKey(x => x.ResourceId);
        model.Entity<RepositoryHeadRow>().HasIndex(x => new { x.IsDeleted, x.PathHash }).HasDatabaseName("IX_repository_heads_0");
        model.Entity<RepositoryHeadRow>().HasIndex(x => new { x.IsDeleted, x.DeliveryBlocked, x.PendingDeliveries, x.ResourceId }).HasDatabaseName("IX_repository_heads_1");
        model.Entity<RepositoryCoordinationRow>().HasKey(x => x.ResourceId);
        model.Entity<RepositoryEditorRow>().HasKey(x => new { x.ResourceId, x.ClientId });
        model.Entity<RepositoryEditorRow>().HasIndex(x => new { x.ResourceId, x.ExpiresUtc }).HasDatabaseName("IX_repository_editors_0");
        model.Entity<RepositoryPartitionRow>().HasKey(x => new { x.ResourceId, x.Lifecycle, x.Partition });
        model.Entity<RepositoryElementRow>().HasKey(x => new { x.ResourceId, x.Lifecycle, x.Partition, x.ElementKey });
        model.Entity<RepositoryElementRow>().HasIndex(x => new { x.ResourceId, x.Lifecycle, x.Partition, x.SerialGuid, x.SerialValue }).HasDatabaseName("IX_repository_elements_0");
        model.Entity<RepositoryVisibilityRow>().HasKey(x => new { x.ResourceId, x.Lifecycle, x.Partition, x.ElementKey, x.StartSequence });
        model.Entity<RepositoryVisibilityRow>().HasIndex(x => new { x.ResourceId, x.Lifecycle, x.Partition, x.EndSequence, x.StartSequence }).HasDatabaseName("IX_repository_visibility_0");
        model.Entity<RepositoryGraphRow>().HasKey(x => new { x.ResourceId, x.Lifecycle, x.Partition, x.Kind, x.OwnerKey, x.RecordKey });
        model.Entity<RepositoryDeltaRow>().HasKey(x => new { x.ResourceId, x.Lifecycle, x.Partition, x.Sequence });
        model.Entity<RepositoryVisibilityRow>().HasIndex(x => new { x.ResourceId, x.Lifecycle, x.Partition, x.ElementKey, x.EndSequence }).HasDatabaseName("IX_repository_visibility_1");
        model.Entity<RepositoryMappingRow>().HasKey(x => new { x.ResourceId, x.Lifecycle, x.Partition, x.MappingKey });
        model.Entity<RepositoryMappingIntervalRow>().HasKey(x => new { x.ResourceId, x.Lifecycle, x.Partition, x.MappingKey, x.StartSequence });
        model.Entity<RepositoryMappingIntervalRow>().HasIndex(x => new { x.ResourceId, x.Lifecycle, x.Partition, x.EndSequence, x.StartSequence }).HasDatabaseName("IX_repository_mapping_intervals_0");
        model.Entity<RepositoryMappingRootRow>().HasKey(x => new { x.ResourceId, x.Lifecycle, x.Partition, x.IndexKey });
        model.Entity<RepositoryMappingRootRow>().HasIndex(x => new { x.ResourceId, x.Lifecycle, x.Partition, x.Sequence }).HasDatabaseName("IX_repository_mapping_roots_0");
        model.Entity<RepositoryMappingClaimRow>().HasKey(x => new { x.ResourceId, x.Lifecycle, x.Partition, x.SerialGuid, x.SerialValue });
        model.Entity<RepositoryBindingRow>().HasKey(x => new { x.ResourceId, x.Lifecycle, x.Partition, x.BindingKey });
        model.Entity<RepositoryBindingChangeRow>().HasKey(x => new { x.ResourceId, x.Lifecycle, x.Partition, x.Sequence, x.BindingKey });
        model.Entity<RepositoryCheckpointRow>().HasKey(x => new { x.ResourceId, x.Lifecycle, x.Partition, x.Sequence, x.BindingKey });
        model.Entity<RepositoryRevisionRow>().HasKey(x => new { x.ResourceId, x.Lifecycle, x.RevisionNumber });
        model.Entity<RepositoryRevisionRow>().ToTable(table => table.HasCheckConstraint("CK_repository_revisions_projection",
            postgres ? PostgreSqlRevisionProjectionCheck : SqlServerRevisionProjectionCheck));
        model.Entity<RepositoryReceiptRow>().HasKey(x => new { x.ResourceId, x.Lifecycle, x.Family, x.Partition, x.OperationHash });
        model.Entity<RepositoryPathRow>().HasKey(x => x.PathHash);
        model.Entity<RepositoryPathRow>().HasIndex(x => x.ResourceId).HasDatabaseName("IX_repository_paths_0");
        model.Entity<RepositoryDeliveryRow>().HasKey(x => new { x.ResourceId, x.OperationId });
        model.Entity<RepositoryDeliveryRow>().HasIndex(x => new { x.ResourceId, x.Sequence }).HasDatabaseName("IX_repository_deliveries_0").IsUnique();
        model.Entity<RepositoryReferenceRow>().HasKey(x => new { x.ResourceId, x.ObjectKey });
        model.Entity<RepositoryReferenceRow>().Property(x => x.IsPending).HasDefaultValue(false);
        model.Entity<RepositoryReferenceRow>().HasIndex(x => x.IsPending).HasDatabaseName("IX_repository_references_pending")
            .HasFilter(postgres ? "\"IsPending\" = true" : "[IsPending] = 1");
        model.Entity<RepositoryReferenceRow>().Property(x => x.AdmissionBytes).HasDefaultValue(0L);
        model.Entity<RepositoryPackageIndexRow>().HasKey(x => new { x.ResourceId, x.Lifecycle, x.PackageDigest });
        model.Entity<RepositoryCollaborationRow>(entity =>
        {
            entity.HasKey(x => x.ResourceId);
            entity.Property(x => x.Version).IsConcurrencyToken();
            entity.HasIndex(x => x.ExpiresUtc).HasDatabaseName("IX_repository_collaboration_expires");
        });
        model.Entity<RepositoryCollaborationPageRow>(entity =>
        {
            entity.HasKey(x => new { x.ResourceId, x.Key, x.Page });
            var key = entity.Property(x => x.Key).HasMaxLength(80).UseCollation(postgres ? "C" : BinaryKeyCollation);
            // SQL Server's EF provider otherwise tracks string keys case-insensitively even with BIN2.
            if (!postgres) key.Metadata.SetValueComparer(ValueComparer.CreateDefault<string>(favorStructuralComparisons: false));
            entity.Property(x => x.Data).HasMaxLength(CollaborationChange.MaxPageBytes);
            entity.HasIndex(x => new { x.ResourceId, x.Version }).HasDatabaseName("IX_repository_collaboration_pages_version");
            entity.HasOne<RepositoryCollaborationRow>().WithMany().HasForeignKey(x => x.ResourceId)
                .OnDelete(DeleteBehavior.Cascade).HasConstraintName("FK_repository_collaboration_pages_room");
            entity.ToTable(table =>
            {
                table.HasCheckConstraint("CK_repository_collaboration_pages_key", postgres
                    ? "\"Key\" ~ '^[A-Za-z0-9:-]+$'"
                    : "DATALENGTH([Key]) > 0 AND ([Key] + ':') NOT LIKE '%[^A-Za-z0-9:-]%'");
                table.HasCheckConstraint("CK_repository_collaboration_pages_data", postgres
                    ? $"octet_length(\"Data\") <= {CollaborationChange.MaxPageBytes}"
                    : $"DATALENGTH([Data]) <= {CollaborationChange.MaxPageBytes}");
            });
        });
        foreach (var (type, table) in Tables)
        {
            var key = model.Model.FindEntityType(type)!.FindPrimaryKey()!;
            model.Entity(type).HasKey(key.Properties.Select(property => property.Name).ToArray()).HasName("PK_repository_" + table);
        }
    }
}
