using Microsoft.EntityFrameworkCore.Migrations;

namespace CellBridge.Storage.SqlServer.Migrations;

internal sealed partial class InitialNormalizedDocumentStorage : Migration
{
    internal const string MigrationId = "20261227120000_InitialNormalizedDocumentStorage";

    protected override void Up(MigrationBuilder migrationBuilder)
    {
        migrationBuilder.EnsureSchema(name: SqlServerDocumentDbContext.Schema);
        migrationBuilder.Sql("""
            SET ANSI_NULLS, ANSI_PADDING, ANSI_WARNINGS, ARITHABORT, CONCAT_NULL_YIELDS_NULL, QUOTED_IDENTIFIER ON;
            SET NUMERIC_ROUNDABORT OFF;

            CREATE TABLE cellbridge_documents.schema_version (
                [Id] int NOT NULL,
                [Version] int NOT NULL,
                CONSTRAINT [PK_schema_version] PRIMARY KEY ([Id]),
                CONSTRAINT [schema_singleton] CHECK ([Id] = 1)
            );
            INSERT INTO cellbridge_documents.schema_version ([Id], [Version]) VALUES (1, 1);

            CREATE TABLE cellbridge_documents.recovery_receipts (
                [OperationId] uniqueidentifier NOT NULL,
                [Data] varbinary(max) NOT NULL,
                CONSTRAINT [PK_recovery_receipts] PRIMARY KEY ([OperationId])
            );

            CREATE TABLE cellbridge_documents.objects (
                [Key] char(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [Length] bigint NOT NULL,
                [Sha256] char(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                CONSTRAINT [PK_objects] PRIMARY KEY ([Key]),
                CONSTRAINT [objects_length] CHECK ([Length] >= 0)
            );

            CREATE TABLE cellbridge_documents.chunks (
                [Key] char(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [Ordinal] int NOT NULL,
                [Bytes] varbinary(max) NOT NULL,
                CONSTRAINT [PK_chunks] PRIMARY KEY ([Key], [Ordinal]),
                CONSTRAINT [chunks_ordinal] CHECK ([Ordinal] >= 0),
                CONSTRAINT [chunks_length] CHECK (DATALENGTH([Bytes]) BETWEEN 1 AND 65536),
                CONSTRAINT [FK_chunks_objects_Key] FOREIGN KEY ([Key]) REFERENCES cellbridge_documents.objects ([Key])
            );

            CREATE TABLE cellbridge_documents.repository_heads (
                [PathKey] nvarchar(max) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [ResourceId] uniqueidentifier NOT NULL,
                [PathHash] char(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [Lifecycle] bigint NOT NULL,
                [StateVersion] bigint NOT NULL,
                [IsDeleted] bit NOT NULL,
                [PendingDeliveries] int NOT NULL,
                [DeliveryBlocked] bit NOT NULL,
                [Json] varbinary(max) NOT NULL,
                [PathPrefix] AS ISNULL(CONVERT(nvarchar(384), [PathKey]), N'') COLLATE Latin1_General_100_BIN2,
                CONSTRAINT [PK_repository_heads] PRIMARY KEY ([ResourceId])
            );
            CREATE INDEX [IX_repository_heads_0] ON cellbridge_documents.repository_heads ([IsDeleted], [PathHash]);
            CREATE INDEX [IX_repository_heads_1] ON cellbridge_documents.repository_heads ([IsDeleted], [DeliveryBlocked], [PendingDeliveries], [ResourceId]);
            CREATE INDEX [IX_repository_heads_catalog] ON cellbridge_documents.repository_heads ([PathPrefix], [ResourceId]) WHERE [IsDeleted] = 0;

            CREATE TABLE cellbridge_documents.repository_coordination (
                [ResourceId] uniqueidentifier NOT NULL,
                [Json] varbinary(max) NOT NULL,
                CONSTRAINT [PK_repository_coordination] PRIMARY KEY ([ResourceId])
            );

            CREATE TABLE cellbridge_documents.repository_editors (
                [ResourceId] uniqueidentifier NOT NULL,
                [ClientId] uniqueidentifier NOT NULL,
                [ExpiresUtc] datetime2 NOT NULL,
                [Json] varbinary(max) NOT NULL,
                CONSTRAINT [PK_repository_editors] PRIMARY KEY ([ResourceId], [ClientId])
            );
            CREATE INDEX [IX_repository_editors_0] ON cellbridge_documents.repository_editors ([ResourceId], [ExpiresUtc]);

            CREATE TABLE cellbridge_documents.repository_partitions (
                [ResourceId] uniqueidentifier NOT NULL,
                [Lifecycle] bigint NOT NULL,
                [Partition] int NOT NULL,
                [Sequence] bigint NOT NULL,
                [CheckpointSequence] bigint NOT NULL,
                [ReplayChanges] int NOT NULL,
                [ReplayBytes] bigint NOT NULL,
                [Json] varbinary(max) NOT NULL,
                CONSTRAINT [PK_repository_partitions] PRIMARY KEY ([ResourceId], [Lifecycle], [Partition])
            );

            CREATE TABLE cellbridge_documents.repository_elements (
                [ResourceId] uniqueidentifier NOT NULL,
                [Lifecycle] bigint NOT NULL,
                [Partition] int NOT NULL,
                [ElementKey] varchar(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [SerialGuid] uniqueidentifier NOT NULL,
                [SerialValue] decimal(20,0) NOT NULL,
                [Json] varbinary(max) NOT NULL,
                CONSTRAINT [PK_repository_elements] PRIMARY KEY ([ResourceId], [Lifecycle], [Partition], [ElementKey])
            );
            CREATE INDEX [IX_repository_elements_0] ON cellbridge_documents.repository_elements ([ResourceId], [Lifecycle], [Partition], [SerialGuid], [SerialValue]);

            CREATE TABLE cellbridge_documents.repository_visibility (
                [ResourceId] uniqueidentifier NOT NULL,
                [Lifecycle] bigint NOT NULL,
                [Partition] int NOT NULL,
                [ElementKey] varchar(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [StartSequence] bigint NOT NULL,
                [EndSequence] bigint NULL,
                CONSTRAINT [PK_repository_visibility] PRIMARY KEY ([ResourceId], [Lifecycle], [Partition], [ElementKey], [StartSequence])
            );
            CREATE INDEX [IX_repository_visibility_0] ON cellbridge_documents.repository_visibility ([ResourceId], [Lifecycle], [Partition], [EndSequence], [StartSequence]);
            CREATE INDEX [IX_repository_visibility_1] ON cellbridge_documents.repository_visibility ([ResourceId], [Lifecycle], [Partition], [ElementKey], [EndSequence]);

            CREATE TABLE cellbridge_documents.repository_graph (
                [ResourceId] uniqueidentifier NOT NULL,
                [Lifecycle] bigint NOT NULL,
                [Partition] int NOT NULL,
                [Kind] varchar(16) NOT NULL,
                [OwnerKey] varchar(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [RecordKey] varchar(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [Json] varbinary(max) NOT NULL,
                CONSTRAINT [PK_repository_graph] PRIMARY KEY ([ResourceId], [Lifecycle], [Partition], [Kind], [OwnerKey], [RecordKey])
            );

            CREATE TABLE cellbridge_documents.repository_bindings (
                [ResourceId] uniqueidentifier NOT NULL,
                [Lifecycle] bigint NOT NULL,
                [Partition] int NOT NULL,
                [BindingKey] varchar(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [Json] varbinary(max) NOT NULL,
                CONSTRAINT [PK_repository_bindings] PRIMARY KEY ([ResourceId], [Lifecycle], [Partition], [BindingKey])
            );

            CREATE TABLE cellbridge_documents.repository_binding_changes (
                [ResourceId] uniqueidentifier NOT NULL,
                [Lifecycle] bigint NOT NULL,
                [Partition] int NOT NULL,
                [Sequence] bigint NOT NULL,
                [BindingKey] varchar(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [Json] varbinary(max) NOT NULL,
                CONSTRAINT [PK_repository_binding_changes] PRIMARY KEY ([ResourceId], [Lifecycle], [Partition], [Sequence], [BindingKey])
            );

            CREATE TABLE cellbridge_documents.repository_checkpoints (
                [ResourceId] uniqueidentifier NOT NULL,
                [Lifecycle] bigint NOT NULL,
                [Partition] int NOT NULL,
                [Sequence] bigint NOT NULL,
                [BindingKey] varchar(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [Json] varbinary(max) NOT NULL,
                CONSTRAINT [PK_repository_checkpoints] PRIMARY KEY ([ResourceId], [Lifecycle], [Partition], [Sequence], [BindingKey])
            );

            CREATE TABLE cellbridge_documents.repository_revisions (
                [ResourceId] uniqueidentifier NOT NULL,
                [Lifecycle] bigint NOT NULL,
                [RevisionNumber] decimal(20,0) NOT NULL,
                [PackageDigest] char(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [PackageIdentityHash] char(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [Json] varbinary(max) NOT NULL,
                CONSTRAINT [PK_repository_revisions] PRIMARY KEY ([ResourceId], [Lifecycle], [RevisionNumber]),
                CONSTRAINT [CK_repository_revisions_projection] CHECK (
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
                )
            );

            CREATE TABLE cellbridge_documents.repository_receipts (
                [ResourceId] uniqueidentifier NOT NULL,
                [Lifecycle] bigint NOT NULL,
                [Family] int NOT NULL,
                [Partition] int NOT NULL,
                [OperationHash] char(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [Json] varbinary(max) NOT NULL,
                CONSTRAINT [PK_repository_receipts] PRIMARY KEY ([ResourceId], [Lifecycle], [Family], [Partition], [OperationHash])
            );

            CREATE TABLE cellbridge_documents.repository_paths (
                [PathHash] char(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [PathKey] nvarchar(max) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [ResourceId] uniqueidentifier NOT NULL,
                CONSTRAINT [PK_repository_paths] PRIMARY KEY ([PathHash])
            );
            CREATE INDEX [IX_repository_paths_0] ON cellbridge_documents.repository_paths ([ResourceId]);

            CREATE TABLE cellbridge_documents.repository_deliveries (
                [ResourceId] uniqueidentifier NOT NULL,
                [OperationId] uniqueidentifier NOT NULL,
                [Sequence] bigint NOT NULL,
                [Json] varbinary(max) NOT NULL,
                CONSTRAINT [PK_repository_deliveries] PRIMARY KEY ([ResourceId], [OperationId])
            );
            CREATE UNIQUE INDEX [IX_repository_deliveries_0] ON cellbridge_documents.repository_deliveries ([ResourceId], [Sequence]);

            CREATE TABLE cellbridge_documents.repository_references (
                [ResourceId] uniqueidentifier NOT NULL,
                [ObjectKey] varchar(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [Length] bigint NOT NULL,
                [Sha256] char(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [ReferenceCount] bigint NOT NULL,
                [IsPending] bit NOT NULL CONSTRAINT [DF_repository_references_IsPending] DEFAULT 0,
                [AdmissionBytes] bigint NOT NULL CONSTRAINT [DF_repository_references_AdmissionBytes] DEFAULT 0,
                CONSTRAINT [PK_repository_references] PRIMARY KEY ([ResourceId], [ObjectKey])
            );
            CREATE INDEX [IX_repository_references_pending] ON cellbridge_documents.repository_references ([IsPending]) WHERE [IsPending] = 1;

            CREATE TABLE cellbridge_documents.repository_deltas (
                [ResourceId] uniqueidentifier NOT NULL,
                [Lifecycle] bigint NOT NULL,
                [Partition] int NOT NULL,
                [Sequence] bigint NOT NULL,
                [PreviousSequence] bigint NOT NULL,
                [EncodedBytes] bigint NOT NULL,
                [ChangeCount] int NOT NULL,
                CONSTRAINT [PK_repository_deltas] PRIMARY KEY ([ResourceId], [Lifecycle], [Partition], [Sequence])
            );

            CREATE TABLE cellbridge_documents.repository_mappings (
                [StartSequence] bigint NOT NULL,
                [ResourceId] uniqueidentifier NOT NULL,
                [Lifecycle] bigint NOT NULL,
                [Partition] int NOT NULL,
                [MappingKey] varchar(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [Json] varbinary(max) NOT NULL,
                CONSTRAINT [PK_repository_mappings] PRIMARY KEY ([ResourceId], [Lifecycle], [Partition], [MappingKey])
            );

            CREATE TABLE cellbridge_documents.repository_mapping_intervals (
                [ResourceId] uniqueidentifier NOT NULL,
                [Lifecycle] bigint NOT NULL,
                [Partition] int NOT NULL,
                [MappingKey] varchar(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [StartSequence] bigint NOT NULL,
                [EndSequence] bigint NULL,
                [Json] varbinary(max) NOT NULL,
                CONSTRAINT [PK_repository_mapping_intervals] PRIMARY KEY ([ResourceId], [Lifecycle], [Partition], [MappingKey], [StartSequence])
            );
            CREATE INDEX [IX_repository_mapping_intervals_0] ON cellbridge_documents.repository_mapping_intervals ([ResourceId], [Lifecycle], [Partition], [EndSequence], [StartSequence]);

            CREATE TABLE cellbridge_documents.repository_mapping_roots (
                [Json] varbinary(max) NOT NULL,
                [SerialGuid] uniqueidentifier NOT NULL,
                [SerialValue] decimal(20,0) NOT NULL,
                [ResourceId] uniqueidentifier NOT NULL,
                [Lifecycle] bigint NOT NULL,
                [Partition] int NOT NULL,
                [IndexKey] varchar(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [Sequence] bigint NOT NULL,
                CONSTRAINT [PK_repository_mapping_roots] PRIMARY KEY ([ResourceId], [Lifecycle], [Partition], [IndexKey])
            );
            CREATE INDEX [IX_repository_mapping_roots_0] ON cellbridge_documents.repository_mapping_roots ([ResourceId], [Lifecycle], [Partition], [Sequence]);

            CREATE TABLE cellbridge_documents.repository_mapping_claims (
                [ResourceId] uniqueidentifier NOT NULL,
                [Lifecycle] bigint NOT NULL,
                [Partition] int NOT NULL,
                [SerialGuid] uniqueidentifier NOT NULL,
                [SerialValue] decimal(20,0) NOT NULL,
                [Json] varbinary(max) NOT NULL,
                CONSTRAINT [PK_repository_mapping_claims] PRIMARY KEY ([ResourceId], [Lifecycle], [Partition], [SerialGuid], [SerialValue])
            );

            CREATE TABLE cellbridge_documents.repository_package_indexes (
                [ResourceId] uniqueidentifier NOT NULL,
                [Lifecycle] bigint NOT NULL,
                [PackageDigest] char(64) COLLATE Latin1_General_100_BIN2 NOT NULL,
                [Json] varbinary(max) NOT NULL,
                CONSTRAINT [PK_repository_package_indexes] PRIMARY KEY ([ResourceId], [Lifecycle], [PackageDigest])
            );
            """);
    }

    protected override void Down(MigrationBuilder migrationBuilder) =>
        throw new NotSupportedException("Downgrading normalized document storage is not supported.");
}
