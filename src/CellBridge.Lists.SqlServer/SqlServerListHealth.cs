using Microsoft.EntityFrameworkCore;

namespace CellBridge.Lists.SqlServer;

internal sealed partial class EfListEngine
{
    private static async Task CheckConfigurationAsync(SqlServerListDbContext db, CancellationToken ct)
    {
        // A single round trip per session. Check the current principal and database
        // every time, including after a successful explicit health check.
        var migrations = System.Text.Json.JsonSerializer.Serialize(db.Database.GetMigrations());
        var check = await db.Database.SqlQuery<ConfigurationCheck>($"""
            SELECT
              (SELECT CASE WHEN COUNT(*)=1 AND MIN(version)=1 THEN 1 ELSE 0 END
               FROM cellbridge_lists.schema_version) AS Versions,
              (SELECT COUNT(*) FROM cellbridge_lists.__CellBridgeListsMigrationsHistory h
               FULL JOIN OPENJSON({migrations}) m
                 ON h.MigrationId COLLATE Latin1_General_100_BIN2=m.value
                 AND DATALENGTH(h.MigrationId)=DATALENGTH(m.value)
               WHERE h.MigrationId IS NULL OR m.value IS NULL) AS MigrationMismatch,
              -- ANSI_WARNINGS implies ARITHABORT at all compatibility levels supporting OPENJSON.
              CASE WHEN SESSIONPROPERTY('ANSI_NULLS')=1 AND SESSIONPROPERTY('ANSI_PADDING')=1
                AND SESSIONPROPERTY('ANSI_WARNINGS')=1 AND SESSIONPROPERTY('QUOTED_IDENTIFIER')=1
                AND SESSIONPROPERTY('CONCAT_NULL_YIELDS_NULL')=1 AND SESSIONPROPERTY('NUMERIC_ROUNDABORT')=0
                THEN 1 ELSE 0 END AS IndexedColumns,
              CASE WHEN
                COALESCE(IS_SRVROLEMEMBER('sysadmin'),1)=0
                AND COALESCE(IS_MEMBER('db_owner'),1)=0
                AND COALESCE(IS_MEMBER('db_ddladmin'),1)=0
                AND HAS_PERMS_BY_NAME(DB_NAME(),'DATABASE','CONTROL')=0
                AND HAS_PERMS_BY_NAME(DB_NAME(),'DATABASE','ALTER ANY SECURITY POLICY')=0
                AND HAS_PERMS_BY_NAME(DB_NAME(),'DATABASE','ALTER ANY USER')=0
                AND HAS_PERMS_BY_NAME(DB_NAME(),'DATABASE','ALTER ANY ROLE')=0
                AND HAS_PERMS_BY_NAME(DB_NAME(),'DATABASE','CREATE TABLE')=0
                AND HAS_PERMS_BY_NAME(DB_NAME(),'DATABASE','CREATE SCHEMA')=0
                AND HAS_PERMS_BY_NAME('cellbridge_lists','SCHEMA','ALTER')=0
                AND HAS_PERMS_BY_NAME('cellbridge_lists','SCHEMA','CONTROL')=0
                AND HAS_PERMS_BY_NAME('cellbridge_lists','SCHEMA','TAKE OWNERSHIP')=0
                AND HAS_PERMS_BY_NAME('cellbridge_lists','SCHEMA','VIEW DEFINITION')=1
                AND (SELECT delayed_durability_desc FROM sys.databases WHERE database_id=DB_ID())='DISABLED'
                THEN 1 ELSE 0 END AS Safe,
              (
                SELECT COUNT(*) FROM sys.security_policies policy
                JOIN sys.schemas ns ON ns.schema_id=policy.schema_id
                WHERE ns.name='cellbridge_lists' AND policy.is_enabled=1 AND policy.is_schema_bound=1
                    AND EXISTS (SELECT 1 FROM sys.security_predicates predicate
                        JOIN sys.tables target ON target.object_id=predicate.target_object_id
                        WHERE predicate.object_id=policy.object_id
                            AND target.schema_id=ns.schema_id AND policy.name=target.name+'_isolation'
                            AND target.name IN ('workspaces','memberships','lists','list_schemas','list_counters','list_grants',
                                'records','record_tombstones','create_receipts','record_references','saved_views','audit_events',
                                'record_revisions','deleted_records','record_unique_values','record_discussions',
                                'record_discussion_messages'))
                    AND (SELECT COUNT(*) FROM sys.security_predicates predicate WHERE predicate.object_id=policy.object_id)=3
              ) AS Policies,
              (SELECT COUNT(*) FROM sys.indexes
               WHERE object_id=OBJECT_ID('cellbridge_lists.record_unique_values')
                 AND name='record_unique_values_by_field' AND is_unique=1 AND is_disabled=0 AND has_filter=0
              ) AS UniqueValueIndexes,
              (
                SELECT COUNT(*) FROM sys.triggers
                WHERE object_id=OBJECT_ID('cellbridge_lists.immutable_workspace_authorization_anchor')
                    AND parent_id=OBJECT_ID('cellbridge_lists.workspaces') AND is_disabled=0
              ) AS Triggers,
              (SELECT TOP(1) CONCAT(required.permission, ' on ', required.tableName)
               FROM OPENJSON({ExpectedPermissions})
                 WITH (tableName nvarchar(256), permission nvarchar(32)) required
               WHERE COALESCE(HAS_PERMS_BY_NAME(required.tableName, 'OBJECT', required.permission), 0) <> 1
               ORDER BY required.tableName, required.permission) AS Missing,
              (SELECT TOP(1) CONCAT(permission.name, ' on ', ns.name, '.', target.name)
               FROM sys.objects target JOIN sys.schemas ns ON ns.schema_id=target.schema_id
               CROSS JOIN (VALUES ('SELECT'),('INSERT'),('UPDATE'),('DELETE'),('EXECUTE'),('REFERENCES'),('ALTER'),('CONTROL'),('TAKE OWNERSHIP')) permission(name)
               WHERE ns.name='cellbridge_lists' AND target.type IN ('U','FN','IF','TF','FS','FT')
                 AND HAS_PERMS_BY_NAME(QUOTENAME(ns.name)+'.'+QUOTENAME(target.name), 'OBJECT', permission.name)=1
                 AND NOT EXISTS (SELECT 1 FROM OPENJSON({ExpectedPermissions})
                     WITH (tableName nvarchar(256), permission nvarchar(32)) required
                     WHERE required.tableName=ns.name+'.'+target.name AND required.permission=permission.name)
               ORDER BY target.name, permission.name) AS Excess
            """).SingleAsync(ct);
        if (check.MigrationMismatch != 0)
            throw new ListException(ListFailure.Unavailable, "Explicit SQL Server Lists migration is required.");
        if (check.IndexedColumns != 1)
            throw new ListException(ListFailure.Unavailable, "SQL Server Lists requires session SET options for indexed computed columns.");
        if (check.Safe != 1)
            throw new ListException(ListFailure.Unavailable, "The SQL Server Lists runtime requires restricted permissions, schema metadata access and delayed durability set to DISABLED.");
        if (check.Missing is not null)
            throw new ListException(ListFailure.Unavailable, $"Missing SQL Server Lists runtime permission: {check.Missing}.");
        if (check.Excess is not null)
            throw new ListException(ListFailure.Unavailable, $"Excess SQL Server Lists runtime permission: {check.Excess}.");
        if (check.Versions != 1 || check.Policies != 17 || check.Triggers != 1 || check.UniqueValueIndexes != 1)
            throw InvalidStored();
    }

    private sealed class ConfigurationCheck
    {
        public int Versions { get; init; }
        public int MigrationMismatch { get; init; }
        public int IndexedColumns { get; init; }
        public int Safe { get; init; }
        public int Policies { get; init; }
        public int UniqueValueIndexes { get; init; }
        public int Triggers { get; init; }
        public string? Missing { get; init; }
        public string? Excess { get; init; }
    }

    // Runtime minimum permissions, including exact-query functions. Setup/migrations must use another principal.
    // No database/schema owner, DDL or security-policy authority is permitted.
    internal static readonly (string Object, string[] Permissions)[] RuntimePermissions =
    [
        ("schema_version", ["SELECT"]),
        ("templates", ["SELECT"]),
        ("record_references", ["SELECT", "INSERT", "UPDATE", "DELETE"]),
        (SqlServerListDbContext.MigrationsHistoryTable, ["SELECT"]),
        ("workspaces", ["SELECT", "UPDATE"]),
        ("memberships", ["SELECT", "INSERT", "UPDATE", "DELETE"]),
        ("lists", ["SELECT", "INSERT", "UPDATE"]),
        ("list_schemas", ["SELECT", "INSERT"]),
        ("list_counters", ["SELECT", "INSERT", "UPDATE"]),
        ("list_grants", ["SELECT", "INSERT", "UPDATE", "DELETE"]),
        ("records", ["SELECT", "INSERT", "UPDATE", "DELETE"]),
        ("saved_views", ["SELECT", "INSERT", "UPDATE", "DELETE"]),
        ("scalar_key", ["EXECUTE"]),
        ("uuid_key", ["EXECUTE"]),
        ("key_compare", ["EXECUTE"]),
        ("record_tombstones", ["SELECT", "INSERT"]),
        ("record_revisions", ["SELECT", "INSERT", "DELETE"]),
        ("deleted_records", ["SELECT", "INSERT", "DELETE"]),
        ("record_unique_values", ["SELECT", "INSERT", "DELETE"]),
        ("record_discussions", ["SELECT", "INSERT", "UPDATE"]),
        ("record_discussion_messages", ["SELECT", "INSERT"]),
        ("create_receipts", ["SELECT", "INSERT", "DELETE"]),
        ("audit_events", ["SELECT", "INSERT"])
    ];

    private static readonly string ExpectedPermissions = System.Text.Json.JsonSerializer.Serialize(
        RuntimePermissions.SelectMany(entry => entry.Permissions.Select(permission =>
            new { tableName = "cellbridge_lists." + entry.Object, permission })));
}
