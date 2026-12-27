# CellBridge customer workspace lists

![CellBridge logo](https://raw.githubusercontent.com/PatrickMatthiesen/cellbridge/main/src/CellBridge.WebDemo/wwwroot/images/cellbridge-logo.png)

Optional .NET 11 libraries for typed customer-workspace lists. These libraries
use a native list API and are independent of CellBridge's Office synchronization
protocols.

- `CellBridge.Lists` defines schemas, templates, validation, typed queries,
  merge previews, calculated columns and collection forms.
- `CellBridge.Lists.PostgreSql` stores JSONB records with workspace isolation,
  explicit list grants or an asynchronous host authority, conditional updates,
  references, numbering and audit.
- `CellBridge.Lists.SqlServer` stores lists in SQL Server. It supports built-in
  grants or host authorization, typed queries, paging, views and audit.
- `CellBridge.Lists.AspNetCore` provides HTTP endpoints, protected paging,
  import previews, CSV/XLSX exports and a restricted read-only OData feed.

Both storage providers support record history and restore, list archive and
recovery, personal and shared views, defaults and uniqueness constraints.
Hosts can opt into HTTP routes for authorized change feeds, batch edits,
record discussions, summaries and rollups. Each operation checks current
access. See the [Lists guide](https://github.com/PatrickMatthiesen/cellbridge/blob/main/docs/lists.md)
for provider setup, permissions and limits.

The host supplies authentication and maps its validated principal to a stable
`ListActor`. Database setup uses separate operator credentials; runtime uses a
non-owner role subject to row-level security. Workspace membership alone does
not grant access to a list.

Hidden fields and read-only display hints are presentation settings. They do
not restrict API permissions. A merge preview never authorizes an unconditional
overwrite; submit the resolved patch with the preview's current revision.

Both database providers run typed filters, ordering and paging in SQL. Check the
documented limits before choosing a deployment size.
The OData adapter is intended for Power Query exploration; native desktop and
hosted scheduled-refresh compatibility require separate qualification.

Use the same package version for every CellBridge package. The SQL Server Lists
package is independent of document storage and PostgreSQL. Configure
`SqlServerListDbContext` with EF Core `UseSqlServer`, then call
`SqlServerListMigrator.MigrateAsync` from a separate initializer with setup
credentials. Use `SqlServerListSetup` to provision workspaces, and give
`SqlServerListEngine` restricted runtime credentials. Registration and requests
never migrate schemas. See the Lists guide for required database permissions.
SQL Server performance and compatibility with external reporting clients have
not been tested.

See the repository's [list guide](https://github.com/PatrickMatthiesen/cellbridge/blob/main/docs/lists.md)
and [host authorization guide](https://github.com/PatrickMatthiesen/cellbridge/blob/main/docs/host-list-authorization.md)
and [document-library example](https://github.com/PatrickMatthiesen/cellbridge/tree/main/examples/DocumentLibrary)
for configuration, supported operations and limits. These packages are experimental.

## License

Licensed under the [MIT License](https://github.com/PatrickMatthiesen/cellbridge/blob/main/LICENSE).
