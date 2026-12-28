# Lists field defaults and unique values

## Field defaults

Set `defaultValue` to a non-null JSON constant in a field definition. The
constant uses the field's normal JSON type and bounds. For example, use
`false` for a Boolean, `"pending"` for a declared choice ID, or
`["review"]` for a multiple choice field. An omitted or null
`defaultValue` in the schema means the field has no default.

Both relational providers apply the default when a create omits the field.
Explicit record values take precedence. An explicit JSON null stays null in
an optional field and fails validation in a required field. Defaults count
toward record and workspace size limits. Reference, document, note, person and
group fields cannot declare defaults.

A schema publication can set, replace or clear an unprotected field's default.
Template defaults follow the pinned template version. A default change applies
to future creates. Existing records, patches and restores retain their existing
rules for absent fields. A receipt retry uses its original schema version and
original payload, including any omitted fields.

Spreadsheet preview includes defaults in ready row values. Unmapped defaulted
fields and mapped blank cells use their defaults. An explicitly empty text
cell is a supplied value. Apply submits the original cell values through the
same create operation, so a retry can still identify the original request.

## Unique text values

Set `unique: true` on a new `Text` field with `maxLength` between 1 and
256 UTF-16 code units. For example, use it for an external ID or inventory code.
Supplied text must contain a non-whitespace character. Control characters and
Unicode line and paragraph separators are invalid. Equality is ordinal. Case,
spaces and Unicode normalization forms are significant. An absent value or
explicit null in an optional field reserves no key.

Each key belongs to one live record per workspace, list and field. Changing
or removing the value or deleting the record releases the key. Restoring a
record uses the current schema and reacquires its keys. An occupied key
returns a conflict and rolls back the operation. List archive retains record
keys. A default for a unique field competes for the same key as an explicitly
supplied value.

Choose uniqueness when creating the field, including when adding an optional
field to an existing list. The flag is fixed once published. Existing records
have no value for a newly added field. To introduce uniqueness for identifiers
already stored in another field, add a new unique field and copy values in
explicit patches. The engine does no automatic data rewrite or backfill.

Atomic record batches check uniqueness in request order. Put a release before
a patch that takes the released value. A conflict rolls back the entire batch.
Spreadsheet preview validates the input shape. Import apply and the row-wise
batch route enforce uniqueness at write time and report a conflicting row
independently of the other rows.

Both providers transactionally maintain indexed keys for populated unique
fields. Logical storage quotas already charge for the record values. The
derived keys add physical database storage. Ordinary record writes on lists
without unique fields issue no key maintenance commands.

Stop old Lists runtimes before upgrading. Run the
`20261227110000_RecordUniqueValues` migration on both providers. PostgreSQL
setup also refreshes runtime grants and advances its Lists schema to version 8.
On SQL Server, grant `SELECT, INSERT, DELETE` on
`cellbridge_lists.record_unique_values` to the restricted runtime user.
