# Lists field defaults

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
