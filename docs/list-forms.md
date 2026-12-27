# Authenticated Lists forms

A form lets an existing list contributor create a record from a host-selected
set of fields. The host supplies authentication, a Lists engine and its normal
permissions, the form definitions, and the UI that renders them.

## Register a form

Set `CellBridgeListsOptions.Forms` in the host's existing Lists configuration
before mapping the routes. The IDs below come from the host's existing workspace,
list and schema. Keep the form ID stable across revisions and assign a new
positive version when the definition changes.

```csharp
using CellBridge.Lists;
using CellBridge.Lists.AspNetCore;

builder.Services.AddCellBridgeLists(options =>
{
    options.ActorResolver = ResolveListActor; // Host identity mapping
    options.Forms = new ListForms(
    [
        new ListFormDefinition(tenantId, workspaceId, requestsListId, requestFormId,
            Version: 1, SchemaVersion: 4,
            Fields:
            [
                new(summaryFieldId, Label: "What do you need?", Required: true),
                new(categoryFieldId, HelpText: "Choose the closest category.", ShowDefault: true)
            ])
    ]);
});

// Configure the host's existing authentication and antiforgery flow.
app.MapCellBridgeLists();
```

The registry snapshots definitions at startup and rejects duplicate versions
in the same tenant, workspace, list and form ID. Tenant IDs match
`ListActor.TenantId` exactly. Use `null` for actors without a tenant. The host
derives the actor and tenant from the authenticated identity. Form route values
and request bodies carry no actor or tenant overrides.

Both operations require normal Read and Write access through
`IListWriteDefinitionReader`. CellBridge's PostgreSQL and SQL Server engines
implement this interface. The typed SDK entry points, `ListForms.GetAsync` and
`ListForms.SubmitAsync`, take the authenticated actor from the calling host.

## Fetch and submit

With the default Lists route prefix, use the same explicit form version for
both calls.

```text
GET  /api/workspaces/{workspaceId}/lists/{listId}/forms/{formId}/{formVersion}
POST /api/workspaces/{workspaceId}/lists/{listId}/forms/{formId}/{formVersion}/submissions
```

The GET response includes the form ID, version, pinned schema version, and
editable inputs in registration order. Each input includes its field ID, type
and applicable editing metadata. The host can override the field label and
provide help text. `ShowDefault` exposes the current schema default for that
offered field as `initialValue`.

POST accepts JSON and uses the existing Lists antiforgery and integration
authentication rules. Send the `schemaVersion` returned by GET and a new UUID
for each intended record. Use canonical lowercase UUIDs as field keys.

```json
{
  "id": "192342df-0735-44bc-92be-707f9407506b",
  "schemaVersion": 4,
  "values": {
    "26dcaa20-b14d-4093-8db7-7ad83089f3bd": "Replacement laptop charger"
  }
}
```

The create path applies schema defaults to omitted fields and validates the
result. A form may require additional offered fields. Omission uses a schema
default if one exists, and explicit null fails for required fields. Only
offered fields may appear in `values`. Hidden and read-only schema fields
cannot be offered. Every required field outside the form needs a schema
default. The form response excludes their IDs and defaults.

A successful POST returns HTTP 201 and a standard create receipt with
`id`, `revision`, `number` and `replayed`. To retry an uncertain request, send
the same ID, schema version and values. The engine's receipt rules apply to
the ID across create routes on that list. Changed values conflict. Replay
requires the form to remain registered, the same schema to remain current,
and the submitter to retain list access. The engine applies its existing
reference permissions to new records. A receipt replay returns only the
original receipt and can succeed after reference-target access changes.

If the list schema changes, GET and POST return HTTP 409 for the stale
form version. Register a new form version pinned to the current schema.
Authorization failures and unknown forms use the Lists HTTP 404 response.
Anonymous requests to enabled routes receive HTTP 401.

## Host responsibilities and limits

The host provides form links, UI, and any authorized reference picker. The form
definition exposes the input type for references and leaves target discovery
to the host. Form configuration applies to these routes. The host's existing
Lists endpoints continue to enforce their own permission and validation rules.
Access checks run during the schema read and the normal create path authorizes
the write again. These are separate engine operations.

Form definitions live in host configuration. The API covers authenticated
record creation and uses the existing Lists record storage and create receipts.
