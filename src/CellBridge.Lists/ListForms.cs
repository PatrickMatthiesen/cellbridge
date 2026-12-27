using System.Collections.Frozen;
using System.Diagnostics.CodeAnalysis;
using System.Text.Json.Nodes;

namespace CellBridge.Lists;

/// <summary>An immutable registry and submission API for host-defined forms.</summary>
public sealed class ListForms
{
    private readonly FrozenDictionary<(string? Tenant, Guid Workspace, Guid List, Guid Id, long Version), ListFormDefinition> _definitions;

    public ListForms(IEnumerable<ListFormDefinition> definitions)
    {
        ArgumentNullException.ThrowIfNull(definitions);
        var entries = new Dictionary<(string?, Guid, Guid, Guid, long), ListFormDefinition>();
        foreach (var definition in definitions)
        {
            ArgumentNullException.ThrowIfNull(definition);
            ListValidation.Require(definition.WorkspaceId != Guid.Empty && definition.ListId != Guid.Empty &&
                definition.Id != Guid.Empty && definition.Version > 0 && definition.SchemaVersion > 0,
                "A form requires nonempty IDs and positive versions.");
            if (definition.TenantId is { } tenant) ListValidation.Text(tenant, 1024, "Tenant ID");
            ListValidation.Require(definition.Fields is not null, "Form fields are required.");
            var fields = definition.Fields.ToArray();
            var fieldIds = new HashSet<Guid>();
            foreach (var field in fields)
            {
                ListValidation.Require(field is not null && field.FieldId != Guid.Empty && fieldIds.Add(field.FieldId),
                    "Each form field must have a distinct nonempty ID.");
                if (field.Label is not null) ListValidation.Text(field.Label, 200, "Form field label");
                if (field.HelpText is not null)
                    ListValidation.Text(field.HelpText, 2048, "Form field help", allowEmpty: true, allowNewlines: true);
            }
            ListValidation.Require(entries.TryAdd(
                (definition.TenantId, definition.WorkspaceId, definition.ListId, definition.Id, definition.Version),
                definition with { Fields = Array.AsReadOnly(fields) }), "Duplicate form version.");
        }
        _definitions = entries.ToFrozenDictionary();
    }

    public async Task<ListForm> GetAsync(IListEngine engine, ListActor actor, Guid workspaceId, Guid listId,
        Guid formId, long formVersion, CancellationToken ct = default)
    {
        var (schemaVersion, fields) = await ReadAsync(engine, actor, workspaceId, listId, formId, formVersion, ct);
        return new(formId, formVersion, schemaVersion, fields.Select(field =>
            new ListFormInput(field.Schema.Id, field.Form.Label ?? field.Schema.Name, field.Form.HelpText, field.Required,
                field.Schema.Type, field.Schema.MaxLength, field.Schema.Choices?.ToArray(), field.Schema.MaxSelections,
                field.Schema.CurrencyCode, field.Form.ShowDefault ? field.Schema.DefaultValue?.DeepClone() : null)).ToArray());
    }

    public async Task<CreateRecordResult> SubmitAsync(IListEngine engine, ListActor actor, Guid workspaceId,
        Guid listId, Guid formId, long formVersion, SubmitListFormRequest request, CancellationToken ct = default)
    {
        var (schemaVersion, fields) = await ReadAsync(engine, actor, workspaceId, listId, formId, formVersion, ct);
        ListValidation.Require(request is not null && request.Id != Guid.Empty && request.SchemaVersion > 0 &&
            request.Values is not null, "A form submission requires an operation ID, schema version and values.");
        if (request.SchemaVersion != schemaVersion)
            throw new ListException(ListFailure.Conflict, "The current schema version is required.");

        var values = (JsonObject)request.Values.DeepClone();
        var offered = fields.ToDictionary(field => field.Schema.Id.ToString("D"), StringComparer.Ordinal);
        foreach (var key in values.Select(value => value.Key))
            ListValidation.Require(offered.ContainsKey(key), "Unknown field ID.");
        foreach (var (key, field) in offered)
        {
            if (field.Required)
                ListValidation.Require((values.TryGetPropertyValue(key, out var value) ? value : field.Schema.DefaultValue)
                    is not null, "A required field is missing or null.");
        }

        // Keep the original value envelope for the engine's create digest and default handling.
        return await engine.CreateRecordAsync(actor, workspaceId, listId, new(request.Id, request.SchemaVersion, values), ct);
    }

    private async Task<(long SchemaVersion, FormField[] Fields)> ReadAsync(IListEngine engine, ListActor actor,
        Guid workspaceId, Guid listId, Guid formId, long formVersion, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(actor.Subject) ||
            !_definitions.TryGetValue((actor.TenantId, workspaceId, listId, formId, formVersion), out var form))
            throw new ListException(ListFailure.NotFound, "Form not found.");
        if (engine is not IListWriteDefinitionReader writer)
            throw new ListException(ListFailure.NotSupported, "The list engine does not support authorized form schema reads.");

        var schema = await writer.GetWriteDefinitionAsync(actor, workspaceId, listId, ct);
        if (schema.WorkspaceId != workspaceId || schema.Id != listId)
            throw new ListException(ListFailure.NotFound, "Form not found.");
        if (schema.SchemaVersion != form.SchemaVersion)
            throw new ListException(ListFailure.Conflict, "The list schema changed.");

        var unoffered = schema.Fields.ToDictionary(field => field.Id);
        var fields = new FormField[form.Fields.Count];
        for (var i = 0; i < fields.Length; i++)
        {
            var field = form.Fields[i];
            if (!unoffered.Remove(field.FieldId, out var current) ||
                current.Display is { Hidden: true } or { ReadOnly: true })
                InvalidForm();
            fields[i] = new(field, current);
        }
        if (unoffered.Values.Any(field => field.Required && field.DefaultValue is null))
            InvalidForm();
        return (schema.SchemaVersion, fields);
    }

    [DoesNotReturn]
    private static void InvalidForm() =>
        throw new ListException(ListFailure.Conflict, "The form configuration is incompatible with the current schema.");

    private readonly record struct FormField(ListFormField Form, ListField Schema)
    {
        public bool Required => Form.Required || Schema.Required;
    }
}
