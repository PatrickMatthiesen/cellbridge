using System.Text.Json.Nodes;
using System.Text.Json.Serialization;

namespace CellBridge.Lists;

/// <summary>One host-defined form version. A null tenant matches actors without a tenant.</summary>
public sealed record ListFormDefinition(string? TenantId, Guid WorkspaceId, Guid ListId, Guid Id, long Version,
    long SchemaVersion, IReadOnlyList<ListFormField> Fields);

/// <summary>Offers an editable field in the form. Required can add to the schema's requirement.</summary>
public sealed record ListFormField(Guid FieldId, string? Label = null, string? HelpText = null,
    bool Required = false, bool ShowDefault = false);

/// <summary>The form definition available to a contributor.</summary>
public sealed record ListForm(Guid Id, long Version, long SchemaVersion, IReadOnlyList<ListFormInput> Fields);

public sealed record ListFormInput(Guid FieldId, string Label, string? HelpText, bool Required, ListFieldType Type,
    int MaxLength, IReadOnlyList<FieldChoice>? Choices, int? MaxSelections, string? CurrencyCode,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] JsonNode? InitialValue);

/// <summary>Id is the standard Lists create operation and record ID.</summary>
public sealed record SubmitListFormRequest(Guid Id, long SchemaVersion, JsonObject Values);
