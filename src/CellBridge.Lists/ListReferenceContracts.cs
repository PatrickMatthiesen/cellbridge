using System.Text.Json.Nodes;

namespace CellBridge.Lists;

public sealed record ReferenceLabel(Guid RecordId, long Number, JsonNode? Label);
public readonly record struct ReferenceLookup(Guid RecordId, Guid FieldId);
public sealed record ResolveReferencesRequest(IReadOnlyList<ReferenceLookup> Lookups);

/// <summary>A target ID without a label result identifies a reference to a missing target record.</summary>
public sealed record ReferenceResolution(Guid RecordId, Guid FieldId, Guid? TargetRecordId, ReferenceLabel? Target);
