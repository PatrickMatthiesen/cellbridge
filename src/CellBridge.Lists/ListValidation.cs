using System.Buffers;
using System.Buffers.Text;
using System.Globalization;
using System.Diagnostics.CodeAnalysis;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace CellBridge.Lists;

/// <summary>Validation shared by all stores. Display metadata never controls write authorization.</summary>
public static partial class ListValidation
{
    public const int DecimalPrecision = 28;
    public const int DecimalScale = 12;

    private static readonly Type StringValueType = JsonValue.Create("")!.GetType();
    private static readonly Type BooleanValueType = JsonValue.Create(false)!.GetType();
    private static readonly Type Int32ValueType = JsonValue.Create(0)!.GetType();
    private static readonly Type Int64ValueType = JsonValue.Create(0L)!.GetType();
    private static readonly Type DecimalValueType = JsonValue.Create(0m)!.GetType();
    private static readonly HashSet<Type> NumericValueTypes =
    [
        JsonValue.Create((byte)0)!.GetType(), JsonValue.Create((sbyte)0)!.GetType(),
        JsonValue.Create((short)0)!.GetType(), JsonValue.Create((ushort)0)!.GetType(),
        Int32ValueType, JsonValue.Create(0U)!.GetType(),
        Int64ValueType, JsonValue.Create(0UL)!.GetType(),
        DecimalValueType, JsonValue.Create(0f)!.GetType(), JsonValue.Create(0d)!.GetType()
    ];

    public static void ValidateDefinition(ListDefinition definition, ListLimits limits)
    {
        ArgumentNullException.ThrowIfNull(definition);
        ArgumentNullException.ThrowIfNull(limits);
        Require(definition.Id != Guid.Empty && definition.WorkspaceId != Guid.Empty, "List and workspace IDs must be nonempty.");
        Require(definition.SchemaVersion > 0, "Schema version must be positive.");
        Text(definition.Name, 200, "List name");
        Require(definition.TemplateId.HasValue == definition.TemplateVersion.HasValue, "Template ID and version must be supplied together.");
        if (definition.TemplateId.HasValue)
            Require(definition.TemplateId != Guid.Empty && definition.TemplateVersion > 0, "Template identity is invalid.");
        if (definition.NumberPrefix is not null) Text(definition.NumberPrefix, 32, "Number prefix");
        Require(definition.Fields is not null, "Fields are required.");
        Budget(definition.Fields!.Count <= limits.MaxFields, "Field count exceeds the configured limit.");
        Require(definition.Fields.All(f => f is not null), "Field definitions cannot be null.");
        Require(definition.Fields.Select(f => f.Id).Distinct().Count() == definition.Fields.Count, "Duplicate field IDs.");
        Require(definition.Fields.Select(f => f.Name).Distinct(StringComparer.Ordinal).Count() == definition.Fields.Count, "Duplicate field names.");
        foreach (var field in definition.Fields)
        {
            Require(field.Id != Guid.Empty && Enum.IsDefined(field.Type), "Field identity or type is invalid.");
            Text(field.Name, 200, "Field name");
            Require(field.MaxLength is > 0 and <= 65536, "Field maximum length must be between 1 and 65536.");
            if (field.Type is ListFieldType.Choice or ListFieldType.MultipleChoice)
            {
                Require(field.Choices is { Count: > 0 and <= 256 }, "A choice field needs 1 to 256 choices.");
                Require(field.Choices!.All(c => c is not null), "Choices cannot be null.");
                Require(field.Choices!.Select(c => c.Id).Distinct(StringComparer.Ordinal).Count() == field.Choices.Count, "Duplicate choice IDs.");
                foreach (var choice in field.Choices!) { Text(choice.Id, 64, "Choice ID"); Text(choice.Label, 200, "Choice label"); }
            }
            else Require(field.Choices is null or { Count: 0 }, "Only choice fields may declare choices.");
            ValidateTypedConstraints(field);
            Require(!field.Unique || field.Type == ListFieldType.Text && field.MaxLength <= 256,
                "Only text fields with a maximum length of 256 or fewer can require unique values.");
            ValidateDefault(field);
            if (field.Type == ListFieldType.Reference)
                Require(field.ReferenceListId is not null && field.ReferenceListId != Guid.Empty && field.ReferenceDisplayFieldId != Guid.Empty, "A reference field needs a nonempty target list ID.");
            else Require(field.ReferenceListId is null && field.ReferenceDisplayFieldId is null, "Only reference fields may declare a target.");
            if (field.Display is { } display)
            {
                if (display.HelpText is not null) Text(display.HelpText, 2048, "Help text", allowEmpty: true, allowNewlines: true);
                Require(display.Order is >= -1000000 and <= 1000000, "Display order is out of bounds.");
                Require(display.Tags is null or { Count: <= 16 }, "Too many display tags.");
                if (display.Tags is { } tags)
                {
                    foreach (var tag in tags) Text(tag, 64, "Display tag");
                    Require(tags.Distinct(StringComparer.Ordinal).Count() == tags.Count, "Duplicate display tags.");
                }
            }
        }
    }

    public static void ValidateEvolution(ListDefinition previous, ListDefinition next, ListLimits limits)
    {
        ValidateDefinition(previous, limits);
        ValidateDefinition(next, limits);
        Require(previous.Id == next.Id && previous.WorkspaceId == next.WorkspaceId &&
            previous.TemplateId == next.TemplateId && previous.TemplateVersion == next.TemplateVersion &&
            previous.NumberPrefix == next.NumberPrefix, "List ownership and provenance cannot change.");
        Require(previous.SchemaVersion < long.MaxValue && next.SchemaVersion == previous.SchemaVersion + 1, "Schema versions must advance by one.");
        var fields = next.Fields.ToDictionary(f => f.Id);
        foreach (var old in previous.Fields)
        {
            Require(fields.TryGetValue(old.Id, out var current), "Published fields cannot be removed.");
            Require(current!.Protected == old.Protected, "Field provenance cannot change.");
            Require(current.Type == old.Type && current.Required == old.Required && current.MaxLength == old.MaxLength &&
                current.MaxSelections == old.MaxSelections && current.CurrencyCode == old.CurrencyCode &&
                current.Unique == old.Unique &&
                current.ReferenceListId == old.ReferenceListId && current.ReferenceDisplayFieldId == old.ReferenceDisplayFieldId &&
                ChoiceIds(old).SequenceEqual(ChoiceIds(current), StringComparer.Ordinal), "Published field constraints cannot change.");
            if (old.Protected) Require(SameField(old, current), "Protected template fields cannot change.");
        }
        var oldIds = previous.Fields.Select(f => f.Id).ToHashSet();
        Require(next.Fields.Where(f => !oldIds.Contains(f.Id)).All(f => !f.Required && !f.Protected), "New fields must be optional workspace extensions.");
    }

    private static void ValidateDefault(ListField field)
    {
        if (field.DefaultValue is null) return;
        Require(field.Type is not (ListFieldType.Reference or ListFieldType.Document or ListFieldType.Note or
            ListFieldType.Person or ListFieldType.Group), "This field type does not support a default.");
        if (field.Type is ListFieldType.Choice or ListFieldType.MultipleChoice)
            Require(field.Choices?.All(choice => choice is not null) != false, "Choices cannot be null.");
        ValidateValue(field, field.DefaultValue);
    }

    internal static ListField CopyWithCanonicalDefault(ListField field)
    {
        if (field.DefaultValue is not { } value) return field;
        ValidateDefault(field);
        // Keep decimal spelling within JSONB's scale, including equivalent zero inputs.
        var copy = IsStructured(field.Type) ? CanonicalStructuredValue(value)
            : IsDecimal(field.Type) ? JsonNode.Parse(((decimal)Scalar(field, value)!)
                .ToString("0.############", CultureInfo.InvariantCulture))
            : value.DeepClone();
        return field with { DefaultValue = copy };
    }

    internal static JsonObject PrepareCreateValues(ListDefinition definition, JsonObject values, ListLimits limits)
    {
        JsonObject? expanded = null;
        foreach (var field in definition.Fields)
        {
            if (field.DefaultValue is not { } value) continue;
            var key = field.Id.ToString("D");
            if (values.ContainsKey(key)) continue;
            expanded ??= (JsonObject)values.DeepClone();
            expanded.Add(key, value.DeepClone());
        }
        var prepared = expanded ?? values;
        ValidateValues(definition, prepared, limits);
        return prepared;
    }

    public static void ValidateValues(ListDefinition definition, JsonObject values, ListLimits limits)
    {
        ArgumentNullException.ThrowIfNull(values);
        using (var buffer = new CountingBuffer())
        using (var writer = new Utf8JsonWriter(buffer))
        {
            WriteValue(writer, values);
            writer.Flush();
            Budget(writer.BytesCommitted <= limits.MaxRecordBytes, "Record exceeds the configured byte limit.");
        }
        var fields = definition.Fields.ToDictionary(f => f.Id);
        foreach (var value in values)
        {
            Require(Guid.TryParseExact(value.Key, "D", out var id) && value.Key == id.ToString("D"), "Value keys must be canonical field UUIDs.");
            Require(fields.TryGetValue(id, out var field), "Unknown field ID.");
            ValidateValue(field!, value.Value);
        }
        foreach (var field in definition.Fields.Where(f => f.Required))
            Require(values.TryGetPropertyValue(field.Id.ToString("D"), out var value) && value is not null, "A required field is missing or null.");
    }

    public static JsonObject ApplyChanges(ListDefinition definition, JsonObject values, IReadOnlyList<FieldChange> changes, ListLimits limits)
    {
        ValidateChanges(definition, changes, limits);
        var result = (JsonObject)values.DeepClone();
        foreach (var change in changes)
        {
            var key = change.FieldId.ToString("D");
            if (change.Remove) result.Remove(key);
            else result[key] = change.Value?.DeepClone();
        }
        ValidateValues(definition, result, limits);
        return result;
    }

    public static void ValidateRecordBatch(ListRecordBatchRequest request, ListLimits limits)
    {
        Require(request.SchemaVersion > 0 && request.Operations is { Count: > 0 },
            "A positive schema version and at least one operation are required.");
        Budget(request.Operations.Count <= ListRecordBatchRequest.MaxOperations, "Too many record batch operations.");
        var records = new HashSet<Guid>();
        foreach (var operation in request.Operations)
        {
            Require(operation is not null && operation.RecordId != Guid.Empty && operation.ExpectedRevision > 0,
                "A record ID and positive expected revision are required for every operation.");
            Require(records.Add(operation.RecordId), "Each record ID may appear only once in a batch.");
            if (operation.Operation == ListRecordBatchOperationKind.Delete)
            {
                Require(operation.Changes is null, "A delete cannot contain changes.");
                continue;
            }
            Require(operation.Operation == ListRecordBatchOperationKind.Patch && operation.Changes is { Count: > 0 },
                "A patch must contain at least one change.");
            Budget(operation.Changes.Count <= limits.MaxFields, "Too many field changes.");

            using var buffer = new CountingBuffer();
            using var writer = new Utf8JsonWriter(buffer);
            var fields = new HashSet<Guid>();
            writer.WriteStartArray();
            foreach (var change in operation.Changes)
            {
                Require(change is not null && change.FieldId != Guid.Empty && fields.Add(change.FieldId),
                    "Each change must name a distinct field.");
                Require(!change.Remove || change.Value is null, "Removal cannot also contain a value.");
                if (change.Value is not null) WriteValue(writer, change.Value);
                Budget(writer.BytesCommitted + writer.BytesPending <= limits.MaxRecordBytes,
                    "Patch values exceed the configured byte limit.");
            }
            writer.WriteEndArray();
            Budget(writer.BytesCommitted + writer.BytesPending <= limits.MaxRecordBytes,
                "Patch values exceed the configured byte limit.");
        }
    }

    public static void ValidateQuery(ListDefinition definition, ListQuery query, ListLimits limits)
    {
        ArgumentNullException.ThrowIfNull(query);
        Budget(query.Limit > 0 && query.Limit <= limits.MaxPageSize, "Page size exceeds the configured bounds.");
        Budget((query.Filters?.Count ?? 0) <= limits.MaxFilters, "Filter count exceeds the configured limit.");
        Budget((query.SortFields?.Count ?? 0) <= limits.MaxSortFields, "Sort field count exceeds the configured limit.");
        Require(Enum.IsDefined(query.FilterMode), "Unknown filter mode.");
        var fields = definition.Fields.ToDictionary(f => f.Id);
        Require(query.AfterRecordId != Guid.Empty, "Page cursor must be a nonempty record ID.");
        if (query.SortFieldId is { } sort) ValidateSort(sort);
        if (query.SortFields is { } sorts)
        {
            Require(sorts.Count > 0 && query.SortFieldId is null && !query.Descending,
                "Use either SortFields or the single-sort options.");
            var seen = new HashSet<Guid>();
            foreach (var column in sorts)
            {
                ValidateSort(column.FieldId);
                Require(seen.Add(column.FieldId), "Duplicate sort field.");
            }
        }
        foreach (var filter in query.Filters ?? [])
            ValidateFilter(fields, filter);

        void ValidateSort(Guid id)
        {
            Require(fields.TryGetValue(id, out var field), "Unknown sort field.");
            Require(!IsStructured(field.Type), "This field type does not support sorting.");
        }
    }

    private static ListField ValidateFilter(IReadOnlyDictionary<Guid, ListField> fields, RecordFilter filter)
    {
        Require(filter is not null, "Filters cannot be null.");
        Require(fields.TryGetValue(filter.FieldId, out var field), "Unknown filter field.");
        Require(Enum.IsDefined(filter.Operator), "Unknown filter operator.");
        if (filter.Value is null)
            Require(filter.Operator is FilterOperator.Equal or FilterOperator.NotEqual, "Null only supports equality comparisons.");
        else
        {
            Require(!IsStructured(field.Type), "This field type only supports null comparisons.");
            ValidateValue(field with { Required = false, Unique = false }, filter.Value);
            if (filter.Operator is FilterOperator.Contains or FilterOperator.StartsWith)
            {
                Require(field.Type == ListFieldType.Text, "Text search requires a text field.");
                Budget(((string)Scalar(field, filter.Value)!).Length <= 4000, "Text search value exceeds the configured bounds.");
            }
            if (field.Type is ListFieldType.Boolean or ListFieldType.Choice or ListFieldType.Reference or
                ListFieldType.Url or ListFieldType.Person or ListFieldType.Group or ListFieldType.Document or ListFieldType.Note)
                Require(filter.Operator is FilterOperator.Equal or FilterOperator.NotEqual, "This field type only supports equality comparisons.");
        }
        return field;
    }

    internal static IReadOnlyList<ListSort> QuerySorts(ListQuery query) =>
        query.SortFields ?? (query.SortFieldId is { } field ? [new(field, query.Descending)] : []);

    /// <summary>Hashes ID, original schema version, sorted field keys, and canonical JSON values. Missing keys differ from null.</summary>
    public static string CreateDigest(CreateRecordRequest request)
    {
        Require(request.Id != Guid.Empty && request.SchemaVersion > 0 && request.Values is not null, "Invalid create identity or schema version.");
        var buffer = new ArrayBufferWriter<byte>();
        using (var writer = new Utf8JsonWriter(buffer))
        {
            writer.WriteStartObject();
            writer.WriteString("id", request.Id.ToString("D"));
            writer.WriteNumber("schemaVersion", request.SchemaVersion);
            writer.WritePropertyName("values");
            WriteCanonical(writer, request.Values!);
            writer.WriteEndObject();
        }
        Span<byte> digest = stackalloc byte[SHA256.HashSizeInBytes];
        SHA256.HashData(buffer.WrittenSpan, digest);
        return Convert.ToHexStringLower(digest);
    }

    internal static void ValidateChanges(ListDefinition definition, IReadOnlyList<FieldChange> changes, ListLimits limits)
    {
        Require(changes is not null, "Changes are required.");
        Budget(changes!.Count <= limits.MaxFields, "Too many field changes.");
        Require(changes.All(c => c is not null), "Changes cannot be null.");
        Require(changes.Select(c => c.FieldId).Distinct().Count() == changes.Count, "Duplicate changed field IDs.");
        var fields = definition.Fields.ToDictionary(f => f.Id);
        foreach (var change in changes)
        {
            Require(fields.TryGetValue(change.FieldId, out var field), "Unknown changed field.");
            Require(!change.Remove || change.Value is null, "Removal cannot also contain a value.");
            if (change.Remove) Require(!field!.Required, "Required fields cannot be removed.");
            else ValidateValue(field!, change.Value);
        }
    }

    internal static object? Scalar(ListField field, JsonNode? value)
    {
        if (value is null) return null;
        if (value is JsonValue scalar)
        {
            // A custom JsonValue can hold the same CLR type and use a converter that writes
            // a different JSON value. Use direct CLR getters for built-in primitives only.
            var valueType = scalar.GetType();
            if (valueType == StringValueType &&
                !IsInteger(field.Type) && !IsDecimal(field.Type) && field.Type != ListFieldType.Boolean)
            {
                var text = scalar.GetValue<string>();
                if (IsWellFormedText(text)) return text;
            }
            if (valueType == BooleanValueType && field.Type == ListFieldType.Boolean)
                return scalar.GetValue<bool>();
            if (IsInteger(field.Type))
            {
                if (valueType == Int32ValueType) return (long)scalar.GetValue<int>();
                if (valueType == Int64ValueType) return scalar.GetValue<long>();
            }
            if (IsDecimal(field.Type))
            {
                if (valueType == Int32ValueType) return (decimal)scalar.GetValue<int>();
                if (valueType == Int64ValueType) return (decimal)scalar.GetValue<long>();
                if (valueType == DecimalValueType) return scalar.GetValue<decimal>();
            }
            if (IsInteger(field.Type) || IsDecimal(field.Type))
            {
                Span<byte> token = stackalloc byte[32];
                if (TryFormatNativeNumber(scalar, token, out var length))
                {
                    var reader = ReadNumber(token[..length]);
                    return IsInteger(field.Type) ? (object)reader.GetInt64() : reader.GetDecimal();
                }
            }
        }

        var json = SerializedElement(value);
        return field.Type switch
        {
            ListFieldType.Integer or ListFieldType.Duration => json.GetInt64(),
            ListFieldType.Decimal or ListFieldType.Money or ListFieldType.Percentage => json.GetDecimal(),
            ListFieldType.Boolean => json.GetBoolean(),
            _ => json.GetString()
        };
    }

    private static bool TryFormatNativeNumber(JsonValue value, Span<byte> token, out int length)
    {
        length = 0;
        if (!NumericValueTypes.Contains(value.GetType())) return false;
        // Use the writer's number formats. In particular, a floating-point cast
        // can lose digits, and a whole decimal can serialize with a fractional scale.
        return value.GetValue<object>() switch
        {
            byte number => Utf8Formatter.TryFormat(number, token, out length),
            sbyte number => Utf8Formatter.TryFormat(number, token, out length),
            short number => Utf8Formatter.TryFormat(number, token, out length),
            ushort number => Utf8Formatter.TryFormat(number, token, out length),
            int number => Utf8Formatter.TryFormat(number, token, out length),
            uint number => Utf8Formatter.TryFormat(number, token, out length),
            long number => Utf8Formatter.TryFormat(number, token, out length),
            ulong number => Utf8Formatter.TryFormat(number, token, out length),
            decimal number => Utf8Formatter.TryFormat(number, token, out length),
            float number when float.IsFinite(number) => Utf8Formatter.TryFormat(number, token, out length),
            double number when double.IsFinite(number) => Utf8Formatter.TryFormat(number, token, out length),
            _ => false
        };
    }

    private static Utf8JsonReader ReadNumber(ReadOnlySpan<byte> token)
    {
        var reader = new Utf8JsonReader(token);
        reader.Read();
        return reader;
    }

    private static JsonElement SerializedElement(JsonNode value)
    {
        if (value is JsonValue scalar && scalar.TryGetValue<JsonElement>(out var element))
            return element;

        // Keep the node's serializer settings, including any converter supplied at creation.
        var buffer = new ArrayBufferWriter<byte>();
        using (var writer = new Utf8JsonWriter(buffer))
            WriteValue(writer, value);
        return JsonElement.Parse(buffer.WrittenSpan);
    }

    private static void WriteValue(Utf8JsonWriter writer, JsonNode value)
    {
        try { value.WriteTo(writer); }
        catch (InvalidOperationException) { throw new ListException(ListFailure.Validation, "Invalid JSON record value."); }
        catch (ArgumentException) { throw new ListException(ListFailure.Validation, "Invalid JSON record value."); }
    }

    internal static void Require([DoesNotReturnIf(false)] bool condition, string message)
    {
        if (!condition) throw new ListException(ListFailure.Validation, message);
    }
    internal static void Budget([DoesNotReturnIf(false)] bool condition, string message)
    {
        if (!condition) throw new ListException(ListFailure.Limit, message);
    }
    internal static void Text(string? value, int maximum, string label, bool allowEmpty = false, bool allowNewlines = false)
    {
        Require(value is not null && (allowEmpty || !string.IsNullOrWhiteSpace(value)) && value.Length <= maximum &&
            IsWellFormedText(value) && !value.Any(c => char.IsControl(c) && !(allowNewlines && c is '\r' or '\n' or '\t')), $"{label} is invalid or too long.");
    }

    /// <summary>PostgreSQL text/JSONB cannot represent NUL; unpaired UTF-16 surrogates cannot round-trip through JSON.</summary>
    public static bool IsWellFormedText(string value)
    {
        for (var i = 0; i < value.Length; i++)
        {
            if (value[i] == '\0' || char.IsLowSurrogate(value[i])) return false;
            if (char.IsHighSurrogate(value[i]))
            {
                if (++i >= value.Length || !char.IsLowSurrogate(value[i])) return false;
            }
        }
        return true;
    }

    private static IEnumerable<string> ChoiceIds(ListField field) => (field.Choices ?? []).Select(c => c.Id).Order(StringComparer.Ordinal);
    private static bool SameField(ListField left, ListField right) =>
        JsonNode.DeepEquals(left.DefaultValue, right.DefaultValue) &&
        JsonSerializer.Serialize(left with { DefaultValue = null }) == JsonSerializer.Serialize(right with { DefaultValue = null });

    /// <summary>Validates an individual typed field value, including its nullability.</summary>
    public static void ValidateValue(ListField field, JsonNode? value)
    {
        ArgumentNullException.ThrowIfNull(field);
        if (value is null) { Require(!field.Required, "A required field cannot be null."); return; }
        if (IsStructured(field.Type))
            Require(value is JsonArray or JsonObject, "A multiple choice or location value must be structured JSON.");
        string? text = null;
        try
        {
            if (value is JsonValue scalar && scalar.TryGetValue<string>(out var originalText))
            {
                Require(IsWellFormedText(originalText), "Text contains a character that cannot be stored losslessly.");
                if (scalar.GetType() == StringValueType || scalar.TryGetValue<JsonElement>(out _))
                    text = originalText;
            }
        }
        catch (InvalidOperationException) { throw new ListException(ListFailure.Validation, "Text encoding is invalid."); }
        catch (ArgumentException) { throw new ListException(ListFailure.Validation, "Text encoding is invalid."); }
        if (field.Type == ListFieldType.Boolean && value.GetType() == BooleanValueType) return;
        if (field.Type is ListFieldType.Integer or ListFieldType.Decimal && value is JsonValue number)
        {
            Span<byte> token = stackalloc byte[32];
            if (TryFormatNativeNumber(number, token, out var length))
            {
                var span = token[..length];
                Require(field.Type == ListFieldType.Integer ? ReadNumber(span).TryGetInt64(out _) : ValidDecimal(Encoding.UTF8.GetString(span)),
                    "Field value does not match its declared type or bounds.");
                return;
            }
        }
        var json = text is null ? ValueElement(value) : default;
        if (json.ValueKind == JsonValueKind.String) text = ReadText(json);
        var valid = field.Type switch
        {
            ListFieldType.Text => text is not null && text.Length <= field.MaxLength && IsWellFormedText(text) &&
                (!field.Unique || !string.IsNullOrWhiteSpace(text) && !text.Any(c => char.IsControl(c) || c is '\u2028' or '\u2029')),
            ListFieldType.Boolean => json.ValueKind is JsonValueKind.True or JsonValueKind.False,
            ListFieldType.Integer => json.ValueKind == JsonValueKind.Number && json.TryGetInt64(out _),
            ListFieldType.Decimal => json.ValueKind == JsonValueKind.Number && ValidDecimal(json.GetRawText()),
            ListFieldType.Date => text is not null && DateOnly.TryParseExact(text, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out _),
            ListFieldType.Timestamp => text is not null && DateTimeOffset.TryParseExact(text, ["yyyy-MM-dd'T'HH:mm:ss'Z'", "yyyy-MM-dd'T'HH:mm:ss.FFFFFFF'Z'"], CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out var timestamp) && text == timestamp.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss.FFFFFFF'Z'", CultureInfo.InvariantCulture),
            ListFieldType.Choice => text is not null && field.Choices?.Any(c => c.Id == text) == true,
            ListFieldType.Reference or ListFieldType.Document or ListFieldType.Note => TryCanonicalResourceId(text, out _),
            _ => ValidTypedValue(field, json, text)
        };
        Require(valid, "Field value does not match its declared type or bounds.");
    }

    private static bool ValidDecimal(string value)
    {
        if (!decimal.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number)) return false;
        // Parsing can round excess digits. Compare the input coefficient and exponent to the exact decimal result.
        var canonical = number.ToString("G29", CultureInfo.InvariantCulture);
        var parts = value.ToLowerInvariant().Split('e');
        if (parts.Length > 2 || (parts.Length == 2 && !int.TryParse(parts[1], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out _))) return false;
        var exponent = parts.Length == 2 ? int.Parse(parts[1], CultureInfo.InvariantCulture) : 0;
        var coefficient = parts[0].TrimStart('-');
        var fraction = coefficient.Contains('.') ? coefficient.Length - coefficient.IndexOf('.') - 1 : 0;
        var digits = coefficient.Replace(".", "").TrimStart('0');
        // Zero has no significant fractional scale. Keep syntactic/exponent parsing and decimal
        // range checks above, but accept equivalent zero spellings regardless of trailing zeros.
        if (digits.Length == 0) return true;
        var trailingZeros = digits.Length - digits.TrimEnd('0').Length;
        var effectiveScale = (long)fraction - exponent - trailingZeros;
        var precision = digits.Length - trailingZeros + Math.Max(0L, -effectiveScale);
        return precision <= DecimalPrecision && effectiveScale <= DecimalScale && canonical.Length > 0;
    }

    private static void WriteCanonical(Utf8JsonWriter writer, JsonObject values)
    {
        writer.WriteStartObject();
        foreach (var property in values.OrderBy(p => p.Key, StringComparer.Ordinal))
        {
            Require(Guid.TryParseExact(property.Key, "D", out var id) && property.Key == id.ToString("D"), "Value keys must be canonical field UUIDs.");
            writer.WritePropertyName(property.Key);
            if (property.Value is null) { writer.WriteNullValue(); continue; }
            if (property.Value.GetType() == StringValueType) { writer.WriteStringValue(property.Value.GetValue<string>()); continue; }
            if (property.Value.GetType() == BooleanValueType) { writer.WriteBooleanValue(property.Value.GetValue<bool>()); continue; }
            var value = ValueElement(property.Value);
            switch (value.ValueKind)
            {
                case JsonValueKind.String: writer.WriteStringValue(value.GetString()); break;
                case JsonValueKind.True: writer.WriteBooleanValue(true); break;
                case JsonValueKind.False: writer.WriteBooleanValue(false); break;
                case JsonValueKind.Number:
                    Require(value.TryGetInt64(out _) || ValidDecimal(value.GetRawText()), "Invalid numeric digest value.");
                    Require(value.TryGetDecimal(out var number), "Invalid numeric digest value.");
                    writer.WriteRawValue(number.ToString("G29", CultureInfo.InvariantCulture)); break;
                case JsonValueKind.Array:
                case JsonValueKind.Object:
                    CanonicalStructuredValue(value).WriteTo(writer);
                    break;
                default: throw new ListException(ListFailure.Validation, "Invalid record value.");
            }
        }
        writer.WriteEndObject();
    }

    private sealed class CountingBuffer : IBufferWriter<byte>, IDisposable
    {
        private byte[] _buffer = [];

        // Utf8JsonWriter keeps the committed byte count. Reuse scratch space after each commit.
        public void Advance(int count) { }

        public Memory<byte> GetMemory(int sizeHint = 0)
        {
            sizeHint = Math.Max(1, sizeHint);
            if (_buffer.Length < sizeHint)
            {
                var previous = _buffer;
                _buffer = ArrayPool<byte>.Shared.Rent(sizeHint);
                if (previous.Length > 0) ArrayPool<byte>.Shared.Return(previous, clearArray: true);
            }
            return _buffer;
        }

        public Span<byte> GetSpan(int sizeHint = 0) => GetMemory(sizeHint).Span;

        public void Dispose()
        {
            if (_buffer.Length > 0) ArrayPool<byte>.Shared.Return(_buffer, clearArray: true);
        }
    }
}
