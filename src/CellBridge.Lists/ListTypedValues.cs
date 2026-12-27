using System.Globalization;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace CellBridge.Lists;

public static partial class ListValidation
{
    private const int MaxChoiceSelections = 64;
    private const int MaxUrlLength = 2048;
    private const int MaxPrincipalIdLength = 256;
    private const long MaxDurationSeconds = long.MaxValue / TimeSpan.TicksPerSecond;

    internal static bool IsInteger(ListFieldType type) => type is ListFieldType.Integer or ListFieldType.Duration;
    internal static bool IsDecimal(ListFieldType type) => type is ListFieldType.Decimal or ListFieldType.Money or ListFieldType.Percentage;
    internal static bool IsStructured(ListFieldType type) => type is ListFieldType.MultipleChoice or ListFieldType.Location;
    internal static bool IsResourceLink(ListFieldType type) => type is ListFieldType.Document or ListFieldType.Note;
    internal static bool IsOrdinalText(ListFieldType type) => type is ListFieldType.Text or ListFieldType.Choice or
        ListFieldType.Url or ListFieldType.Person or ListFieldType.Group;

    private static void ValidateTypedConstraints(ListField field)
    {
        if (IsResourceLink(field.Type))
            Require(!field.Required, "Document and note fields must be optional.");

        if (field.MaxSelections is { } count)
            Require(field.Type == ListFieldType.MultipleChoice && count >= 1 && count <= Math.Min(MaxChoiceSelections, field.Choices!.Count),
                "Only a multiple choice field may declare a selection limit, within its declared choice count and the maximum of 64.");

        if (field.Type == ListFieldType.Money)
            Require(field.CurrencyCode is { Length: 3 } code && code.All(c => c is >= 'A' and <= 'Z'),
                "Money fields need an uppercase three-letter currency code.");
        else
            Require(field.CurrencyCode is null, "Only money fields may declare a currency code.");
    }

    internal static bool TryCanonicalResourceId(string? text, out Guid id) =>
        Guid.TryParseExact(text, "D", out id) && id != Guid.Empty && text == id.ToString("D");

    private static bool ValidTypedValue(ListField field, JsonElement json, string? text) => field.Type switch
    {
        ListFieldType.MultipleChoice => TryChoiceIds(json, out var ids) &&
            ids.Count <= (field.MaxSelections ?? MaxChoiceSelections) &&
            field.Choices is { } choices && ids.IsSubsetOf(choices.Select(choice => choice.Id)),
        ListFieldType.Url => text is not null && ValidUrl(text, field.MaxLength),
        ListFieldType.Money => json.ValueKind == JsonValueKind.Number && ValidDecimal(json.GetRawText()),
        ListFieldType.Percentage => TryBoundedDecimal(json, 0m, 100m, out _),
        ListFieldType.Duration => json.ValueKind == JsonValueKind.Number && json.TryGetInt64(out var seconds) &&
            seconds is >= 0 and <= MaxDurationSeconds,
        ListFieldType.Location => TryCoordinates(json, out _, out _),
        ListFieldType.Person or ListFieldType.Group => text is not null && ValidPrincipalId(text, field.MaxLength),
        _ => false
    };

    private static bool ValidUrl(string text, int maxLength) =>
        text.Length <= Math.Min(MaxUrlLength, maxLength) && IsWellFormedText(text) &&
        !text.Any(c => char.IsControl(c) || char.IsWhiteSpace(c)) &&
        Uri.TryCreate(text, UriKind.Absolute, out var uri) && uri.IsWellFormedOriginalString() &&
        uri.Scheme is "http" or "https" && uri.Host.Length > 0 && uri.UserInfo.Length == 0;

    private static bool ValidPrincipalId(string text, int maxLength) =>
        text.Length is > 0 and <= MaxPrincipalIdLength && text.Length <= maxLength &&
        !char.IsWhiteSpace(text[0]) && !char.IsWhiteSpace(text[^1]) &&
        IsWellFormedText(text) && !text.Any(char.IsControl);

    // The JSON writer can preserve an escaped invalid surrogate in a parsed node,
    // but GetString then rejects it. Treat it as invalid input to typed values.
    private static string? ReadText(JsonElement value)
    {
        try { return value.GetString(); }
        catch (InvalidOperationException) { return null; }
        catch (ArgumentException) { return null; }
    }

    private static JsonElement ValueElement(JsonNode value)
    {
        // The writer substitutes a replacement character for malformed native
        // strings. Check choice IDs before serialization can change their identity.
        if (value is JsonArray array)
        {
            Require(array.Count <= MaxChoiceSelections, "Too many choice selections.");
            foreach (var item in array)
                if (item is JsonValue scalar && scalar.GetType() == StringValueType)
                    Require(IsWellFormedText(scalar.GetValue<string>()), "Invalid choice ID.");
        }
        return SerializedElement(value);
    }

    private static bool TryChoiceIds(JsonElement json, out HashSet<string> ids)
    {
        ids = new HashSet<string>(StringComparer.Ordinal);
        if (json.ValueKind != JsonValueKind.Array || json.GetArrayLength() > MaxChoiceSelections) return false;
        foreach (var item in json.EnumerateArray())
            if (item.ValueKind != JsonValueKind.String || ReadText(item) is not { Length: > 0 and <= 64 } id ||
                !IsWellFormedText(id) || string.IsNullOrWhiteSpace(id) || id.Any(char.IsControl) || !ids.Add(id))
                return false;
        return true;
    }

    private static bool TryCoordinates(JsonElement json, out decimal latitude, out decimal longitude)
    {
        latitude = longitude = default;
        if (json.ValueKind != JsonValueKind.Object) return false;
        var properties = json.EnumerateObject();
        if (!properties.MoveNext()) return false;
        var first = properties.Current;
        if (!properties.MoveNext()) return false;
        var second = properties.Current;
        if (properties.MoveNext()) return false;
        if (first.NameEquals("longitude")) (first, second) = (second, first);
        return first.NameEquals("latitude") && second.NameEquals("longitude") &&
            TryBoundedDecimal(first.Value, -90m, 90m, out latitude) &&
            TryBoundedDecimal(second.Value, -180m, 180m, out longitude);
    }

    private static bool TryBoundedDecimal(JsonElement json, decimal min, decimal max, out decimal number)
    {
        number = default;
        return json.ValueKind == JsonValueKind.Number && ValidDecimal(json.GetRawText()) &&
            json.TryGetDecimal(out number) && number >= min && number <= max;
    }

    private static JsonNode CanonicalStructuredValue(JsonElement json)
    {
        if (TryChoiceIds(json, out var ids))
            return new JsonArray(ids.Order(StringComparer.Ordinal).Select(id => (JsonNode?)JsonValue.Create(id)).ToArray());
        Require(TryCoordinates(json, out var latitude, out var longitude), "Invalid multiple choice or location value.");
        return new JsonObject
        {
            ["latitude"] = JsonNode.Parse(latitude.ToString("G29", CultureInfo.InvariantCulture)),
            ["longitude"] = JsonNode.Parse(longitude.ToString("G29", CultureInfo.InvariantCulture))
        };
    }

    internal static JsonNode? CanonicalStructuredValue(JsonNode? node)
    {
        if (node is null) return null;
        var json = ValueElement(node);
        return json.ValueKind is JsonValueKind.Array or JsonValueKind.Object ? CanonicalStructuredValue(json) : null;
    }
}
