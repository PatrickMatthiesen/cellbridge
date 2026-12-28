using System.Text.Json;
using System.Text.Json.Nodes;

namespace CellBridge.Lists.SqlServer;

internal static class SqlServerListJson
{
    private static readonly JsonSerializerOptions Options = new(JsonSerializerDefaults.Web);
    internal static string Serialize<T>(T value) => JsonSerializer.Serialize(value, Options);
    internal static T Deserialize<T>(string json) => JsonSerializer.Deserialize<T>(json, Options)
        ?? throw new ListException(ListFailure.Unavailable, "Stored list data is invalid.");
    internal static JsonObject Object(string json) => JsonNode.Parse(json)?.AsObject()
        ?? throw new ListException(ListFailure.Unavailable, "Stored record data is invalid.");
    internal static string RecordValues(JsonObject values)
    {
        JsonObject? normalized = null;
        foreach (var (key, value) in values)
        {
            if (value is not (JsonArray or JsonObject)) continue;
            normalized ??= (JsonObject)values.DeepClone();
            normalized[key] = ListValidation.CanonicalStructuredValue(value);
        }
        return (normalized ?? values).ToJsonString();
    }

    internal static JsonObject NormalizeOwnedRecordValues(JsonObject values) => Object(RecordValues(values));
    internal static ListQuery NormalizeQuery(ListQuery query) => query;
    internal static RecordFilter NormalizeFilter(RecordFilter filter) => filter;
}
