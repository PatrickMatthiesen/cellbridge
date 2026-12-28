using System.Text.Json;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.AspNetCore;

internal sealed class OcsBlobOptions
{
    // Match the exact filter Excel sends without evaluating a caller-supplied regular expression.
    private const string ExcelFilter = @"^(?!(\[Content_Types\]\.xml|docMetadata/LabelInfo\.xml|docProps/app\.xml|xl/workbook\.xml|xl/workbook\.bin|.*\.rels)$)";
    internal HashSet<string> Known { get; } = new(StringComparer.Ordinal);
    private bool noBlobs;
    private long? minimum;
    private bool onlyOnHost;
    private bool filterKeys;

    internal static OcsBlobOptions Parse(JsonElement json, bool update = false)
    {
        var result = new OcsBlobOptions();
        if (!json.TryGetProperty("BlobOptions", out var value)) return result;
        if (update)
        {
            if (OcsControl.Optional(json, "BlobOptions") is not { } item) return result;
            value = item;
        }
        if (value.ValueKind != JsonValueKind.Object) throw new InvalidDataException("Invalid OCS blob options.");
        foreach (var field in value.EnumerateObject())
        {
            switch (field.Name)
            {
                case "AlreadyKnownBlobs":
                    AddIds(result.Known, field.Value);
                    break;
                case "NoBlobsInResponse":
                    result.noBlobs = OcsControl.Boolean(field.Value);
                    break;
                case "ExclusionFilter":
                    if (OcsControl.Optional(value, field.Name) is { } filter) result.ReadFilter(filter);
                    break;
                default: throw new OcsUnsupportedException();
            }
        }
        return result;
    }

    private void ReadFilter(JsonElement filter)
    {
        if (filter.ValueKind != JsonValueKind.Object) throw new InvalidDataException("Invalid OCS blob filter.");
        foreach (var property in filter.EnumerateObject())
        {
            if (property.Name is not ("MinimumBlobSize" or "OnlyBlobsKnownToBeOnHost" or "KeyRegex"))
                throw new OcsUnsupportedException();
            if (OcsControl.Optional(filter, property.Name) is not { } field) continue;
            switch (property.Name)
            {
                case "MinimumBlobSize": minimum = OcsControl.Number(field); break;
                case "OnlyBlobsKnownToBeOnHost": onlyOnHost = OcsControl.Boolean(field); break;
                case "KeyRegex":
                    if (field.ValueKind != JsonValueKind.String) throw new InvalidDataException("Invalid OCS blob key filter.");
                    if (!field.ValueEquals(ExcelFilter)) throw new OcsUnsupportedException();
                    filterKeys = true;
                    break;
            }
        }
        minimum ??= 0;
    }

    internal bool Include(string key, OcsValue value)
    {
        if (noBlobs || Known.Contains(value.BlobReference)) return false;
        bool host = key.StartsWith("main/", StringComparison.Ordinal);
        if (minimum is null || value.BlobSize < minimum || onlyOnHost && !host) return true;
        var path = key.AsSpan(host ? 5 : 4);
        return filterKeys && (path is "[Content_Types].xml" or "docMetadata/LabelInfo.xml" or "docProps/app.xml" or
            "xl/workbook.xml" or "xl/workbook.bin" || path.EndsWith(".rels", StringComparison.Ordinal));
    }

    internal static void AddIds(HashSet<string> target, JsonElement ids)
    {
        if (ids.ValueKind != JsonValueKind.Array || ids.GetArrayLength() > 4096)
            throw new InvalidDataException("Invalid OCS blob list.");
        foreach (var id in ids.EnumerateArray())
        {
            if (id.ValueKind != JsonValueKind.String || id.GetString() is not { Length: 24 } value ||
                !target.Add(value)) throw new InvalidDataException("Invalid or duplicate OCS blob ID.");
            OcsFrameCodec.ValidateBlobReference(value);
        }
    }
}
