using System.Security.Cryptography;
using System.Text.Json;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.AspNetCore;

internal sealed record OcsRevision(long SequenceNumber, string OCSSessionId, int RevisionStreamType = 0);
internal sealed record OcsKnownState(string VersionToken, OcsRevision OCSRevisionId, OcsRevision[] LastHostFullSaveRevisionId);
internal sealed record OcsChange(string Key, OcsValue? Value, OcsZipAttributes Attributes);
internal sealed record OcsClock(Guid Client, Guid Prefix, long Value);

internal sealed record OcsUpdate(string RequestId, OcsRevision Base, OcsChange[] Changes, OcsClock? Clock,
    bool ReturnContent, string Fingerprint)
{
    internal static OcsUpdate Parse(OcsPipeCodec.ControlDocument control)
    {
        var json = control.RootElement;
        foreach (var field in json.EnumerateObject())
        {
            switch (field.Name)
            {
                case "BaseFormat" or "UpdateFormat" or "RequestedFormat":
                    OcsControl.Format(field.Value);
                    break;
                case "GetNewRevisionContent" or "ShouldSyncSoon":
                    OcsControl.Boolean(field.Value);
                    break;
                case "RevisionStreamType":
                    if (OcsControl.Number(field.Value) != 0) throw new OcsUnsupportedException();
                    break;
                case "RequestId" or "BaseRevisionId" or "UpdateDictionary" or "UpdateDictionaryFormat" or
                    "ClockData" or "BlobOptions":
                    break;
                case "ClientRequestMetadata":
                    OcsControl.ValidateRequestMetadata(json);
                    break;
                default: throw new OcsUnsupportedException();
            }
        }
        var requestId = OcsControl.String(json, "RequestId", 128);
        var revision = OcsControl.ReadBase(json) ?? throw new InvalidDataException("A base revision is required.");
        var updates = OcsControl.Required(json, "UpdateDictionary", JsonValueKind.Object);
        var items = OcsControl.Required(updates, "Items", JsonValueKind.Array);
        if (updates.GetPropertyCount() != 1 || items.GetArrayLength() > OcsBlobBudget.MaxBlobCount)
            throw new InvalidDataException("Invalid update dictionary.");
        if (OcsControl.Number(OcsControl.Required(json, "UpdateDictionaryFormat", JsonValueKind.Number)) != 1)
            throw new OcsUnsupportedException();

        var changes = new OcsChange[items.GetArrayLength()];
        var keys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        int i = 0;
        foreach (var item in items.EnumerateArray())
        {
            var key = OcsControl.String(item, "Key", 517);
            // Excel omits the optional Value altogether to delete a ZIP member.
            bool hasValue = item.TryGetProperty("Value", out _);
            if (item.GetPropertyCount() != (hasValue ? 2 : 1) || !keys.Add(key))
                throw new InvalidDataException("Invalid or duplicate OCS item.");
            if (!key.StartsWith("main/", StringComparison.Ordinal) && !key.StartsWith("alt/", StringComparison.Ordinal))
                throw new OcsUnsupportedException();
            if (!hasValue)
            {
                changes[i++] = new(key, null, default);
                continue;
            }

            var value = OcsControl.Optional(item, "Value") ??
                throw new InvalidDataException("An OCS item value must contain one blob.");
            var id = OcsControl.String(value, "BlobReference", 24);
            OcsFrameCodec.ValidateBlobReference(id);
            var size = OcsControl.Number(OcsControl.Required(value, "BlobSize", JsonValueKind.Number));
            var encoded = OcsControl.String(value, "Attributes", 24);
            var attributes = OcsZipAttributes.Decode(encoded);
            if (value.GetPropertyCount() != 3 || size != attributes.CompressedBytes)
                throw new InvalidDataException("Invalid OCS ZIP member length.");
            changes[i++] = new(key, new(id, size, encoded), attributes);
        }
        OcsClock? clock = null;
        if (OcsControl.Optional(json, "ClockData") is { } data)
        {
            var client = OcsControl.GuidValue(OcsControl.Required(data, "ClientId", JsonValueKind.String));
            var prefix = OcsControl.GuidValue(OcsControl.Required(data, "ClockPrefix", JsonValueKind.String));
            if (client == Guid.Empty || prefix == Guid.Empty || data.GetPropertyCount() != 3)
                throw new InvalidDataException("Invalid Excel client clock.");
            var counter = OcsControl.Number(OcsControl.Required(data, "ClockValue", JsonValueKind.Number));
            clock = new(client, prefix, counter);
        }
        bool content = json.TryGetProperty("GetNewRevisionContent", out var requested) && requested.GetBoolean();
        return new(requestId, revision, changes, clock, content,
            Convert.ToHexString(SHA256.HashData(control.Utf8Bytes)));
    }
}

internal sealed class OcsUnsupportedException : Exception;

internal static class OcsControl
{
    internal static JsonElement Required(JsonElement parent, string name, JsonValueKind kind) =>
        parent.ValueKind == JsonValueKind.Object && parent.TryGetProperty(name, out var value) && value.ValueKind == kind
            ? value : throw new InvalidDataException("Missing or invalid OCS property.");

    internal static JsonElement? Optional(JsonElement parent, string name)
    {
        if (parent.ValueKind != JsonValueKind.Object)
            throw new InvalidDataException("Expected an OCS object.");
        return parent.TryGetProperty(name, out var value) ? UnwrapOptional(value) : null;
    }

    private static JsonElement? UnwrapOptional(JsonElement value)
    {
        if (value.ValueKind != JsonValueKind.Array || value.GetArrayLength() > 1)
            throw new InvalidDataException("Expected zero or one optional OCS value.");
        return value.GetArrayLength() == 0 ? null : value[0];
    }

    private static JsonElement? OptionalScalar(JsonElement parent, string name) =>
        parent.TryGetProperty(name, out var value)
            ? value.ValueKind == JsonValueKind.Array ? UnwrapOptional(value) : value
            : null;

    internal static Guid GuidValue(JsonElement value) =>
        value.ValueKind == JsonValueKind.String && value.GetString() is { Length: <= 40 } text &&
        !text.Any(char.IsControl) && Guid.TryParse(text, out var id)
            ? id : throw new InvalidDataException("Invalid OCS identifier.");

    internal static Guid? OptionalGuid(JsonElement parent, string name) =>
        OptionalScalar(parent, name) is { } value ? GuidValue(value) : null;

    internal static void ValidateJoinMetadata(JsonElement json)
    {
        if (Optional(json, "ClientJoinRequestMetadata") is not { } metadata) return;
        ValidateMetadataObject(metadata);
        _ = OptionalGuid(metadata, "OfficeClientId");
    }

    internal static void ValidateRequestMetadata(JsonElement json)
    {
        if (Optional(json, "ClientRequestMetadata") is not { } metadata) return;
        ValidateMetadataObject(metadata);
        _ = OptionalGuid(metadata, "OfficeSessionId");
        if (OptionalScalar(metadata, "OfficeDocSessionId") is { } documentSession)
            Number(documentSession);
    }

    private static void ValidateMetadataObject(JsonElement metadata)
    {
        // Validate the fields we recognize. Other client metadata is advisory.
        if (metadata.ValueKind != JsonValueKind.Object)
            throw new InvalidDataException("Invalid OCS client metadata.");
    }

    internal static string String(JsonElement parent, string name, int maximum)
    {
        var value = Required(parent, name, JsonValueKind.String).GetString()!;
        return value.Length > 0 && value.Length <= maximum && !value.Any(char.IsControl)
            ? value : throw new InvalidDataException("Invalid OCS string.");
    }

    internal static long Number(JsonElement value) =>
        value.ValueKind == JsonValueKind.Number && value.TryGetInt64(out long n) && n >= 0
            ? n : throw new InvalidDataException("Invalid OCS number.");

    internal static bool Boolean(JsonElement value) =>
        value.ValueKind is JsonValueKind.True or JsonValueKind.False
            ? value.GetBoolean() : throw new InvalidDataException("Invalid OCS boolean.");

    internal static void Format(JsonElement value)
    {
        if (value.ValueKind != JsonValueKind.String || value.GetString()!.Length == 0)
            throw new InvalidDataException("Invalid OCS format.");
        if (!value.ValueEquals("revStream")) throw new OcsUnsupportedException();
    }

    internal static OcsRevision? ReadBase(JsonElement json)
    {
        if (Optional(json, "BaseRevisionId") is not { } revision) return null;
        return ReadRevision(revision);
    }

    internal static OcsRevision ReadRevision(JsonElement revision)
    {
        var id = String(revision, "OCSSessionId", 128);
        long number = Number(Required(revision, "SequenceNumber", JsonValueKind.Number));
        if (revision.GetPropertyCount() != 3)
            throw new InvalidDataException("Invalid OCS revision.");
        if (Number(Required(revision, "RevisionStreamType", JsonValueKind.Number)) != 0)
            throw new OcsUnsupportedException();
        return new(number, id);
    }
}
