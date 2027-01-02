using System.Diagnostics.CodeAnalysis;
using System.Text;
using System.Text.Json;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

internal readonly record struct OfficeRealTimeNotificationValidation(DocumentAccess RequiredAccess, bool Relay);

internal static class OfficeRealTimePayloadValidator
{
    private static readonly HashSet<string> ChannelOneAllowedFields = new(StringComparer.Ordinal)
    {
        "HQ", "Id", "NT", "WEB"
    };

    private static readonly HashSet<string> ChangeTokenFields = new(StringComparer.Ordinal)
    {
        "ChangeToken", "ClientId", "CorrelationId", "EventCommitTimestampUtc", "EventReason",
        "EventRequestId", "EventSourceApp", "IsVerificationEvent", "PartIds", "Properties",
        "Source", "SubscriptionId", "SyncToken"
    };

    internal static bool IsValidPresencePayload(string? payload, Guid clientId, int maxPayloadBytes)
    {
        if (!TryParsePayload(payload, maxPayloadBytes, out var document)) return false;
        using (document)
        {
            // Native presence may omit sender fields. The authenticated connection owns the presence key.
            var root = document.RootElement;
            return IdentityMatches(root, "A", clientId) &&
                IdentityMatches(root, "clientId", clientId) &&
                IdentityMatches(root, "Cid", clientId, allowEmpty: true);
        }
    }

    internal static bool TryValidateUpdateNotification(int channel, string? payload, Guid clientId,
        bool collaborationEnabled, int maxPayloadBytes, out OfficeRealTimeNotificationValidation result)
    {
        result = default;
        if (channel is not (1 or 2 or 3 or 4 or 8 or 14 or 18)) return false;

        // Native Office also sends a channel-1 signal with no JSON body. The stores relay the original string.
        bool emptySignal = channel == 1 && payload == string.Empty;
        if (!TryParsePayload(emptySignal ? "{}" : payload, maxPayloadBytes, out var document)) return false;
        using (document)
        {
            var root = document.RootElement;
            switch (channel)
            {
                case 2:
                    // The native iPhone sends an empty channel-2 lifecycle message.
                    if (root.EnumerateObject().Any()) return false;
                    result = new(DocumentAccess.Read, Relay: false);
                    return true;
                case 4:
                    if (!OfficeRealTimeExcelNotificationValidator.TryGetReportAccess(root, collaborationEnabled,
                        out var reportAccess)) return false;
                    result = new(reportAccess, Relay: false);
                    return true;
                case 1:
                    if (!emptySignal && !IsValidChannelOne(root)) return false;
                    break;
                case 3:
                    if (!OfficeRealTimeChannel3Validator.IsValid(root, clientId)) return false;
                    break;
                default:
                    if (!IdentityMatches(root, "A", clientId)) return false;
                    if (channel == 8 && !root.TryGetProperty("SL2", out _) &&
                        !OfficeRealTimeExcelNotificationValidator.IsValid(root, 8, clientId)) return false;
                    break;
            }
        }

        result = new(DocumentAccess.Write, Relay: true);
        return true;
    }

    private static bool IsValidChannelOne(JsonElement root)
    {
        var properties = root.EnumerateObject();
        if (!properties.MoveNext()) return false;
        do
        {
            string name = properties.Current.Name;
            if (ChangeTokenFields.Contains(name) || !ChannelOneAllowedFields.Contains(name)) return false;
        } while (properties.MoveNext());
        return true;
    }

    private static bool IdentityMatches(JsonElement root, string name, Guid clientId, bool allowEmpty = false)
    {
        if (!root.TryGetProperty(name, out var value)) return true;
        if (value.ValueKind != JsonValueKind.String) return false;
        string? text = value.GetString();
        return (allowEmpty && string.IsNullOrEmpty(text)) || (Guid.TryParse(text, out var supplied) && supplied == clientId);
    }

    private static bool TryParsePayload(string? payload, int maxPayloadBytes, [NotNullWhen(true)] out JsonDocument? document)
    {
        document = null;
        if (payload is null || Encoding.UTF8.GetByteCount(payload) > maxPayloadBytes) return false;
        try
        {
            var parsed = JsonDocument.Parse(payload, new JsonDocumentOptions
            {
                MaxDepth = 16,
                CommentHandling = JsonCommentHandling.Disallow,
            });
            if (parsed.RootElement.ValueKind != JsonValueKind.Object || HasDuplicateProperty(parsed.RootElement))
            {
                parsed.Dispose();
                return false;
            }
            document = parsed;
            return true;
        }
        catch (JsonException) { return false; }
    }

    private static bool HasDuplicateProperty(JsonElement element)
    {
        if (element.ValueKind == JsonValueKind.Object)
        {
            HashSet<string> names = new(StringComparer.Ordinal);
            foreach (var property in element.EnumerateObject())
                if (!names.Add(property.Name) || HasDuplicateProperty(property.Value)) return true;
        }
        else if (element.ValueKind == JsonValueKind.Array)
        {
            foreach (var value in element.EnumerateArray())
                if (HasDuplicateProperty(value)) return true;
        }
        return false;
    }
}
