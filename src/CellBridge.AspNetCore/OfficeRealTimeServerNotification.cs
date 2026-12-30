using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace CellBridge.AspNetCore;

internal enum OfficeRealTimeServerNotificationKind { FilePublication = 1, ExcelCoauthorJoined }

internal readonly struct OfficeRealTimeServerNotification
{
    private static readonly JsonSerializerOptions PayloadJson = new()
    {
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow,
        AllowDuplicateProperties = false,
    };

    private readonly record struct ExcelArrival(Guid ResourceId, long LifecycleGeneration, Guid Id);

    internal const string Method = "updateNotification";

    private readonly OfficeFilePublication _publication;

    private OfficeRealTimeServerNotification(OfficeRealTimeServerNotificationKind kind,
        Guid resourceId, long lifecycleGeneration, Guid id, OfficeFilePublication publication = default)
    {
        Kind = kind;
        Room = new(resourceId, lifecycleGeneration);
        Id = id;
        _publication = publication;
    }

    internal OfficeRealTimeServerNotificationKind Kind { get; }
    internal OfficeRealTimeRoomKey Room { get; }
    internal Guid Id { get; }

    internal bool IsValid => Kind switch
    {
        OfficeRealTimeServerNotificationKind.FilePublication => _publication.IsValid,
        OfficeRealTimeServerNotificationKind.ExcelCoauthorJoined =>
            Room.ResourceId != Guid.Empty && Room.LifecycleGeneration > 0 && Id != Guid.Empty,
        _ => false,
    };

    internal static OfficeRealTimeServerNotification ForFilePublication(OfficeFilePublication publication) =>
        new(OfficeRealTimeServerNotificationKind.FilePublication, publication.ResourceId,
            publication.LifecycleGeneration, publication.Id, publication);

    internal static OfficeRealTimeServerNotification ForExcelCoauthorJoined(Guid resourceId, long lifecycleGeneration) =>
        new(OfficeRealTimeServerNotificationKind.ExcelCoauthorJoined, resourceId, lifecycleGeneration, Guid.NewGuid());

    // Desktop Office downloads after channel 4. A SubscriptionId would select
    // the host subscription protocol and suppress that download.
    internal object?[] Arguments() => Kind switch
    {
        OfficeRealTimeServerNotificationKind.FilePublication =>
        [
            4, JsonSerializer.Serialize(new
            {
                Id = Id.ToString("B"),
                ChangeToken = _publication.ContentVersion.ToString(CultureInfo.InvariantCulture),
                SyncToken = _publication.RevisionNumber.ToString(CultureInfo.InvariantCulture),
            }),
        ],
        OfficeRealTimeServerNotificationKind.ExcelCoauthorJoined => [1, ""],
        _ => throw new InvalidOperationException("Unknown Office RTC server notification."),
    };

    internal string SerializePayload() => Kind switch
    {
        OfficeRealTimeServerNotificationKind.FilePublication => JsonSerializer.Serialize(_publication, PayloadJson),
        OfficeRealTimeServerNotificationKind.ExcelCoauthorJoined =>
            JsonSerializer.Serialize(new ExcelArrival(Room.ResourceId, Room.LifecycleGeneration, Id), PayloadJson),
        _ => throw new InvalidOperationException("Unknown Office RTC server notification."),
    };

    internal static bool TryRead(OfficeRealTimeServerNotificationKind kind, string payload,
        out OfficeRealTimeServerNotification notification)
    {
        notification = default;
        try
        {
            switch (kind)
            {
                case OfficeRealTimeServerNotificationKind.FilePublication:
                    notification = ForFilePublication(JsonSerializer.Deserialize<OfficeFilePublication>(payload, PayloadJson));
                    break;
                case OfficeRealTimeServerNotificationKind.ExcelCoauthorJoined:
                    var arrival = JsonSerializer.Deserialize<ExcelArrival>(payload, PayloadJson);
                    notification = new(kind, arrival.ResourceId, arrival.LifecycleGeneration, arrival.Id);
                    break;
            }
        }
        catch (JsonException) { return false; }
        return notification.IsValid;
    }
}
