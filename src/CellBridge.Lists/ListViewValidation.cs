using System.Text.Json;

namespace CellBridge.Lists;

public static partial class ListValidation
{
    internal static void ValidateViewPresentation(IReadOnlyDictionary<Guid, ListField> fields,
        ListViewPresentation presentation, ListLimits limits)
    {
        ListField? Field(Guid? id)
        {
            if (id is null) return null;
            Require(fields.TryGetValue(id.Value, out var field), "A view presentation contains an unknown field.");
            return field;
        }

        var group = Field(presentation.GroupByFieldId);
        var calendarStart = Field(presentation.CalendarStartFieldId);
        var calendarEnd = Field(presentation.CalendarEndFieldId);
        Require(presentation.Layout == ListViewLayout.Calendar || calendarStart is null && calendarEnd is null,
            "Calendar fields require the Calendar layout.");
        Require((presentation.Layout == ListViewLayout.Timeline) == (presentation.Timeline is not null),
            "Timeline settings are required only for the Timeline layout.");
        Require((presentation.Layout == ListViewLayout.Gallery) == (presentation.Gallery is not null),
            "Gallery settings are required only for the Gallery layout.");

        // Published field IDs, types, choice IDs and value constraints survive schema evolution.
        // Keep these checks independent of field names, labels and display metadata.
        var valid = presentation.Layout switch
        {
            ListViewLayout.Table => true,
            ListViewLayout.Board => group?.Type == ListFieldType.Choice,
            ListViewLayout.Calendar => DateRange(calendarStart, calendarEnd),
            ListViewLayout.Timeline or ListViewLayout.Gallery => group is null,
            _ => false
        };
        Require(valid, "The view presentation fields do not match its layout.");

        if (presentation.Timeline is { } timeline)
        {
            Require(Enum.IsDefined(timeline.Scale), "Unknown timeline scale.");
            Require(DateRange(Field(timeline.StartFieldId), Field(timeline.EndFieldId)),
                "A timeline requires a date or timestamp start and an optional distinct end of the same type.");
        }
        if (presentation.Gallery is { } gallery)
        {
            Require(Field(gallery.TitleFieldId)?.Type == ListFieldType.Text, "A gallery title requires a text field.");
            var details = gallery.DetailFieldIds ?? [];
            Budget(details.Count <= ListViewPresentation.MaxGalleryDetails, "Too many gallery detail fields.");
            var seen = new HashSet<Guid> { gallery.TitleFieldId };
            foreach (var id in details)
            {
                Field(id);
                Require(seen.Add(id), "Gallery fields must be distinct.");
            }
        }

        if (presentation.FormattingRules is not { Count: > 0 } rules) return;
        Budget(rules.Count <= ListViewPresentation.MaxFormattingRules, "Too many view formatting rules.");
        using var buffer = new CountingBuffer();
        using var writer = new Utf8JsonWriter(buffer);
        writer.WriteStartArray();
        foreach (var rule in rules)
        {
            Require(rule is not null, "View formatting rules cannot be null.");
            Field(rule.TargetFieldId);
            Require(Enum.IsDefined(rule.Style) && Enum.IsDefined(rule.Color), "Unknown view formatting style or color.");
            var field = ValidateFilter(fields, rule.Condition);
            if (rule.Condition.Value is { } value)
            {
                Require(field.Type != ListFieldType.Url, "View formatting conditions cannot contain URL values.");
                WriteValue(writer, value);
                Budget(writer.BytesCommitted + writer.BytesPending <= limits.MaxRecordBytes,
                    "View formatting values exceed the configured byte limit.");
            }
        }
        writer.WriteEndArray();
        Budget(writer.BytesCommitted + writer.BytesPending <= limits.MaxRecordBytes,
            "View formatting values exceed the configured byte limit.");
    }

    private static bool DateRange(ListField? start, ListField? end) =>
        start?.Type is ListFieldType.Date or ListFieldType.Timestamp &&
        (end is null || end.Id != start.Id && end.Type == start.Type);
}
