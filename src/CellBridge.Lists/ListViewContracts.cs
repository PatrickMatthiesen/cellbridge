using System.Text.Json.Serialization;

namespace CellBridge.Lists;

public enum ListViewScope { Shared, Personal }
public enum ListViewLayout { Table, Board, Calendar, Timeline, Gallery }
public enum ListTimelineScale { Day, Week, Month }
public enum ListViewStyle { Highlight, Emphasis, Muted }
public enum ListViewColor { Neutral, Blue, Green, Amber, Red, Purple }

public sealed record ListTimelinePresentation(Guid StartFieldId, Guid? EndFieldId = null,
    ListTimelineScale Scale = ListTimelineScale.Week);

public sealed record ListGalleryPresentation(Guid TitleFieldId, IReadOnlyList<Guid>? DetailFieldIds = null);

/// <summary>A null target applies to the row. Otherwise the target is a cell's field ID.</summary>
public sealed record ListViewFormattingRule(RecordFilter Condition, ListViewStyle Style, ListViewColor Color,
    Guid? TargetFieldId = null);

public sealed record ListViewPresentation(ListViewLayout Layout = ListViewLayout.Table,
    Guid? GroupByFieldId = null, Guid? CalendarStartFieldId = null, Guid? CalendarEndFieldId = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] ListTimelinePresentation? Timeline = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] ListGalleryPresentation? Gallery = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] IReadOnlyList<ListViewFormattingRule>? FormattingRules = null)
{
    public const int MaxGalleryDetails = 8;
    public const int MaxFormattingRules = 16;
}

public sealed record SavedListView(Guid Id, Guid ListId, string Name, ListQuery Query,
    IReadOnlyList<Guid> VisibleFields, long Version = 1, ListViewScope Scope = ListViewScope.Shared,
    ListViewPresentation? Presentation = null);

public sealed record SaveViewRequest(Guid Id, string Name, ListQuery Query, IReadOnlyList<Guid> VisibleFields,
    long ExpectedVersion = 0, ListViewScope Scope = ListViewScope.Shared,
    ListViewPresentation? Presentation = null);
