namespace CellBridge.Lists;

public enum ListViewScope { Shared, Personal }
public enum ListViewLayout { Table, Board, Calendar }

public sealed record ListViewPresentation(ListViewLayout Layout = ListViewLayout.Table,
    Guid? GroupByFieldId = null, Guid? CalendarStartFieldId = null, Guid? CalendarEndFieldId = null);

public sealed record SavedListView(Guid Id, Guid ListId, string Name, ListQuery Query,
    IReadOnlyList<Guid> VisibleFields, long Version = 1, ListViewScope Scope = ListViewScope.Shared,
    ListViewPresentation? Presentation = null);

public sealed record SaveViewRequest(Guid Id, string Name, ListQuery Query, IReadOnlyList<Guid> VisibleFields,
    long ExpectedVersion = 0, ListViewScope Scope = ListViewScope.Shared,
    ListViewPresentation? Presentation = null);
