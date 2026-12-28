# Lists timeline, gallery and conditional formatting

Save these settings under `presentation` on a shared or personal view. The
settings use field UUIDs from the list schema. They guide how the caller displays
records returned by the saved query. See [saved view versions and permissions](list-views-and-queries.md#saved-views)
for the create, update and delete rules.

## Timeline and gallery layouts

- **Timeline** requires `timeline.startFieldId` for a `Date` or `Timestamp`
  field. Omit `endFieldId` for point display or supply a distinct field of the
  same type for ranges. `scale` accepts `Day`, `Week` or `Month` and defaults
  to `Week`. The client decides how to display records with missing dates or
  an end value earlier than the start.
- **Gallery** requires `gallery.titleFieldId` for a `Text` field. The
  optional `detailFieldIds` lists up to eight additional fields in display
  order. The title and detail fields must be distinct.

Each layout takes its own settings object. Timeline and gallery can reference
fields outside the table's `visibleFields` and use their own field order.
The settings identify columns and contain no media or link configuration.
Renaming fields or changing display metadata preserves these references.

## Formatting rules

Any layout can use up to 16 ordered `formattingRules`. The combined JSON
literals are bounded by the engine's `MaxRecordBytes` limit. Each rule has
one `condition` using the same typed field ID, operator and literal as a
record filter. For example, text search is ordinal and case-sensitive, missing
and explicit null compare alike, and ordered comparisons require non-null
values. URL fields may be tested for null or non-null.

Omit `targetFieldId` or set it to null for a row rule. Set it to a known
field ID for a cell rule. The condition field can differ from the target.
The first matching rule for each target wins. A row and individual cells
can all receive formatting from the same view.

`style` accepts `Highlight`, `Emphasis` and `Muted`. `color` accepts
`Neutral`, `Blue`, `Green`, `Amber`, `Red` and `Purple`. The evaluator
returns these tokens in matching rule order. Clients choose accessible styles
for their theme and render field values as data.

## .NET SDK

The IDs below are existing fields. Use an existing Lists engine and its
configured limits.

```csharp
using System.Text.Json.Nodes;
using CellBridge.Lists;

var rule = new ListViewFormattingRule(
    new RecordFilter(statusId, FilterOperator.Equal, JsonValue.Create("late")),
    ListViewStyle.Highlight, ListViewColor.Amber, TargetFieldId: titleId);

var timeline = new ListViewPresentation(
    ListViewLayout.Timeline,
    Timeline: new ListTimelinePresentation(startId, endId, ListTimelineScale.Month),
    FormattingRules: [rule]);

var saved = await engine.SaveViewAsync(actor, workspaceId, listId,
    new SaveViewRequest(viewId, "Project timeline", new ListQuery(), [titleId],
        Scope: ListViewScope.Personal, Presentation: timeline));

var definition = await engine.GetListAsync(actor, workspaceId, listId);
var page = await engine.QueryAsync(actor, workspaceId, listId, saved.Query);
foreach (var record in page.Records)
{
    var formatting = ListViewFormattingEvaluator.Evaluate(definition, record, saved.Presentation, limits);
    // Apply each row or cell token when rendering this record.
}
```

To switch the same personal view to gallery, send its current version with
the replacement settings.

```csharp
var gallery = new ListViewPresentation(
    ListViewLayout.Gallery,
    Gallery: new ListGalleryPresentation(titleId, [startId, endId]),
    FormattingRules: [rule with { TargetFieldId = null }]);

saved = await engine.SaveViewAsync(actor, workspaceId, listId,
    new SaveViewRequest(saved.Id, "Project gallery", saved.Query, saved.VisibleFields,
        ExpectedVersion: saved.Version, Scope: saved.Scope, Presentation: gallery));
```

## HTTP

Create a shared view with `PUT /api/workspaces/{workspaceId}/lists/{listId}/views`
and `Content-Type: application/json`. In this example the schema has a text title,
two date fields and a choice field with ID `late` among its choices.

```json
{
  "id": "41bc8574-0dd8-4243-9eb3-5fc6142f26f1",
  "name": "Project timeline",
  "query": {},
  "visibleFields": ["2c155613-fc61-42c8-ae0c-89e6156fe08d"],
  "scope": "Shared",
  "expectedVersion": 0,
  "presentation": {
    "layout": "Timeline",
    "timeline": {
      "startFieldId": "4b57cae9-35c4-4628-b0b7-dcdc03701c3b",
      "endFieldId": "305fffaa-a88d-4c48-b366-813c175b2ab3",
      "scale": "Month"
    },
    "formattingRules": [
      {
        "condition": {
          "fieldId": "97481e9e-4e88-40d0-849b-ae49a7175116",
          "operator": "Equal",
          "value": "late"
        },
        "style": "Highlight",
        "color": "Amber",
        "targetFieldId": "2c155613-fc61-42c8-ae0c-89e6156fe08d"
      }
    ]
  }
}
```

To update to a gallery, send the full view with the returned version as
`expectedVersion` and replace `presentation` with the following object.

```json
{
  "layout": "Gallery",
  "gallery": {
    "titleFieldId": "2c155613-fc61-42c8-ae0c-89e6156fe08d",
    "detailFieldIds": [
      "4b57cae9-35c4-4628-b0b7-dcdc03701c3b",
      "305fffaa-a88d-4c48-b366-813c175b2ab3"
    ]
  }
}
```

Use `GET` on the same views path to read presentation settings. Run the returned
`query` through the record query endpoint, then apply the saved hints to each
page in the client.
