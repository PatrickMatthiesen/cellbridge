using System.Text.Json.Nodes;
using CellBridge.Lists;

namespace CellBridge.Lists.Tests;

public sealed class ListViewFormattingTests
{
    private static readonly ListField Title = new(Guid.NewGuid(), "Title", ListFieldType.Text);
    private static readonly ListField Start = new(Guid.NewGuid(), "Start", ListFieldType.Date);
    private static readonly ListField End = new(Guid.NewGuid(), "End", ListFieldType.Date);
    private static readonly ListField Timestamp = new(Guid.NewGuid(), "Timestamp", ListFieldType.Timestamp);
    private static readonly ListField Tags = new(Guid.NewGuid(), "Tags", ListFieldType.MultipleChoice, Choices: [new("red", "Red")]);
    private static readonly ListField Link = new(Guid.NewGuid(), "Link", ListFieldType.Url);
    private static readonly ListDefinition Definition = new(Guid.NewGuid(), Guid.NewGuid(), "Tasks", 1,
        [Title, Start, End, Timestamp, Tags, Link]);
    private static readonly ListLimits Limits = new();

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FormattingMatchesTypedQueriesAndKeepsTheFirstMatchPerTarget(bool explicitNull)
    {
        var values = new JsonObject
        {
            [Title.Id.ToString("D")] = "A%_ task",
            [Start.Id.ToString("D")] = "2026-12-27",
            [Timestamp.Id.ToString("D")] = "2026-12-27T00:00:00.1Z"
        };
        if (explicitNull) values[End.Id.ToString("D")] = null;
        var record = Record(values);
        var rules = new[]
        {
            Rule(new(Title.Id, FilterOperator.Contains, JsonValue.Create("a%_")), color: ListViewColor.Red),
            Rule(new(Title.Id, FilterOperator.StartsWith, JsonValue.Create("A%_")), color: ListViewColor.Green),
            Rule(new(Start.Id, FilterOperator.GreaterOrEqual, JsonValue.Create("2026-12-26")), color: ListViewColor.Blue),
            Rule(new(End.Id, FilterOperator.LessThan, JsonValue.Create("2026-12-30")), End.Id, ListViewColor.Red),
            Rule(new(End.Id, FilterOperator.Equal), End.Id, ListViewColor.Amber),
            Rule(new(Timestamp.Id, FilterOperator.GreaterThan, JsonValue.Create("2026-12-27T00:00:00Z")), Timestamp.Id),
            Rule(new(Tags.Id, FilterOperator.Equal), Tags.Id)
        };

        foreach (var rule in rules)
        {
            var matches = ListQueryEvaluator.Query(Definition, [record], new([rule.Condition]), Limits).Records.Count;
            Assert.Equal(matches, Evaluate(record, new(FormattingRules: [rule])).Count);
        }

        Assert.Equal(
            [new(null, ListViewStyle.Highlight, ListViewColor.Green),
             new(End.Id, ListViewStyle.Highlight, ListViewColor.Amber),
             new(Timestamp.Id, ListViewStyle.Highlight, ListViewColor.Blue),
             new(Tags.Id, ListViewStyle.Highlight, ListViewColor.Blue)],
            Evaluate(record, new(FormattingRules: rules)));
        Assert.Empty(Evaluate(record, null));
        Assert.Throws<ListException>(() => Evaluate(record with { ListId = Guid.NewGuid() }, new(FormattingRules: rules)));
    }

    [Fact]
    public void LayoutAndFormattingRejectInvalidSettingsAndReferences()
    {
        var unknown = Guid.NewGuid();
        var timeline = new ListTimelinePresentation(Start.Id, End.Id);
        var gallery = new ListGalleryPresentation(Title.Id, [Start.Id, End.Id]);
        var condition = new RecordFilter(Title.Id, FilterOperator.Equal, JsonValue.Create("task"));
        var rule = Rule(condition);
        foreach (var valid in new ListViewPresentation[]
        {
            new(ListViewLayout.Timeline, Timeline: timeline),
            new(ListViewLayout.Timeline, Timeline: new(Timestamp.Id, Scale: ListTimelineScale.Day)),
            new(ListViewLayout.Gallery, Gallery: gallery),
            new(ListViewLayout.Calendar, CalendarStartFieldId: Start.Id, CalendarEndFieldId: End.Id)
        })
            Assert.Empty(Evaluate(Record(new()), valid));

        foreach (var invalid in new ListViewPresentation[]
        {
            new((ListViewLayout)99),
            new(ListViewLayout.Timeline),
            new(ListViewLayout.Timeline, Timeline: new(unknown)),
            new(ListViewLayout.Timeline, Timeline: new(Title.Id)),
            new(ListViewLayout.Timeline, Timeline: new(Start.Id, Start.Id)),
            new(ListViewLayout.Timeline, Timeline: new(Start.Id, Timestamp.Id)),
            new(ListViewLayout.Timeline, Timeline: timeline with { Scale = (ListTimelineScale)99 }),
            new(ListViewLayout.Timeline, CalendarStartFieldId: Start.Id, Timeline: timeline),
            new(ListViewLayout.Timeline, Timeline: timeline, Gallery: gallery),
            new(ListViewLayout.Gallery, GroupByFieldId: Title.Id, Gallery: gallery),
            new(ListViewLayout.Gallery, Gallery: new(Start.Id)),
            new(ListViewLayout.Gallery, Gallery: new(Title.Id, [unknown])),
            new(ListViewLayout.Gallery, Gallery: new(Title.Id, [Title.Id])),
            new(ListViewLayout.Gallery, Gallery: new(Title.Id, [Start.Id, Start.Id])),
            new(FormattingRules: [null!]),
            new(FormattingRules: [rule with { Condition = null! }]),
            new(FormattingRules: [rule with { TargetFieldId = unknown }]),
            new(FormattingRules: [rule with { Color = (ListViewColor)99 }]),
            new(FormattingRules: [rule with { Style = (ListViewStyle)99 }]),
            new(FormattingRules: [Rule(condition with { FieldId = unknown })]),
            new(FormattingRules: [Rule(condition with { FieldId = Start.Id })]),
            new(FormattingRules: [Rule(condition with { Operator = (FilterOperator)99 })]),
            new(FormattingRules: [Rule(new(Tags.Id, FilterOperator.Equal, new JsonArray("red")))]),
            new(FormattingRules: [Rule(new(Link.Id, FilterOperator.Equal, JsonValue.Create("https://example.test/")))])
        })
            Assert.Equal(ListFailure.Validation, Assert.Throws<ListException>(() => Evaluate(Record(new()), invalid)).Failure);

        foreach (var tooLarge in new ListViewPresentation[]
        {
            new(ListViewLayout.Gallery, Gallery: gallery with { DetailFieldIds = new Guid[ListViewPresentation.MaxGalleryDetails + 1] }),
            new(FormattingRules: Enumerable.Repeat(rule, ListViewPresentation.MaxFormattingRules + 1).ToArray())
        })
            Assert.Equal(ListFailure.Limit, Assert.Throws<ListException>(() => Evaluate(Record(new()), tooLarge)).Failure);

        var tooMuchText = new ListViewPresentation(FormattingRules: [rule, rule]);
        Assert.Equal(ListFailure.Limit, Assert.Throws<ListException>(() =>
            ListViewFormattingEvaluator.Evaluate(Definition, Record(new()), tooMuchText, new() { MaxRecordBytes = 10 })).Failure);
    }

    private static ListViewFormattingRule Rule(RecordFilter condition, Guid? target = null, ListViewColor color = ListViewColor.Blue)
        => new(condition, ListViewStyle.Highlight, color, target);

    private static ListRecord Record(JsonObject values) => new(Guid.NewGuid(), Definition.WorkspaceId, Definition.Id,
        Definition.SchemaVersion, 1, 1, values, DateTimeOffset.UnixEpoch, DateTimeOffset.UnixEpoch, "owner", "owner");

    private static IReadOnlyList<ListViewFormatting> Evaluate(ListRecord record, ListViewPresentation? presentation) =>
        ListViewFormattingEvaluator.Evaluate(Definition, record, presentation, Limits);
}
