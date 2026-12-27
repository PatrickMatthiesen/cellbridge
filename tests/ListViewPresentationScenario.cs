using System.Text.Json.Nodes;
using CellBridge.Lists;

namespace CellBridge.Tests;

internal static class ListViewPresentationScenario
{
    public static async Task VerifyAsync(IListEngine engine, Guid workspace, ListActor owner)
    {
        var title = new ListField(Guid.NewGuid(), "Title", ListFieldType.Text);
        var start = new ListField(Guid.NewGuid(), "Start", ListFieldType.Date);
        var end = new ListField(Guid.NewGuid(), "End", ListFieldType.Date);
        var progress = new ListField(Guid.NewGuid(), "Progress", ListFieldType.Decimal);
        var list = await engine.CreateListAsync(owner, workspace, new(Guid.NewGuid(), "Projects", [title, start, end, progress]));
        var reader = new ListActor("presentation:reader");
        var other = new ListActor("presentation:other");
        foreach (var actor in new[] { reader, other })
        {
            await engine.SetMembershipAsync(owner, workspace, actor.Subject, true, false, false);
            await engine.SetListGrantAsync(owner, workspace, list.Id, actor.Subject, ListAccess.Read);
        }

        var rule = new ListViewFormattingRule(new(progress.Id, FilterOperator.Equal, JsonNode.Parse("0e-20000")),
            ListViewStyle.Highlight, ListViewColor.Amber, title.Id);
        var timeline = new ListViewPresentation(ListViewLayout.Timeline,
            Timeline: new(start.Id, end.Id, ListTimelineScale.Month), FormattingRules: [rule]);
        var gallery = new ListViewPresentation(ListViewLayout.Gallery, Gallery: new(title.Id, [end.Id, start.Id]),
            FormattingRules: [rule with { TargetFieldId = null }]);
        var shared = new SaveViewRequest(Guid.NewGuid(), "Timeline", new(), [title.Id], Presentation: timeline);
        var personal = shared with { Name = "Gallery", Scope = ListViewScope.Personal, Presentation = gallery };
        await Failure(ListFailure.NotFound, () => Save(reader, shared));
        Assert.Equal(1, (await Save(owner, shared)).Version);
        Assert.Equal(1, (await Save(reader, personal)).Version);
        await Failure(ListFailure.Conflict, () => Save(owner, shared));
        await Failure(ListFailure.Conflict, () => Save(reader, personal));
        await Failure(ListFailure.NotFound, () => Save(other, personal with { ExpectedVersion = 1 }));
        await Failure(ListFailure.Validation, () => Save(owner, shared with
        {
            ExpectedVersion = 1, Presentation = timeline with { Timeline = new(start.Id, title.Id) }
        }));
        await Failure(ListFailure.Validation, () => Save(reader, personal with
        {
            ExpectedVersion = 1, Presentation = gallery with { Gallery = new(title.Id, [Guid.NewGuid()]) }
        }));
        await Failure(ListFailure.Validation, () => Save(reader, personal with
        {
            ExpectedVersion = 1, Presentation = gallery with { FormattingRules = [rule with { TargetFieldId = Guid.NewGuid() }] }
        }));

        var refreshed = await engine.PublishSchemaAsync(owner, workspace, list.Id, new(list.SchemaVersion, list.Name,
            [title with { Name = "Project name" }, start, end, progress, new(Guid.NewGuid(), "Notes", ListFieldType.Text)]));
        await Failure(ListFailure.Validation, () => engine.PublishSchemaAsync(owner, workspace, list.Id,
            new(refreshed.SchemaVersion, list.Name, [.. refreshed.Fields.Where(field => field.Id != end.Id)])));
        await Failure(ListFailure.Validation, () => engine.PublishSchemaAsync(owner, workspace, list.Id,
            new(refreshed.SchemaVersion, list.Name, refreshed.Fields.Select(field => field.Id == start.Id
                ? field with { Type = ListFieldType.Timestamp } : field).ToArray())));

        var recordId = Guid.NewGuid();
        await engine.CreateRecordAsync(owner, workspace, list.Id,
            new(recordId, refreshed.SchemaVersion, new() { [progress.Id.ToString("D")] = 0 }));
        var views = await engine.GetViewsAsync(reader, workspace, list.Id);
        Assert.Equal(2, views.Count);
        var savedTimeline = Assert.Single(await engine.GetViewsAsync(other, workspace, list.Id));
        Assert.Equal(1, savedTimeline.Version);
        Assert.Equal(timeline.Timeline, savedTimeline.Presentation!.Timeline);
        var savedGallery = Assert.Single(views, view => view.Scope == ListViewScope.Personal);
        Assert.Equal(1, savedGallery.Version);
        Assert.Equal(shared.Id, savedGallery.Id);
        Assert.Equal(title.Id, savedGallery.Presentation!.Gallery!.TitleFieldId);
        Assert.Equal(new[] { end.Id, start.Id }, savedGallery.Presentation.Gallery.DetailFieldIds);
        var record = Assert.Single((await engine.QueryAsync(reader, workspace, list.Id, savedTimeline.Query)).Records);
        Assert.Equal(recordId, record.Id);
        Assert.Equal(new ListViewFormatting(title.Id, rule.Style, rule.Color),
            Assert.Single(ListViewFormattingEvaluator.Evaluate(refreshed, record, savedTimeline.Presentation, new())));
        Assert.Equal(new ListViewFormatting(null, rule.Style, rule.Color),
            Assert.Single(ListViewFormattingEvaluator.Evaluate(refreshed, record, savedGallery.Presentation, new())));
        Assert.Equal(2, (await Save(reader, personal with { ExpectedVersion = 1, Presentation = null })).Version);
        Assert.Null(Assert.Single(await engine.GetViewsAsync(reader, workspace, list.Id),
            view => view.Scope == ListViewScope.Personal).Presentation);
        Assert.Equal(1, (await Save(other, personal)).Version);

        Task<SavedListView> Save(ListActor actor, SaveViewRequest request) =>
            engine.SaveViewAsync(actor, workspace, list.Id, request);
    }

    private static async Task Failure(ListFailure expected, Func<Task> operation) =>
        Assert.Equal(expected, (await Assert.ThrowsAsync<ListException>(operation)).Failure);
}
