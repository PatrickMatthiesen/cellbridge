using System.Text.Json.Nodes;
using CellBridge.Lists;

namespace CellBridge.Tests;

internal static class ListRollupScenario
{
    internal static async Task VerifyAsync(IListEngine engine, Guid workspace, ListActor owner)
    {
        var archive = Assert.IsAssignableFrom<IListArchive>(engine);
        var label = new ListField(Guid.NewGuid(), "Project title", ListFieldType.Text);
        var projects = await engine.CreateListAsync(owner, workspace, new(Guid.NewGuid(), "Projects", [label]));
        var project = await Insert(projects, new() { [label.Id.ToString("D")] = "Matching" });
        var empty = await Insert(projects, new() { [label.Id.ToString("D")] = "Empty" });
        var unrelated = await Insert(projects, new());
        var deleted = await Insert(projects, new());
        var reference = new ListField(Guid.NewGuid(), "Project", ListFieldType.Reference,
            ReferenceListId: projects.Id, ReferenceDisplayFieldId: label.Id);
        var budget = new ListField(Guid.NewGuid(), "Budget", ListFieldType.Money, CurrencyCode: "DKK");
        var open = new ListField(Guid.NewGuid(), "Open", ListFieldType.Boolean);
        var tasks = await engine.CreateListAsync(owner, workspace, new(Guid.NewGuid(), "Tasks", [reference, budget, open]));
        await engine.DeleteRecordAsync(owner, workspace, projects.Id, deleted.Id, deleted.Revision);

        var reader = new ListActor("rollup:reader");
        await engine.SetMembershipAsync(owner, workspace, reader.Subject, true, false, false);
        var request = new ListRollupRequest(tasks.SchemaVersion, projects.SchemaVersion, reference.Id, [empty.Id, project.Id],
            new([new(open.Id, FilterOperator.Equal, JsonValue.Create(true))], Limit: 1),
            [new(budget.Id, ListSummaryOperator.Sum), new(budget.Id, ListSummaryOperator.Average),
             new(budget.Id, ListSummaryOperator.CountNonEmpty)]);

        await Grant(projects.Id, ListAccess.Read);
        var deniedChild = await Fail(ListFailure.NotFound, request);
        await Grant(tasks.Id, ListAccess.Read);
        await Grant(projects.Id, ListAccess.None);
        var deniedParent = await Fail(ListFailure.NotFound, request);
        await Grant(projects.Id, ListAccess.Read);
        var missing = await Fail(ListFailure.NotFound, request with { ParentRecordIds = [project.Id, deleted.Id] });
        Assert.Equal(deniedChild.Message, missing.Message);
        Assert.Equal(deniedParent.Message, missing.Message);

        var archivedProjects = await archive.ArchiveListAsync(owner, workspace, projects.Id,
            new(projects.SchemaVersion, projects.LifecycleVersion));
        await Fail(ListFailure.NotFound, request);
        await archive.RestoreListAsync(owner, workspace, projects.Id,
            new(projects.SchemaVersion, archivedProjects.LifecycleVersion));

        var child = await AddTask(project.Id, 0.000000000001m);
        await AddTask(project.Id, 0.000000000002m);
        await AddTask(project.Id, null);
        await AddTask(project.Id, 42m, false);
        await AddTask(unrelated.Id, 42m);
        await AddTask(null, 42m);
        await Fail(ListFailure.NotFound, request with { ParentRecordIds = [child.Id] });

        var auditBefore = (await engine.GetAuditAsync(owner, workspace)).Select(entry => entry.Id).ToArray();
        var result = await Rollup(request);
        Assert.Equal(projects.Id, result.ParentListId);
        Assert.Equal(request.ParentRecordIds, result.Parents.Select(parent => parent.ParentRecordId));
        Assert.Equal([0, 3], result.Parents.Select(parent => parent.Summary.RecordCount));
        Assert.Equal([null, null, "0"], result.Parents[0].Summary.Values);
        Assert.Equal(["0.000000000003", "0.000000000002", "2"], result.Parents[1].Summary.Values);
        Assert.Equal(["DKK", "DKK", null], result.Columns.Select(column => column.CurrencyCode));
        Assert.Equal(auditBefore, (await engine.GetAuditAsync(owner, workspace)).Select(entry => entry.Id));

        await Fail(ListFailure.Validation, request with { ReferenceFieldId = budget.Id });
        await Fail(ListFailure.Validation, request with { ParentRecordIds = [project.Id, project.Id] });
        await Fail(ListFailure.Conflict, request with { ChildSchemaVersion = tasks.SchemaVersion + 1 });
        await Fail(ListFailure.Conflict, request with { ParentSchemaVersion = projects.SchemaVersion + 1 });

        var updated = await engine.PublishSchemaAsync(owner, workspace, projects.Id,
            new(projects.SchemaVersion, "Updated projects", projects.Fields));
        await Fail(ListFailure.Conflict, request);
        var current = request with { ParentSchemaVersion = updated.SchemaVersion };
        Assert.Equal(3, (await Rollup(current)).Parents[1].Summary.RecordCount);
        await archive.ArchiveListAsync(owner, workspace, tasks.Id, new(tasks.SchemaVersion, tasks.LifecycleVersion));
        await Fail(ListFailure.NotFound, current);

        Task<CreateRecordResult> Insert(ListDefinition list, JsonObject values) =>
            engine.CreateRecordAsync(owner, workspace, list.Id, new(Guid.NewGuid(), list.SchemaVersion, values));
        Task<CreateRecordResult> AddTask(Guid? parentId, decimal? amount, bool isOpen = true) => Insert(tasks, new()
        {
            [reference.Id.ToString("D")] = parentId?.ToString("D"),
            [budget.Id.ToString("D")] = JsonValue.Create(amount),
            [open.Id.ToString("D")] = isOpen
        });
        Task Grant(Guid listId, ListAccess access) => engine.SetListGrantAsync(owner, workspace, listId, reader.Subject, access);
        Task<ListRollupResult> Rollup(ListRollupRequest selection) =>
            engine.RollupAsync(reader, workspace, tasks.Id, selection, new ListLimits { MaxPageSize = 1 });
        async Task<ListException> Fail(ListFailure failure, ListRollupRequest selection)
        {
            var error = await Assert.ThrowsAsync<ListException>(() => Rollup(selection));
            Assert.Equal(failure, error.Failure);
            return error;
        }
    }
}
