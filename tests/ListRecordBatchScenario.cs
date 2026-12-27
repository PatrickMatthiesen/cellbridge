using System.Text.Json.Nodes;
using CellBridge.Lists;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;
using Xunit;

namespace CellBridge.Tests;

internal static class ListRecordBatchScenario
{
    public static async Task VerifyAsync(IListEngine engine, Guid workspace, ListActor admin)
    {
        var title = new ListField(Guid.NewGuid(), "Title", ListFieldType.Text, Required: true);
        var targets = await engine.CreateListAsync(admin, workspace, new(Guid.NewGuid(), "Targets", [title]));
        var reference = new ListField(Guid.NewGuid(), "Link", ListFieldType.Reference,
            ReferenceListId: targets.Id, ReferenceDisplayFieldId: title.Id);
        var list = await engine.CreateListAsync(admin, workspace, new(Guid.NewGuid(), "Rows", [title, reference]));
        var target = await CreateAsync(targets.Id, "target");
        var first = await CreateAsync(list.Id, "first");
        var removed = await CreateAsync(list.Id, "removed", target.Id);
        var last = await CreateAsync(list.Id, "last");
        var edit = Patch(first.Id, title.Id, "changed");
        var delete = Delete(removed.Id);
        var link = Patch(last.Id, reference.Id, target.Id.ToString("D"));
        var batch = (IListRecordBatchMutations)engine;
        var feed = (IListChangeFeed)engine;
        var history = (IListRecordHistory)engine;
        var writer = new ListActor("batch:writer");
        await engine.SetMembershipAsync(admin, workspace, writer.Subject, true, false, false);
        await engine.SetListGrantAsync(admin, workspace, list.Id, writer.Subject, ListAccess.Write);
        var checkpoint = (await feed.ReadListChangesAsync(admin, workspace, list.Id)).Checkpoint;

        await Failure(ListFailure.NotFound, () => Write(writer, 1, [edit, delete]));
        await engine.SetListGrantAsync(admin, workspace, list.Id, writer.Subject, ListAccess.Read | ListAccess.Write);
        await Failure(ListFailure.NotFound, () => Write(writer, 1, [edit, delete, link]));
        await Failure(ListFailure.NotFound, () => Write(admin, 1, [edit, Delete(target.Id)]));
        await Failure(ListFailure.Conflict, () => Write(admin, 1, [edit, delete with { ExpectedRevision = 2 }]));
        await Failure(ListFailure.Conflict, () => Write(admin, 2, [edit, delete]));
        await Failure(ListFailure.Validation, () => Write(admin, 1, [edit, new(last.Id, 1,
            ListRecordBatchOperationKind.Patch, [new(title.Id, Remove: true)])]));
        await Failure(ListFailure.Validation, () => Write(admin, 1, [edit, Delete(first.Id)]));
        await Failure(ListFailure.Limit, () => Write(admin, 1,
            Enumerable.Range(0, ListRecordBatchRequest.MaxOperations + 1).Select(_ => Delete(Guid.NewGuid())).ToArray()));
        Assert.Equal(1, (await history.GetRecordHistoryAsync(admin, workspace, list.Id, first.Id)).CurrentRevision);
        Assert.Empty((await history.GetDeletedRecordsAsync(admin, workspace, list.Id)).Records);
        Assert.Empty((await feed.ReadListChangesAsync(admin, workspace, list.Id, checkpoint)).Changes);
        Assert.Equal(1, (await engine.GetRecordAsync(admin, workspace, list.Id, removed.Id)).Revision);

        await engine.SetListGrantAsync(admin, workspace, targets.Id, writer.Subject, ListAccess.Read);
        var result = await Write(writer, 1, [edit, delete, link]);
        Assert.Equal(1, result.SchemaVersion);
        Assert.Equal(new ListRecordBatchItem[]
        {
            new(first.Id, ListRecordBatchOperationKind.Patch, 2),
            new(removed.Id, ListRecordBatchOperationKind.Delete, 2),
            new(last.Id, ListRecordBatchOperationKind.Patch, 2),
        }, result.Operations);
        Assert.Equal("first", (await history.GetRecordRevisionAsync(admin, workspace, list.Id, first.Id, 1)).Values[title.Id.ToString("D")]!.GetValue<string>());
        var deleted = Assert.Single((await history.GetDeletedRecordsAsync(admin, workspace, list.Id)).Records);
        Assert.Equal((removed.Id, removed.Number, 2L, writer.Subject), (deleted.Id, deleted.Number, deleted.Revision, deleted.DeletedBy));
        Assert.True((await history.GetRecordHistoryAsync(admin, workspace, list.Id, removed.Id)).IsDeleted);
        Assert.Equal(target.Id, (await engine.ResolveReferenceAsync(writer, workspace, list.Id, last.Id, reference.Id)).RecordId);
        await Failure(ListFailure.Conflict, () => Write(writer, 1, [edit, delete, link]));
        await Failure(ListFailure.Conflict, () => engine.DeleteRecordAsync(admin, workspace, targets.Id, target.Id, 1));

        var changes = await feed.ReadListChangesAsync(admin, workspace, list.Id, checkpoint);
        Assert.Equal(new (string, Guid?, long?)[]
        {
            ("record.update", first.Id, 2), ("record.delete", removed.Id, 2), ("record.update", last.Id, 2),
        }, changes.Changes.Select(item => (item.Kind, item.RecordId, item.Revision)));
        var audits = (await engine.GetAuditAsync(admin, workspace)).Where(item => item.Revision == 2 &&
            item.ListId == list.Id).OrderBy(item => item.Id).ToArray();
        Assert.Equal(changes.Changes.Select(item => (item.Kind, item.RecordId, item.Revision)),
            audits.Select(item => (item.Action, item.RecordId, item.Revision)));
        Assert.All(audits, item => Assert.Equal(writer.Subject, item.Actor));
        Assert.Equal(title.Id, Assert.Single(audits[0].FieldIds));
        Assert.Empty(audits[1].FieldIds);
        Assert.Equal(reference.Id, Assert.Single(audits[2].FieldIds));

        var restored = await history.RestoreRecordAsync(writer, workspace, list.Id, removed.Id, new(1, 2, 1));
        Assert.Equal((removed.Id, removed.Number, 3L), (restored.Id, restored.Number, restored.Revision));
        Assert.Equal(target.Id, (await engine.ResolveReferenceAsync(writer, workspace, list.Id, removed.Id, reference.Id)).RecordId);
        var restoreChange = Assert.Single((await feed.ReadListChangesAsync(admin, workspace, list.Id, changes.Checkpoint)).Changes);
        Assert.Equal(("record.restore", removed.Id, 3L), (restoreChange.Kind, restoreChange.RecordId, restoreChange.Revision));

        var sibling = new ListField(Guid.NewGuid(), "Sibling", ListFieldType.Reference, ReferenceListId: list.Id);
        await engine.PublishSchemaAsync(admin, workspace, list.Id, new(1, list.Name, [title, reference, sibling]));
        await engine.UpdateRecordAsync(admin, workspace, list.Id, first.Id,
            new(2, 2, [new(sibling.Id, JsonValue.Create(last.Id.ToString("D")))]));
        var unlink = new ListRecordBatchOperation(first.Id, 3, ListRecordBatchOperationKind.Patch,
            [new(sibling.Id, Remove: true)]);
        var deleteTarget = Delete(last.Id) with { ExpectedRevision = 2 };
        await Failure(ListFailure.Conflict, () => Write(writer, 2, [deleteTarget, unlink]));
        Assert.Equal(last.Id, (await engine.ResolveReferenceAsync(writer, workspace, list.Id, first.Id, sibling.Id)).RecordId);
        var ordered = await Write(writer, 2, [unlink, deleteTarget]);
        Assert.Equal(new long[] { 4, 3 }, ordered.Operations.Select(item => item.Revision));

        await engine.SetListGrantAsync(admin, workspace, list.Id, writer.Subject, ListAccess.Write);
        var deleteOnly = await Write(writer, 2, [Delete(first.Id) with { ExpectedRevision = 4 },
            Delete(removed.Id) with { ExpectedRevision = 3 }]);
        Assert.Equal(new long[] { 5, 4 }, deleteOnly.Operations.Select(item => item.Revision));

        Task<ListRecordBatchResult> Write(ListActor actor, long schema, ListRecordBatchOperation[] operations) =>
            batch.ApplyRecordBatchAsync(actor, workspace, list.Id, new(schema, operations));

        Task<CreateRecordResult> CreateAsync(Guid listId, string name, Guid? targetId = null)
        {
            var values = new JsonObject { [title.Id.ToString("D")] = name };
            if (targetId is { } id) values[reference.Id.ToString("D")] = id.ToString("D");
            return engine.CreateRecordAsync(admin, workspace, listId, new(Guid.NewGuid(), 1, values));
        }
    }

    public static async Task VerifyFailureAndConcurrencyAsync(IListEngine engine, Guid workspace, ListActor admin,
        Func<ListLimits, IInterceptor[], IListEngine> createEngine, Func<Task<(long Bytes, long Audits)>> ledger)
    {
        var title = new ListField(Guid.NewGuid(), "Title", ListFieldType.Text);
        var extra = new ListField(Guid.NewGuid(), "Extra", ListFieldType.Text);
        var list = await engine.CreateListAsync(admin, workspace, new(Guid.NewGuid(), "Rows", [title, extra]));
        var first = await engine.CreateRecordAsync(admin, workspace, list.Id, new(Guid.NewGuid(), 1, []));
        var second = await engine.CreateRecordAsync(admin, workspace, list.Id, new(Guid.NewGuid(), 1, []));
        var probe = await engine.CreateRecordAsync(admin, workspace, list.Id, new(Guid.NewGuid(), 1, []));
        var patch = Patch(first.Id, title.Id, "batch");
        var delete = Delete(second.Id);
        var request = new ListRecordBatchRequest(1, [patch, delete]);
        var beforeProbe = await ledger();
        await engine.UpdateRecordAsync(admin, workspace, list.Id, probe.Id, new(1, 1, patch.Changes!));
        var baseline = await ledger();
        var feed = (IListChangeFeed)engine;
        var checkpoint = (await feed.ReadListChangesAsync(admin, workspace, list.Id)).Checkpoint;

        var limited = createEngine(new ListLimits { MaxAuditEvents = baseline.Audits + 1 }, []);
        await Failure(ListFailure.Limit, () => Write(limited, request));
        var storage = createEngine(new ListLimits { MaxWorkspaceBytes = 2 * baseline.Bytes - beforeProbe.Bytes }, []);
        await Failure(ListFailure.Limit, () => Write(storage, request));
        var fault = new BatchInterceptor(first.Id, title.Id, extra.Id) { CorruptDeleteAudit = true };
        var intercepted = createEngine(new ListLimits(), [fault]);
        await Failure(ListFailure.Unavailable, () => Write(intercepted, request));
        Assert.Equal(1, fault.Patches);
        Assert.Equal(1, fault.Deletes);
        Assert.Equal(baseline, await ledger());
        Assert.Empty((await feed.ReadListChangesAsync(admin, workspace, list.Id, checkpoint)).Changes);
        Assert.Equal(1, (await engine.GetRecordAsync(admin, workspace, list.Id, first.Id)).Revision);
        Assert.Equal(1, (await engine.GetRecordAsync(admin, workspace, list.Id, second.Id)).Revision);
        Assert.Empty((await ((IListRecordHistory)engine).GetDeletedRecordsAsync(admin, workspace, list.Id)).Records);

        fault.CorruptDeleteAudit = false;
        var race = await Task.WhenAll(TryWrite(async () => await Write(intercepted, request)),
            TryWrite(async () => await engine.UpdateRecordAsync(admin, workspace, list.Id, second.Id,
                new(1, 1, [new(title.Id, JsonValue.Create("single"))]))));
        Assert.Single(race, success => success);
        if (race[0])
        {
            var record = await engine.GetRecordAsync(admin, workspace, list.Id, first.Id);
            Assert.Equal("intercepted", record.Values[extra.Id.ToString("D")]!.GetValue<string>());
            var audit = Assert.Single(await engine.GetAuditAsync(admin, workspace),
                item => item.RecordId == first.Id && item.Action == "record.update");
            Assert.Equal(new[] { title.Id, extra.Id }.Order(), audit.FieldIds.Order());
            Assert.Equal(2, (await ledger()).Audits - baseline.Audits);
        }
        else
        {
            Assert.Equal(1, (await engine.GetRecordAsync(admin, workspace, list.Id, first.Id)).Revision);
            Assert.Equal(1, (await ledger()).Audits - baseline.Audits);
            await Write(intercepted, new(1, [patch, delete with { ExpectedRevision = 2 }]));
            var record = await engine.GetRecordAsync(admin, workspace, list.Id, first.Id);
            Assert.Equal("intercepted", record.Values[extra.Id.ToString("D")]!.GetValue<string>());
        }

        Task<ListRecordBatchResult> Write(IListEngine provider, ListRecordBatchRequest value) =>
            ((IListRecordBatchMutations)provider).ApplyRecordBatchAsync(admin, workspace, list.Id, value);

        static async Task<bool> TryWrite(Func<Task> write)
        {
            try { await write(); return true; }
            catch (ListException exception) when (exception.Failure is ListFailure.Conflict or ListFailure.NotFound)
            { return false; }
        }
    }

    private static ListRecordBatchOperation Patch(Guid record, Guid field, string value) =>
        new(record, 1, ListRecordBatchOperationKind.Patch, [new(field, JsonValue.Create(value))]);

    private static ListRecordBatchOperation Delete(Guid record) => new(record, 1, ListRecordBatchOperationKind.Delete);

    private static async Task Failure(ListFailure failure, Func<Task> operation) =>
        Assert.Equal(failure, (await Assert.ThrowsAsync<ListException>(operation)).Failure);

    private sealed class BatchInterceptor(Guid first, Guid title, Guid extra) : SaveChangesInterceptor
    {
        public bool CorruptDeleteAudit { get; set; }
        public int Patches { get; private set; }
        public int Deletes { get; private set; }

        public override ValueTask<InterceptionResult<int>> SavingChangesAsync(DbContextEventData eventData,
            InterceptionResult<int> result, CancellationToken cancellationToken = default)
        {
            foreach (var entry in eventData.Context!.ChangeTracker.Entries())
            {
                if (entry.Metadata.ClrType.Name == "RecordRow" && entry.State == EntityState.Modified &&
                    entry.Property("RecordId").CurrentValue is Guid id && id == first)
                {
                    Patches++;
                    entry.Property("ValuesJson").CurrentValue = new JsonObject
                    {
                        [title.ToString("D")] = "batch", [extra.ToString("D")] = "intercepted"
                    }.ToJsonString();
                }
                if (entry.Metadata.ClrType.Name == "AuditEventRow" && entry.State == EntityState.Added &&
                    entry.Property("Action").CurrentValue is "record.delete")
                {
                    Deletes++;
                    if (CorruptDeleteAudit) entry.Property("Action").CurrentValue = "record.update";
                }
            }
            return ValueTask.FromResult(result);
        }
    }
}
