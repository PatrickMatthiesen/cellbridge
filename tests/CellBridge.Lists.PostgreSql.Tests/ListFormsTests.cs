using System.Text.Json.Nodes;

namespace CellBridge.Lists.PostgreSql.Tests;

[Collection("lists-postgresql")]
public sealed class ListFormsTests(ListDatabaseFixture database)
{
    [PostgreSqlFact]
    public async Task Forms_keep_the_registered_field_order_use_schema_defaults_and_return_normal_receipts()
    {
        var engine = database.Engine;
        var actor = database.AdminActor;
        var workspace = await database.NewWorkspaceAsync("List form defaults");
        var summary = new ListField(Guid.NewGuid(), "Summary", ListFieldType.Text, Required: true);
        var hidden = new ListField(Guid.NewGuid(), "Internal status", ListFieldType.Text, Required: true,
            Display: new(Hidden: true), DefaultValue: JsonValue.Create("internal"));
        var initial = new ListField(Guid.NewGuid(), "Options", ListFieldType.MultipleChoice,
            Choices: [new("standard", "Standard"), new("extra", "Extra")],
            DefaultValue: new JsonArray(JsonValue.Create("standard")));
        var notes = new ListField(Guid.NewGuid(), "Notes", ListFieldType.Text);
        var schema = await engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Requests", [summary, hidden, initial, notes]));
        var formId = Guid.NewGuid();
        ListFormField[] fields = [new(initial.Id, ShowDefault: true), new(summary.Id, "Request"),
            new(notes.Id, HelpText: "Include context", Required: true)];
        var forms = new ListForms([new(null, workspace, schema.Id, formId, 1, 1, fields)]);
        fields[0] = new(hidden.Id);

        var form = await ReadForm();
        Assert.Equal(new[] { initial.Id, summary.Id, notes.Id }, form.Fields.Select(field => field.FieldId));
        Assert.Equal("Request", form.Fields[1].Label);
        Assert.True(form.Fields[1].Required);
        Assert.True(form.Fields[2].Required);
        Assert.Equal("Include context", form.Fields[2].HelpText);
        Assert.Equal("standard", (string?)form.Fields[0].InitialValue![0]);
        form.Fields[0].InitialValue![0] = "changed";
        Assert.Equal("standard", (string?)(await ReadForm()).Fields[0].InitialValue![0]);

        var id = Guid.NewGuid();
        var values = new JsonObject { [summary.Id.ToString()] = "Request", [notes.Id.ToString()] = "Context" };
        var request = new SubmitListFormRequest(id, 1, values);
        JsonObject missingNotes = new() { [summary.Id.ToString()] = "Request" };
        await Fails(ListFailure.Validation, () => Submit(request with { Values = missingNotes }));
        missingNotes[notes.Id.ToString()] = null;
        await Fails(ListFailure.Validation, () => Submit(request with { Values = missingNotes }));
        values[hidden.Id.ToString()] = "different";
        await Fails(ListFailure.Validation, () => Submit(request));
        values.Remove(hidden.Id.ToString());
        await Fails(ListFailure.Conflict, () => Submit(request with { SchemaVersion = 2 }));
        await Fails(ListFailure.NotFound, () => engine.GetRecordAsync(actor, workspace, schema.Id, id));

        var receipt = await Submit(request);
        Assert.Equal(id, receipt.Id);
        Assert.False(receipt.Replayed);
        Assert.Equal(receipt with { Replayed = true }, await Submit(request));
        var record = await engine.GetRecordAsync(actor, workspace, schema.Id, id);
        Assert.Equal("internal", (string?)record.Values[hidden.Id.ToString()]);
        Assert.Equal("standard", (string?)record.Values[initial.Id.ToString()]![0]);
        Assert.Equal(2, values.Count);
        values[notes.Id.ToString()] = "Changed";
        await Fails(ListFailure.Conflict, () => Submit(request));

        await engine.PublishSchemaAsync(actor, workspace, schema.Id, new(1, schema.Name, schema.Fields));
        await Fails(ListFailure.Conflict, () => ReadForm());
        values[notes.Id.ToString()] = "Context";
        await Fails(ListFailure.Conflict, () => Submit(request));

        Task<ListForm> ReadForm() => forms.GetAsync(engine, actor, workspace, schema.Id, formId, 1);
        Task<CreateRecordResult> Submit(SubmitListFormRequest body) =>
            forms.SubmitAsync(engine, actor, workspace, schema.Id, formId, 1, body);
    }

    [PostgreSqlFact]
    public async Task Forms_require_read_and_write_and_leave_new_reference_assignments_to_the_engine()
    {
        var engine = database.Engine;
        var admin = database.AdminActor;
        var actor = new ListActor("test:contributor", "tenant-a");
        var workspace = await database.NewWorkspaceAsync("List form permissions");
        var targets = await engine.CreateListAsync(admin, workspace, new(Guid.NewGuid(), "Targets", []));
        var target = await engine.CreateRecordAsync(admin, workspace, targets.Id, new(Guid.NewGuid(), 1, []));
        var reference = new ListField(Guid.NewGuid(), "Target", ListFieldType.Reference, ReferenceListId: targets.Id);
        var source = await engine.CreateListAsync(admin, workspace, new(Guid.NewGuid(), "Source", [reference]));
        var formId = Guid.NewGuid();
        var forms = new ListForms([new(actor.TenantId, workspace, source.Id, formId, 1, 1, [new(reference.Id)])]);
        var submission = new SubmitListFormRequest(Guid.NewGuid(), 1,
            new() { [reference.Id.ToString()] = target.Id.ToString() });
        await engine.SetMembershipAsync(admin, workspace, actor.Subject, member: true, canCreateLists: false, canManageGrants: false);
        foreach (var access in new[] { ListAccess.Read, ListAccess.Write })
        {
            await engine.SetListGrantAsync(admin, workspace, source.Id, actor.Subject, access);
            await Fails(ListFailure.NotFound, () => ReadForm(actor));
            await Fails(ListFailure.NotFound, () => Submit(actor, submission));
        }

        await engine.SetListGrantAsync(admin, workspace, source.Id, actor.Subject, ListAccess.Read | ListAccess.Write);
        await Fails(ListFailure.NotFound, () => ReadForm(actor with { TenantId = "tenant-b" }));
        await Fails(ListFailure.NotFound, () => Submit(actor with { TenantId = "tenant-b" }, submission));
        Assert.Single((await ReadForm(actor)).Fields);
        await Fails(ListFailure.NotFound, () => Submit(actor, submission));

        await engine.SetListGrantAsync(admin, workspace, targets.Id, actor.Subject, ListAccess.Read);
        var receipt = await Submit(actor, submission);
        await engine.SetListGrantAsync(admin, workspace, targets.Id, actor.Subject, ListAccess.None);
        await Fails(ListFailure.NotFound, () => Submit(actor, submission with { Id = Guid.NewGuid() }));
        Assert.Equal(receipt with { Replayed = true }, await Submit(actor, submission));
        await engine.SetListGrantAsync(admin, workspace, source.Id, actor.Subject, ListAccess.Write);
        await Fails(ListFailure.NotFound, () => ReadForm(actor));
        await Fails(ListFailure.NotFound, () => Submit(actor, submission));

        Task<ListForm> ReadForm(ListActor asActor) => forms.GetAsync(engine, asActor, workspace, source.Id, formId, 1);
        Task<CreateRecordResult> Submit(ListActor asActor, SubmitListFormRequest body) =>
            forms.SubmitAsync(engine, asActor, workspace, source.Id, formId, 1, body);
    }

    [PostgreSqlFact]
    public async Task Invalid_form_definitions_fail_closed_without_exposing_hidden_schema_metadata()
    {
        var engine = database.Engine;
        var actor = database.AdminActor;
        var workspace = await database.NewWorkspaceAsync("List form configuration");
        var hidden = new ListField(Guid.NewGuid(), "Private", ListFieldType.Text, Required: true, Display: new(Hidden: true));
        var readOnly = new ListField(Guid.NewGuid(), "Calculated by host", ListFieldType.Text, Display: new(ReadOnly: true));
        var schema = await engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Source", [hidden, readOnly]));
        var formId = Guid.NewGuid();
        foreach (ListFormField[] fields in new ListFormField[][] { [], [new(hidden.Id)], [new(readOnly.Id)], [new(Guid.NewGuid())] })
        {
            var forms = new ListForms([new(null, workspace, schema.Id, formId, 1, 1, fields)]);
            var error = await Assert.ThrowsAsync<ListException>(() => forms.GetAsync(engine, actor, workspace, schema.Id, formId, 1));
            Assert.Equal(ListFailure.Conflict, error.Failure);
            Assert.DoesNotContain(hidden.Id.ToString(), error.Message);
            Assert.DoesNotContain(hidden.Name, error.Message);
            await Fails(ListFailure.Conflict, () =>
                forms.SubmitAsync(engine, actor, workspace, schema.Id, formId, 1, new(Guid.NewGuid(), 1, [])));
        }
        Assert.Empty((await engine.QueryAsync(actor, workspace, schema.Id, new())).Records);
    }

    private static async Task Fails(ListFailure failure, Func<Task> action) =>
        Assert.Equal(failure, (await Assert.ThrowsAsync<ListException>(action)).Failure);
}
