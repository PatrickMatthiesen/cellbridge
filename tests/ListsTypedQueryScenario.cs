using System.Reflection;
using System.Text.Json.Nodes;
using CellBridge.Lists;
using Microsoft.EntityFrameworkCore;
using Xunit;

namespace CellBridge.Lists.Tests;

internal sealed class ListsTypedQueryScenario
{
    private readonly ListField _money = new(Guid.NewGuid(), "Amount", ListFieldType.Money, CurrencyCode: "USD");
    private readonly ListField _percentage = new(Guid.NewGuid(), "Percentage", ListFieldType.Percentage);
    private readonly ListField _duration = new(Guid.NewGuid(), "Seconds", ListFieldType.Duration);
    private readonly ListField _location = new(Guid.NewGuid(), "Coordinates", ListFieldType.Location);
    private readonly ListField _choice = new(Guid.NewGuid(), "Choices", ListFieldType.MultipleChoice,
        Choices: [new("a", "A"), new("b", "B")], MaxSelections: 2);
    private readonly ListField _person = new(Guid.NewGuid(), "Person", ListFieldType.Person);
    private readonly ListField _group = new(Guid.NewGuid(), "Group", ListFieldType.Group);
    private readonly ListField _url = new(Guid.NewGuid(), "Site", ListFieldType.Url);

    private ListField[] Fields => [_money, _percentage, _duration, _location, _choice, _person, _group, _url];

    internal string QuerySql(DbContext db, Guid? anchor)
    {
        var list = new ListDefinition(Guid.NewGuid(), Guid.NewGuid(), "Typed fields", 1, Fields);
        var query = new ListQuery(
            Filters: [new(_choice.Id, FilterOperator.NotEqual), new(_location.Id, FilterOperator.Equal),
                new(_money.Id, FilterOperator.GreaterThan, JsonValue.Create(-7)), new(_person.Id, FilterOperator.Equal, JsonValue.Create("user:1"))],
            AfterRecordId: anchor, Limit: 2,
            SortFields: [new(_percentage.Id), new(_duration.Id, Descending: true), new(_group.Id)]);
        ListValidation.ValidateQuery(list, query, new());
        var context = db.GetType();
        var engine = context.Assembly.GetType(context.Namespace + ".EfListEngine", throwOnError: true)!;
        // Translate the same expression used by QueryAsync without opening a connection.
        var compose = engine.GetMethod("ComposeRecordPage", BindingFlags.Static | BindingFlags.NonPublic)!;
        return ((IQueryable)compose.Invoke(null, [db, list.WorkspaceId, list.Id, list, query])!).ToQueryString();
    }

    internal async Task VerifyAsync(IListEngine engine, ListActor actor, Guid workspace)
    {
        var list = await engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Typed fields", Fields));
        Assert.Equal("USD", list.Fields.Single(field => field.Id == _money.Id).CurrencyCode);
        Assert.Equal(2, list.Fields.Single(field => field.Id == _choice.Id).MaxSelections);
        var records = new List<ListRecord>();
        await Add(new()); // Missing
        await Add(new() { [_choice.Id.ToString()] = null, [_location.Id.ToString()] = null });
        await Add(new() { [_choice.Id.ToString()] = new JsonArray() });
        await Add(Values("9999999999999999999999999999", 100, 922337203685, "user:😀", "[]"));
        await Add(Values("-1e-12", 8.9m, 12, "user:\uE000", """["b","a"]"""));
        await Add(Values("1e-12", 9.1m, 100, "User:1", """["a"]"""));
        await Add(Values("-0e-20000", 9.1m, 2, "user:1", """["b"]"""));

        var record = records[4];
        Assert.Equal(["a", "b"], record.Values[_choice.Id.ToString()]!.AsArray().Select(value => value!.GetValue<string>()));
        Assert.Equal(0m, record.Values[_location.Id.ToString()]!["longitude"]!.GetValue<decimal>());
        var retry = (JsonObject)record.Values.DeepClone();
        retry[_choice.Id.ToString()] = JsonNode.Parse("""["b","a"]""");
        retry[_location.Id.ToString()] = JsonNode.Parse("""{"latitude":1e0,"longitude":0e0}""");
        Assert.True((await engine.CreateRecordAsync(actor, workspace, list.Id, new(record.Id, 1, retry))).Replayed);

        var updated = await engine.UpdateRecordAsync(actor, workspace, list.Id, record.Id,
            new(1, 1, [new(_choice.Id, JsonNode.Parse("""["b","a"]""")), new(_location.Id, retry[_location.Id.ToString()])]));
        Assert.Equal(["a", "b"], updated.Values[_choice.Id.ToString()]!.AsArray().Select(value => value!.GetValue<string>()));
        records[4] = updated;

        foreach (var field in new[] { _money, _percentage, _duration, _person, _group, _url })
        {
            await AssertPages(new(SortFieldId: field.Id, Limit: 1));
            await AssertPages(new([new(field.Id, FilterOperator.NotEqual, records[5].Values[field.Id.ToString()])],
                SortFieldId: field.Id, Descending: true, Limit: 1));
        }
        await AssertPages(new([new(_money.Id, FilterOperator.GreaterThan, JsonNode.Parse("-1e-12")),
            new(_percentage.Id, FilterOperator.LessThan, JsonValue.Create(100)),
            new(_duration.Id, FilterOperator.GreaterOrEqual, JsonValue.Create(2))],
            Limit: 1, SortFields: [new(_percentage.Id), new(_duration.Id, Descending: true)]));
        await AssertPages(new([new(_choice.Id, FilterOperator.NotEqual), new(_location.Id, FilterOperator.Equal)], Limit: 1));
        await AssertPages(new([new(_choice.Id, FilterOperator.Equal), new(_location.Id, FilterOperator.NotEqual)],
            Limit: 1, FilterMode: ListFilterMode.Any));
        await AssertPages(new([new(_location.Id, FilterOperator.NotEqual)], Limit: 1));
        var rejected = await Assert.ThrowsAsync<ListException>(() => engine.QueryAsync(actor, workspace, list.Id,
            new(SortFieldId: _location.Id)));
        Assert.Equal(ListFailure.Validation, rejected.Failure);

        var changed = list.Fields.Select(field => field.Id == _money.Id ? field with { CurrencyCode = "GBP" } : field).ToArray();
        var schemaFailure = await Assert.ThrowsAsync<ListException>(() => engine.PublishSchemaAsync(actor, workspace, list.Id,
            new(1, list.Name, changed)));
        Assert.Equal(ListFailure.Validation, schemaFailure.Failure);
        var extra = new ListField(Guid.NewGuid(), "Destination", ListFieldType.Location);
        list = await engine.PublishSchemaAsync(actor, workspace, list.Id, new(1, list.Name, [.. list.Fields, extra]));
        Assert.Equal(2, list.SchemaVersion);
        await AssertPages(new([new(extra.Id, FilterOperator.Equal)], Limit: 2));

        async Task Add(JsonObject values)
        {
            var id = Guid.NewGuid();
            await engine.CreateRecordAsync(actor, workspace, list.Id, new(id, 1, values));
            records.Add(await engine.GetRecordAsync(actor, workspace, list.Id, id));
        }

        async Task AssertPages(ListQuery query)
        {
            var expected = ListQueryEvaluator.Query(list, records, query with { Limit = 100 }, new()).Records;
            var actual = new List<Guid>();
            for (var index = 0; index <= records.Count; index++)
            {
                var page = await engine.QueryAsync(actor, workspace, list.Id, query);
                actual.AddRange(page.Records.Select(row => row.Id));
                if (page.NextRecordId is not { } cursor) break;
                Assert.NotEqual(query.AfterRecordId, cursor);
                query = query with { AfterRecordId = cursor };
            }
            Assert.Equal(expected.Select(row => row.Id), actual);
        }
    }

    internal static async Task VerifyResourceLinksAsync(IListEngine engine, ListActor admin, Guid workspace)
    {
        var links = Assert.IsAssignableFrom<IListResourceLinks>(engine);
        var reader = new ListActor("test:reader:" + Guid.NewGuid(), "test:tenant");
        var document = new ListField(Guid.NewGuid(), "Supporting document", ListFieldType.Document);
        var note = new ListField(Guid.NewGuid(), "Supporting note", ListFieldType.Note);
        var other = new ListField(Guid.NewGuid(), "Other", ListFieldType.Text);
        var list = await engine.CreateListAsync(admin, workspace, new(Guid.NewGuid(), "Sources", [document, note, other]));
        var foreign = await engine.CreateListAsync(admin, workspace, new(Guid.NewGuid(), "Other sources", [document, note]));
        await engine.SetMembershipAsync(admin, workspace, reader.Subject, true, false, false);

        var id = Guid.Parse("abcdef01-2345-6789-abcd-ef0123456789");
        var alternate = Guid.Parse("abcdef02-2345-6789-abcd-ef0123456789");
        var source = await Add(list.Id, id, id);
        var second = await Add(list.Id, alternate, alternate);
        var empty = await Add(list.Id, null, null);
        var deleted = await Add(list.Id, alternate, alternate);
        await engine.DeleteRecordAsync(admin, workspace, list.Id, deleted, 1);
        var foreignRecord = await Add(foreign.Id, Guid.NewGuid(), Guid.NewGuid());

        var docLookup = new ReferenceLookup(source, document.Id);
        var noteLookup = new ReferenceLookup(source, note.Id);
        var lookups = new[] { docLookup, noteLookup, new ReferenceLookup(empty, note.Id),
            new ReferenceLookup(deleted, document.Id), new ReferenceLookup(foreignRecord, document.Id), docLookup };
        var scope = new ListResourceLinkScope(reader, workspace, list.Id);
        var docTarget = new ListResourceLinkTarget(ListFieldType.Document, id);
        var noteTarget = new ListResourceLinkTarget(ListFieldType.Note, id);
        var resolver = new ResourceResolver((actual, targets, _) =>
        {
            Assert.Equal(scope, actual);
            Assert.Equal(2, targets.Count);
            Assert.Contains(docTarget, targets);
            Assert.Contains(noteTarget, targets);
            return ValueTask.FromResult<IReadOnlyList<ListResourceLinkLabel>>(
                [new(scope, docTarget, "Authorized document"), new(scope, noteTarget, "Authorized note")]);
        });

        await DeniedAsync();
        await engine.SetListGrantAsync(admin, workspace, list.Id, reader.Subject, ListAccess.Read);
        var response = await links.ResolveResourceLinksAsync(reader, workspace, list.Id, lookups, resolver);
        Assert.Equal(lookups, response.Select(item => new ReferenceLookup(item.RecordId, item.FieldId)));
        Assert.Equal(new string?[] { "Authorized document", "Authorized note", null, null, null, "Authorized document" },
            response.Select(item => item.Label));
        Assert.Equal(1, resolver.Calls);
        Assert.All(await links.ResolveResourceLinksAsync(reader, workspace, list.Id, lookups, null), item => Assert.Null(item.Label));

        var wrongField = await Assert.ThrowsAsync<ListException>(() => links.ResolveResourceLinksAsync(reader, workspace,
            list.Id, [docLookup, new(source, other.Id)], resolver));
        Assert.Equal(ListFailure.Validation, wrongField.Failure);
        var limit = await Assert.ThrowsAsync<ListException>(() => links.ResolveResourceLinksAsync(reader, workspace,
            list.Id, Enumerable.Repeat(docLookup, new ListLimits().MaxReferenceResolutions + 1).ToArray(), resolver));
        Assert.Equal(ListFailure.Limit, limit.Failure);
        Assert.Equal(1, resolver.Calls);

        var partial = new ResourceResolver((_, _, _) => ValueTask.FromResult<IReadOnlyList<ListResourceLinkLabel>>(
            [new(scope, docTarget, "Visible"),
            new(scope with { Actor = reader with { TenantId = "foreign" } }, noteTarget, "Foreign tenant"),
            new(scope with { Actor = new("test:other", reader.TenantId) }, noteTarget, "Foreign actor"),
            new(scope with { WorkspaceId = Guid.NewGuid() }, noteTarget, "Foreign workspace"),
            new(scope with { ListId = foreign.Id }, noteTarget, "Foreign list"),
            new(scope, noteTarget with { ResourceId = alternate }, "Unrequested target")]));
        var partialResult = await links.ResolveResourceLinksAsync(reader, workspace, list.Id, [docLookup, noteLookup], partial);
        Assert.Equal(new string?[] { "Visible", null }, partialResult.Select(item => item.Label));
        var duplicate = new ResourceResolver((_, _, _) => ValueTask.FromResult<IReadOnlyList<ListResourceLinkLabel>>(
            [new(scope, docTarget, "First"), new(scope, docTarget, "Second"), new(scope, noteTarget, new string('n', 513))]));
        Assert.All(await links.ResolveResourceLinksAsync(reader, workspace, list.Id, [docLookup, noteLookup], duplicate),
            item => Assert.Null(item.Label));

        foreach (var field in new[] { document, note })
        {
            var value = JsonValue.Create(id.ToString("D"));
            var equality = await engine.QueryAsync(reader, workspace, list.Id, new([new(field.Id, FilterOperator.Equal, value)]));
            Assert.Equal(source, Assert.Single(equality.Records).Id);
            var nulls = await engine.QueryAsync(reader, workspace, list.Id, new([new(field.Id, FilterOperator.Equal)]));
            Assert.Equal(empty, Assert.Single(nulls.Records).Id);
            var first = await engine.QueryAsync(reader, workspace, list.Id, new(SortFieldId: field.Id, Limit: 1));
            Assert.Equal(empty, Assert.Single(first.Records).Id);
            var next = await engine.QueryAsync(reader, workspace, list.Id, new(SortFieldId: field.Id, AfterRecordId: first.NextRecordId, Limit: 1));
            Assert.Equal(source, Assert.Single(next.Records).Id);
            var last = await engine.QueryAsync(reader, workspace, list.Id, new(SortFieldId: field.Id, AfterRecordId: next.NextRecordId, Limit: 1));
            Assert.Equal(second, Assert.Single(last.Records).Id);
        }

        var changing = new ResourceResolver(async (_, _, ct) =>
        {
            await engine.UpdateRecordAsync(admin, workspace, list.Id, source,
                new(1, 1, [new(document.Id, JsonValue.Create(alternate.ToString("D")))]), ct);
            return [new(scope, docTarget, "Old link"), new(scope, noteTarget, "Unchanged link")];
        });
        var changed = await links.ResolveResourceLinksAsync(reader, workspace, list.Id, [docLookup, noteLookup], changing);
        Assert.Equal(new string?[] { null, "Unchanged link" }, changed.Select(item => item.Label));

        var revoking = new ResourceResolver(async (_, _, ct) =>
        {
            await engine.SetListGrantAsync(admin, workspace, list.Id, reader.Subject, ListAccess.None, ct);
            return [new(scope, noteTarget, "Revoked source")];
        });
        var revoked = await Assert.ThrowsAsync<ListException>(() =>
            links.ResolveResourceLinksAsync(reader, workspace, list.Id, [noteLookup], revoking));
        Assert.Equal(ListFailure.NotFound, revoked.Failure);
        Assert.Equal(1, revoking.Calls);
        await DeniedAsync();

        async Task DeniedAsync()
        {
            var previousCalls = resolver.Calls;
            var failure = await Assert.ThrowsAsync<ListException>(() =>
                links.ResolveResourceLinksAsync(reader, workspace, list.Id, lookups, resolver));
            Assert.Equal(ListFailure.NotFound, failure.Failure);
            Assert.Equal(previousCalls, resolver.Calls);
        }

        async Task<Guid> Add(Guid listId, Guid? doc, Guid? memo)
        {
            var recordId = Guid.NewGuid();
            await engine.CreateRecordAsync(admin, workspace, listId, new(recordId, 1, new()
            {
                [document.Id.ToString("D")] = doc?.ToString("D"),
                [note.Id.ToString("D")] = memo?.ToString("D")
            }));
            return recordId;
        }
    }

    private sealed class ResourceResolver(
        Func<ListResourceLinkScope, IReadOnlyList<ListResourceLinkTarget>, CancellationToken,
            ValueTask<IReadOnlyList<ListResourceLinkLabel>>> resolve) : IListResourceLinkResolver
    {
        public int Calls { get; private set; }

        public ValueTask<IReadOnlyList<ListResourceLinkLabel>> ResolveAsync(ListResourceLinkScope scope,
            IReadOnlyList<ListResourceLinkTarget> targets, CancellationToken ct = default)
        {
            Calls++;
            return resolve(scope, targets, ct);
        }
    }

    private JsonObject Values(string money, decimal percentage, long duration, string principal, string choices) => new()
    {
        [_money.Id.ToString()] = JsonNode.Parse(money),
        [_percentage.Id.ToString()] = percentage,
        [_duration.Id.ToString()] = duration,
        [_choice.Id.ToString()] = JsonNode.Parse(choices),
        [_location.Id.ToString()] = JsonNode.Parse("""{"longitude":-0e-20000,"latitude":1.00}"""),
        [_person.Id.ToString()] = principal,
        [_group.Id.ToString()] = principal,
        [_url.Id.ToString()] = "https://example.test/" + duration.ToString(System.Globalization.CultureInfo.InvariantCulture)
    };
}
