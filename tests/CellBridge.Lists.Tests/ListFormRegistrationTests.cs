namespace CellBridge.Lists.Tests;

public sealed class ListFormRegistrationTests
{
    [Fact]
    public void Registration_rejects_duplicate_versions_and_fields()
    {
        var field = new ListFormField(Guid.NewGuid());
        var definition = new ListFormDefinition("tenant-a", Guid.NewGuid(), Guid.NewGuid(), Guid.NewGuid(), 1, 1, [field]);

        _ = new ListForms([definition, definition with { Version = 2 }, definition with { TenantId = "tenant-b" }]);
        Assert.Equal(ListFailure.Validation, Assert.Throws<ListException>(() => new ListForms([definition, definition])).Failure);
        Assert.Equal(ListFailure.Validation, Assert.Throws<ListException>(() => new ListForms(
            [definition with { Fields = [field, field] }])).Failure);
        Assert.Equal(ListFailure.Validation, Assert.Throws<ListException>(() => new ListForms(
            [definition with { SchemaVersion = 0 }])).Failure);
    }

    [Fact]
    public async Task Tenant_must_match_exactly_and_null_is_not_a_wildcard()
    {
        var definition = new ListFormDefinition(null, Guid.NewGuid(), Guid.NewGuid(), Guid.NewGuid(), 1, 1, []);
        var registry = new ListForms([definition]);
        var actor = new ListActor("issuer:subject", "tenant");

        // A scope miss precedes any engine lookup.
        var error = await Assert.ThrowsAsync<ListException>(() =>
            registry.GetAsync(null!, actor, definition.WorkspaceId, definition.ListId, definition.Id, definition.Version));
        Assert.Equal(ListFailure.NotFound, error.Failure);
    }
}
