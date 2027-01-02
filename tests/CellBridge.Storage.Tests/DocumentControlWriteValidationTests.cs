using System.Collections.Immutable;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.Storage.Tests;

public sealed class DocumentControlWriteValidationTests
{
    private const string Locked = "FileAlreadyLockedOnServer";
    private const string Unauthorized = "FileUnauthorizedAccess";
    private const string InvalidSession = "InvalidCoauthSession";
    private const string LockId = "a1111111-1111-1111-1111-111111111111";
    private const string OtherLockId = "other-lock";
    private static readonly DateTime Now = new(2026, 8, 24, 12, 0, 0, DateTimeKind.Utc);
    private static readonly Guid Client = Guid.Parse("22222222-2222-2222-2222-222222222222");
    private static readonly Guid OtherClient = Guid.Parse("33333333-3333-3333-3333-333333333333");
    private static readonly CellBridgeActor Other = new(new("tests:other", "other", "Other writer"));

    [Theory]
    [InlineData(null, null)]
    [InlineData("ExclusiveLockID", InvalidSession)]
    [InlineData("SchemaLockID", InvalidSession)]
    [InlineData("BypassLockID", null)]
    public async Task UnlockedWriteRejectsStaleExplicitLockIds(string? attribute, string? expected)
    {
        var current = await ReadControlAsync();
        var attrs = attribute is null ? Attributes() : Attributes((attribute, LockId));

        AssertParity(current, attrs, expected);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task HostLockBlocksCellWritesUntilExpiry(bool expired)
    {
        var current = await ReadControlAsync(CoordinationState.Empty with
        {
            HostLock = new(LockId, TestActor.Value.Identity.Subject, expired ? Now : Now.AddMinutes(1)),
        });

        AssertParity(current, Attributes(("BypassLockID", LockId)), expired ? null : Locked);
        AssertParity(current, Attributes(("SchemaLockID", LockId)), expired ? InvalidSession : Locked);
    }

    [Theory]
    [InlineData(false, InvalidSession)]
    [InlineData(true, Unauthorized)]
    public async Task ActiveLeaseRequiresOwnerAndMatchingLockClaims(bool schema, string clientMismatchError)
    {
        var current = await ReadControlAsync(Coordination(schema, Lease(schema, Client, TestActor.Value, Now.AddMinutes(1))));
        var key = schema ? "SchemaLockID" : "ExclusiveLockID";
        var formattedLockId = Guid.Parse(LockId).ToString("N");

        AssertParity(current, Attributes(), Locked);
        AssertParity(current, Attributes((key, formattedLockId)), null);
        AssertParity(current, Attributes((key, OtherLockId)), Locked);
        AssertParity(current, Attributes(("BypassLockID", formattedLockId)), null);
        AssertParity(current, Attributes(("BypassLockID", OtherLockId)), Locked);
        AssertParity(current, Attributes((key, LockId), ("BypassLockID", OtherLockId)), Locked);
        AssertParity(current, Attributes((key, OtherLockId), ("BypassLockID", LockId)), Locked);
        AssertParity(current, Attributes((key, LockId), ("BypassLockID", formattedLockId), ("ClientID", Client.ToString("B"))), null);
        AssertParity(current, Attributes((key, LockId), ("ClientID", OtherClient.ToString())), clientMismatchError);
        AssertParity(current, Attributes((key, LockId), ("ClientID", Client.ToString())), Unauthorized, Other);
        AssertParity(current, Attributes((key, OtherLockId), ("ClientID", OtherClient.ToString())), Unauthorized, Other);
        AssertParity(current, Attributes((key, OtherLockId), ("ClientID", OtherClient.ToString())), schema ? Unauthorized : Locked);

        var hostLocked = current with { Coordination = current.Coordination with
        {
            HostLock = new("host-token", TestActor.Value.Identity.Subject, Now.AddMinutes(1)),
        } };
        AssertParity(hostLocked, Attributes((key, LockId)), Locked);
        AssertParity(hostLocked, Attributes((key, LockId)), Unauthorized, Other);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task LeaseExpiresAtTheValidationInstant(bool schema)
    {
        var current = await ReadControlAsync(Coordination(schema, Lease(schema, Client, TestActor.Value, Now)));
        var key = schema ? "SchemaLockID" : "ExclusiveLockID";

        AssertParity(current, Attributes(), null, Other);
        AssertParity(current, Attributes((key, LockId), ("ClientID", Client.ToString())), InvalidSession, Other);
        AssertParity(current, Attributes(("BypassLockID", LockId)), null, Other);
    }

    [Fact]
    public async Task SchemaWriteRequiresAnActiveClientOfTheAdmittedSubject()
    {
        var expiredClient = Guid.NewGuid();
        var current = await ReadControlAsync(CoordinationState.Empty with
        {
            SchemaId = LockId,
            SchemaOwners = [Lease(true, expiredClient, TestActor.Value, Now),
                Lease(true, OtherClient, Other, Now.AddMinutes(1)), Lease(true, Client, TestActor.Value, Now.AddMinutes(1))],
        });

        AssertParity(current, Attributes(("SchemaLockID", LockId), ("ClientID", expiredClient.ToString())), Unauthorized);
        AssertParity(current, Attributes(("SchemaLockID", LockId), ("ClientID", OtherClient.ToString())), Unauthorized);
        AssertParity(current, Attributes(("SchemaLockID", LockId), ("ClientID", Client.ToString())), null);
        AssertParity(current, Attributes(("SchemaLockID", LockId), ("ClientID", OtherClient.ToString())), null, Other);
        AssertParity(current, Attributes(("SchemaLockID", LockId)), null);
    }

    [Fact]
    public async Task SoleOwnerRenameTreatsLockIdAsSchemaLockId()
    {
        var expiry = Now.AddMinutes(1);
        var current = (await ReadControlAsync(CoordinationState.Empty with
        {
            SchemaId = LockId,
            SchemaOwners = [Lease(true, Client, TestActor.Value, expiry), Lease(true, OtherClient, Other, Now)],
        })) with { Editors = [Editor(Client, TestActor.Value, expiry), Editor(OtherClient, Other, Now)] };
        var attrs = Attributes(("FileOperation", "Rename"), ("LockID", LockId.ToUpperInvariant()));
        var translated = new Dictionary<string, string>(attrs) { ["SchemaLockID"] = attrs["LockID"] };

        AssertParity(current, attrs, null, coordinatorAttributes: translated);
        Assert.False(attrs.ContainsKey("SchemaLockID"));

        var mismatchedEditor = current with { Editors = [Editor(OtherClient, TestActor.Value, expiry)] };
        AssertParity(mismatchedEditor, attrs, Locked);
        var otherSubjectEditor = current with { Editors = [Editor(Client, Other, expiry)] };
        AssertParity(otherSubjectEditor, attrs, Locked);
        var secondActiveOwner = current with { Coordination = current.Coordination with
        {
            SchemaOwners = current.Coordination.SchemaOwners.SetItem(1, Lease(true, OtherClient, Other, expiry)),
        } };
        AssertParity(secondActiveOwner, attrs, Locked);
        AssertParity(current, Attributes(("FileOperation", "Rename"), ("LockID", OtherLockId)), Locked);
        AssertParity(current, new Dictionary<string, string>(attrs) { ["SchemaLockID"] = OtherLockId }, Locked);
        AssertParity(current, new Dictionary<string, string>(attrs) { ["ExclusiveLockID"] = LockId }, Locked);
        AssertParity(current, new Dictionary<string, string>(attrs) { ["BypassLockID"] = OtherLockId }, Locked,
            coordinatorAttributes: new Dictionary<string, string>(translated) { ["BypassLockID"] = OtherLockId });
    }

    [Fact]
    public async Task WriteValidationDoesNotReconstructManyActiveEditors()
    {
        var expiry = Now.AddMinutes(1);
        var current = (await ReadControlAsync(Coordination(true, Lease(true, Client, TestActor.Value, expiry)))) with
        {
            Editors = [Editor(Client, TestActor.Value, expiry), ..Enumerable.Range(1, 63)
                .Select(number => Editor(Guid.NewGuid(), TestActor.Value, expiry) with { EditorNumber = number })],
        };
        var admission = TestStorage.Admit(current.Head);
        var write = Attributes(("SchemaLockID", LockId), ("ClientID", Client.ToString()));
        var rename = Attributes(("FileOperation", "Rename"), ("LockID", LockId));
        Assert.Null(DocumentControlReducer.ValidateWrite(current, admission, write));
        Assert.Equal(Locked, DocumentControlReducer.ValidateWrite(current, admission, rename));

        // The lock check needs no partition data, even when editor metadata is present.
        Assert.Null(DocumentControlReducer.ValidateWrite(current with { Partitions = [] }, admission, write));

        var before = GC.GetAllocatedBytesForCurrentThread();
        string? writeError = null;
        string? renameError = null;
        for (int i = 0; i < 16; i++)
        {
            writeError = DocumentControlReducer.ValidateWrite(current, admission, write);
            renameError = DocumentControlReducer.ValidateWrite(current, admission, rename);
        }
        var allocated = GC.GetAllocatedBytesForCurrentThread() - before;

        Assert.Null(writeError);
        Assert.Equal(Locked, renameError);
        Assert.InRange(allocated, 0, 8 * 1024);
    }

    [Fact]
    public async Task RepositoryAdmissionRequiresWriteAccessBeforeCheckingLease()
    {
        var current = await ReadControlAsync();
        var readOnly = TestStorage.Admit(current.Head) with { Access = DocumentAccess.Read };

        Assert.Equal(Unauthorized, DocumentControlReducer.ValidateWrite(current, readOnly, Attributes(("ExclusiveLockID", LockId))));
    }

    private static void AssertParity(DocumentControlRead current, IReadOnlyDictionary<string, string> attrs,
        string? expected, CellBridgeActor? actor = null, IReadOnlyDictionary<string, string>? coordinatorAttributes = null)
    {
        var admission = TestStorage.Admit(current.Head, actor);
        var document = StoredDocument.RestoreControl(current);
        var coordinator = FssHttpLockCoordinator.Restore(document, current.Coordination, current.UtcNow, admission.Actor);

        Assert.Equal(expected, DocumentControlReducer.ValidateWrite(current, admission, attrs));
        var invoked = false;
        var allowed = coordinator.ExecuteCellWrite(coordinatorAttributes ?? attrs, () => invoked = true, out _, out var error);
        Assert.Equal(expected, error);
        Assert.Equal(expected is null, allowed);
        Assert.Equal(allowed, invoked);
    }

    private static async Task<DocumentControlRead> ReadControlAsync(CoordinationState? coordination = null)
    {
        var provider = StorageTestDocuments.Memory();
        var head = (await new CellBridgeDocumentService(provider).CreateAsync("/write-validation.docx",
            MinimalDocx.Create(), TestActor.Value))!;
        var current = (await provider.Documents.ReadControlAsync(head.ResourceId))!;
        return current with { UtcNow = Now, Coordination = coordination ?? CoordinationState.Empty };
    }

    private static CoordinationState Coordination(bool schema, LeaseState lease) => schema
        ? CoordinationState.Empty with { SchemaId = lease.Id, SchemaOwners = [lease] }
        : CoordinationState.Empty with { Exclusive = lease };

    private static LeaseState Lease(bool schema, Guid client, CellBridgeActor owner, DateTime expiry) =>
        new(LockId, client.ToString("D"), expiry, schema ? 0 : 1, null, owner.Identity.Subject);

    private static EditorState Editor(Guid client, CellBridgeActor owner, DateTime expiry) => new(client, owner.Identity.Login,
        Now.AddMinutes(-2), Now.AddMinutes(-1), expiry, 60, true, 0, ImmutableDictionary<string, ImmutableArray<byte>>.Empty, owner.Identity);

    private static Dictionary<string, string> Attributes(params (string Key, string Value)[] attributes) =>
        attributes.ToDictionary(attribute => attribute.Key, attribute => attribute.Value);
}
