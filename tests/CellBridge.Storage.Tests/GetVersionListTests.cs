using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.Storage.Tests;

public sealed class GetVersionListTests
{
    [Fact]
    public async Task GetVersionList_PreservesAuthorOrderFirstSubjectWinsAndOrdinalMatching()
    {
        var aliceOld = new CellBridgeActor(new("tests:alice", "alice-old", "Alice Old"), CanCreate: true);
        var bobOld = new CellBridgeActor(new("tests:bob", "bob-old", "Bob Old"));
        var aliceCased = new CellBridgeActor(new("tests:Alice", "alice-cased", "Alice Cased"));
        var bobCurrent = new CellBridgeActor(new("tests:bob", "bob-current", "Bob Current"));
        var aliceCurrent = new CellBridgeActor(new("tests:alice", "alice-current", "Alice Current"));

        var provider = TestStorage.Memory();
        var service = new CellBridgeDocumentService(provider);
        var created = (await service.CreateAsync("/shared/versions.docx", MinimalDocx.Create("v1"), aliceOld))!;
        await TestStorage.SetPermissionsAsync(provider, created.ResourceId, created.Security with
        {
            Grants = created.Security.Grants
                .SetItem(bobOld.Identity.Subject, DocumentAccess.Read | DocumentAccess.Write)
                .SetItem(aliceCased.Identity.Subject, DocumentAccess.Read | DocumentAccess.Write),
        });

        var locks = new SharedDocumentLocks(service);
        await SaveVersionAsync(service, locks, created.ResourceId, bobOld, "v2", "op-2");
        await SaveVersionAsync(service, locks, created.ResourceId, aliceCased, "v3", "op-3");
        await SaveVersionAsync(service, locks, created.ResourceId, bobCurrent, "v4", "op-4");
        await SaveVersionAsync(service, locks, created.ResourceId, aliceCurrent, "v5", "op-5");

        var processor = new CellBridgeRequestProcessor(service);
        var file = HostIntegrationTests.File(created.ResourceId, SubRequestType.Versioning);
        file.SubRequests[0].SubRequestDataAttributes["VersioningRequestType"] = "GetVersionList";
        var execution = await processor.ExecuteAsync(new() { Requests = { file } }, "https://host.test", aliceCurrent);
        var sub = Assert.Single(Assert.Single(execution.Response.Responses).SubResponses);
        Assert.Equal("Success", sub.ErrorCode);

        var wrapped = XElement.Parse("<SubResponseData>" + sub.SubResponseDataXml + "</SubResponseData>");
        var users = wrapped.Element("UserTable")!.Elements("User").ToArray();
        Assert.Equal(3, users.Length);
        AssertUser(users[0], "1", "alice-current", "Alice Current");
        AssertUser(users[1], "2", "bob-current", "Bob Current");
        AssertUser(users[2], "3", "alice-cased", "Alice Cased");

        var versions = wrapped.Element("Versions")!.Elements("Version").ToArray();
        Assert.Equal(5, versions.Length);
        Assert.Equal("true", (string?)versions[0].Attribute("IsCurrent"));
        Assert.All(versions.Skip(1), version => Assert.Null(version.Attribute("IsCurrent")));
        Assert.Equal(["5.0", "4.0", "3.0", "2.0", "1.0"], versions.Select(v => (string?)v.Attribute("Number")));
        Assert.Equal(["1", "2", "3", "2", "1"], versions.Select(v => (string?)v.Attribute("UserId")));
        Assert.All(versions, v => Assert.True(long.TryParse((string?)v.Attribute("LastModifiedTime"), out var ticks) && ticks > 0));

        static void AssertUser(XElement user, string id, string login, string name)
        {
            Assert.Equal(["UserId", "UserLogin", "UserName"], user.Attributes().Select(a => a.Name.LocalName));
            Assert.Equal(id, (string?)user.Attribute("UserId"));
            Assert.Equal(login, (string?)user.Attribute("UserLogin"));
            Assert.Equal(name, (string?)user.Attribute("UserName"));
        }

        static async Task SaveVersionAsync(CellBridgeDocumentService svc, SharedDocumentLocks hostLocks,
            Guid resourceId, CellBridgeActor actor, string text, string opKey)
        {
            var acquired = await hostLocks.ApplyAsync(resourceId, HostLockOperation.Acquire, "lock-" + opKey, actor);
            var token = Assert.IsType<HostWriteToken>(acquired.WriteToken);
            try
            {
                using var body = new MemoryStream(MinimalDocx.Create(text));
                await svc.SaveWholeFileAsync(resourceId, body, opKey, actor, token.LockToken);
            }
            finally
            {
                await hostLocks.ApplyAsync(resourceId, HostLockOperation.Release, token.LockToken, actor);
            }
        }
    }
}
