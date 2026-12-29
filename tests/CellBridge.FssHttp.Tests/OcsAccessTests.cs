using System.Globalization;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.WebUtilities;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.FssHttp.Tests;

public sealed class OcsAccessTests
{
    private const string Origin = "https://office.example";
    private const string Mount = "/mounted";
    private const string Endpoint = "OfficeCollaborationServiceEndpointUrl";
    private const string Source = "WopiSrc";
    private const string Token = "WopiAccessToken";
    private const string Ttl = "DocumentAccessTokenTtl";
    private const string RtcToken = "DocumentAccessToken";

    [Theory]
    [InlineData(".xlsx", false, true)]
    [InlineData(".pptx", false, true)]
    [InlineData(".docx", false, false)]
    [InlineData(".docx", true, true)]
    public async Task Direct_processor_uses_its_own_format_options_for_discovery(string extension, bool word, bool discover)
    {
        var documents = new CellBridgeDocumentService(TestStorage.Memory());
        var path = "/shared/report" + extension;
        var package = extension switch
        {
            ".xlsx" => MinimalXlsx.Create(),
            ".pptx" => MinimalPptx.Create(),
            _ => MinimalDocx.Create(),
        };
        await documents.CreateAsync(path, package, TestActor.Value);
        var processor = new CellBridgeRequestProcessor(documents,
            options: new() { EnableWordCollaboration = word }, collaborationProperties: new DirectProperties());
        var enumerate = new FssHttpSubRequest { Type = SubRequestType.Properties, SubRequestToken = 1 };
        enumerate.SubRequestDataAttributes.Add("Properties", "PropertyEnumerate");
        var file = new FssHttpRequest { Url = Origin + path, SubRequests = [enumerate] };
        var execution = await processor.ExecuteAsync(new() { Requests = [file] }, Origin, TestActor.Value);
        var response = Assert.Single(Assert.Single(execution.Response.Responses).SubResponses);
        Assert.Equal("Success", response.ErrorCode);
        Assert.Equal(discover, XElement.Parse(response.SubResponseDataXml!).Elements()
            .Any(property => (string?)property.Attribute("id") == Endpoint));
    }

    private sealed class DirectProperties : IOfficeCollaborationPropertiesProvider
    {
        public IReadOnlyCollection<string> PropertyNames => [Endpoint];
        public ValueTask<bool> CanDiscoverAsync(DocumentHead document, CellBridgeActor actor, string publicBase,
            CancellationToken cancellationToken) => ValueTask.FromResult(true);
        public ValueTask<IReadOnlyDictionary<string, string>> GetPropertiesAsync(DocumentHead document, CellBridgeActor actor,
            string publicBase, bool includeAccessToken, CancellationToken cancellationToken) => throw new NotSupportedException();
    }

    [Fact]
    public async Task Discovery_is_enabled_by_default_and_requires_https()
    {
        using var fixture = new Fixture();
        var head = await fixture.CreateAsync("/shared/Report%20%25.xlsx", MinimalXlsx.Create());
        var actor = TestActor.Value;
        var ids = new[] { Endpoint, Source, Token, Ttl, "vti_filesize" };

        var get = await fixture.ReadPropertiesAsync(head, actor, ids);
        Assert.Equal(Origin + Mount + OcsAccess.Path, get[Endpoint]);
        Assert.Equal(Origin + Mount + "/shared/Report%20%25.xlsx", get[Source]);
        Assert.Equal(fixture.Clock.GetUtcNow().AddMinutes(20).ToUnixTimeMilliseconds(),
            long.Parse(get[Ttl], CultureInfo.InvariantCulture));
        Assert.NotEmpty(get[Token]);

        var enumerate = await fixture.ReadPropertiesAsync(head, actor);
        Assert.All(ids, id => Assert.Contains(id, enumerate.Keys));
        Assert.All(enumerate.Values, value => Assert.Equal("", value));

        Assert.Equal(new[] { "vti_filesize" }, (await fixture.ReadPropertiesAsync(head, actor, ids,
            origin: "http://office.example")).Keys);
        Assert.Equal(new[] { "vti_filesize" }, (await fixture.ReadPropertiesAsync(head, actor, ids,
            allowOfficeCollaboration: false)).Keys);
        fixture.Options.EnableOfficeCollaboration = false;
        Assert.Equal(new[] { "vti_filesize" }, (await fixture.ReadPropertiesAsync(head, actor, ids)).Keys);
        Assert.False(fixture.Ocs.TryReadTicket(fixture.TicketRequest(get), out _));
    }

    [Fact]
    public async Task Word_discovery_is_opt_in_and_keeps_rtc_properties()
    {
        using var fixture = new Fixture();
        var head = await fixture.CreateAsync("/shared/Report.DOCX", MinimalDocx.Create());
        var actor = TestActor.Value;
        var ids = new[] { Endpoint, Source, Token, Ttl, RtcToken, "vti_filesize" };

        Assert.False(fixture.Options.EnableWordCollaboration);
        var get = await fixture.ReadPropertiesAsync(head, actor, ids, rtc: true);
        Assert.Equal(new[] { Ttl, RtcToken, "vti_filesize" }, get.Keys);
        var enumerate = await fixture.ReadPropertiesAsync(head, actor, rtc: true);
        Assert.Contains(RtcToken, enumerate.Keys);
        Assert.DoesNotContain(Endpoint, enumerate.Keys);
        Assert.DoesNotContain(Token, enumerate.Keys);
        Assert.Equal(0, fixture.OcsProperties.DiscoveryCalls);
        Assert.Equal(0, fixture.OcsProperties.GetCalls);

        // Direct discovery must also short-circuit before the repository observes cancellation.
        Assert.False(await fixture.Ocs.CanDiscoverAsync(head, actor, Origin, new CancellationToken(canceled: true)));
        Assert.Empty(await fixture.Ocs.GetPropertiesAsync(head, actor, Origin, true, new CancellationToken(canceled: true)));

        fixture.Options.EnableWordCollaboration = true;
        get = await fixture.ReadPropertiesAsync(head, actor, ids, rtc: true);
        Assert.Equal(Origin + Mount + "/shared/Report.DOCX", get[Source]);
        var ticket = fixture.ReadTicket(get);
        Assert.NotNull(await fixture.Ocs.AuthorizeAsync(ticket, CancellationToken.None));
        enumerate = await fixture.ReadPropertiesAsync(head, actor, rtc: true);
        Assert.All(ids, id => Assert.Contains(id, enumerate.Keys));
        Assert.Equal(1, fixture.OcsProperties.DiscoveryCalls);
        Assert.Equal(1, fixture.OcsProperties.GetCalls);

        fixture.Options.EnableOfficeCollaboration = false;
        get = await fixture.ReadPropertiesAsync(head, actor, ids, rtc: true);
        Assert.Equal(new[] { Ttl, RtcToken, "vti_filesize" }, get.Keys);
        Assert.Null(await fixture.Ocs.AuthorizeAsync(ticket, CancellationToken.None));
    }

    [Fact]
    public async Task Unrelated_and_rtc_only_gets_do_not_request_ocs_and_mixed_get_uses_safe_ttl()
    {
        using var fixture = new Fixture();
        var head = await fixture.CreateAsync("/test.xlsx", MinimalXlsx.Create());
        var actor = TestActor.Value;

        await fixture.ReadPropertiesAsync(head, actor, ["vti_author", "wopiaccesstoken"], rtc: true);
        var rtcOnly = await fixture.ReadPropertiesAsync(head, actor, [RtcToken, Ttl], rtc: true);
        Assert.Contains(RtcToken, rtcOnly.Keys);
        Assert.Equal(0, fixture.OcsProperties.GetCalls);

        var enumerate = await fixture.ReadPropertiesAsync(head, actor, rtc: true);
        Assert.Contains(Token, enumerate.Keys);
        Assert.Contains(RtcToken, enumerate.Keys);
        Assert.Equal(0, fixture.OcsProperties.GetCalls);

        var endpointOnly = await fixture.ReadPropertiesAsync(head, actor, [Endpoint, Source]);
        Assert.Contains(Endpoint, endpointOnly.Keys);
        Assert.Equal(0, fixture.OcsProperties.TicketRequests);
        Assert.Contains(Ttl, (await fixture.ReadPropertiesAsync(head, actor, [Ttl])).Keys);

        var mixed = await fixture.ReadPropertiesAsync(head, actor, [Token, RtcToken, Ttl], rtc: true);
        var rtcQuery = QueryHelpers.ParseQuery(mixed[RtcToken]);
        var ocsTicket = fixture.ReadTicket(new() { [Token] = mixed[Token], [Source] = endpointOnly[Source] });
        Assert.Equal(ocsTicket.ExpiresUtc.ToUnixTimeMilliseconds().ToString(CultureInfo.InvariantCulture), mixed[Ttl]);
        Assert.True(long.Parse(mixed[Ttl], CultureInfo.InvariantCulture) <=
            long.Parse(rtcQuery["access_token_ttl"].ToString(), CultureInfo.InvariantCulture));
        Assert.Equal(1, fixture.OcsProperties.TicketRequests);
    }

    [Fact]
    public async Task Discovery_issues_read_only_tickets_and_omits_unsupported_documents()
    {
        using var fixture = new Fixture();
        var head = await fixture.CreateAsync("/test.xlsx", MinimalXlsx.Create());
        var reader = new CellBridgeActor(new("ocs:reader", "reader", "Reader"));
        await TestStorage.SetPermissionsAsync(fixture.Service.Provider, head.ResourceId, head.Security with
        {
            Grants = head.Security.Grants.Add(reader.Identity.Subject, DocumentAccess.Read),
        });

        var get = await fixture.ReadPropertiesAsync(head, reader, [Endpoint, Source, Token, Ttl, RtcToken, "vti_author"], rtc: true);
        Assert.False(fixture.ReadTicket(get).CanWrite);
        Assert.Contains(RtcToken, get.Keys);
        Assert.Contains("vti_author", get.Keys);
        Assert.Contains(Endpoint, (await fixture.ReadPropertiesAsync(head, reader, rtc: true)).Keys);

        var restricted = TestActor.Value with { AccessLimit = new(head.ResourceId, DocumentAccess.Read) };
        var restrictedTicket = fixture.ReadTicket(await fixture.ReadPropertiesAsync(head, restricted, [Token, Source]));
        Assert.False(restrictedTicket.CanWrite);
        var restrictedAdmission = await fixture.Ocs.AuthorizeAsync(restrictedTicket, CancellationToken.None);
        Assert.NotNull(restrictedAdmission);
        Assert.Equal(DocumentAccess.Read, fixture.Service.Access(restrictedAdmission.Actor, restrictedAdmission.Control.Head));
        Assert.Equal("FileUnauthorizedAccess", (await fixture.ExecutePropertiesAsync(head,
            new(new("ocs:denied", "outsider", "Outsider")), [Endpoint, Token])).ErrorCode);

        var macro = await fixture.CreateAsync("/test.xlsm", InertMacroOfficePackage.Create());
        Assert.Empty(await fixture.ReadPropertiesAsync(macro, TestActor.Value, [Endpoint, Token, Ttl]));
        var slides = await fixture.CreateAsync("/test.pptx", MinimalPptx.Create());
        Assert.Empty(await fixture.ReadPropertiesAsync(slides, TestActor.Value, [Endpoint, Source, Token, Ttl]));
        var notes = await fixture.CreateAsync("/test.md", "notes"u8.ToArray());
        Assert.Empty(await fixture.ReadPropertiesAsync(notes, TestActor.Value, [Endpoint, Token, Ttl]));
        Assert.Contains(Token, (await fixture.ReadPropertiesAsync(head, TestActor.Value, [Token])).Keys);
    }

    [Fact]
    public async Task Reader_ticket_stays_read_only_after_promotion_and_writer_ticket_fails_after_downgrade()
    {
        using var fixture = new Fixture();
        var head = await fixture.CreateAsync("/test.xlsx", MinimalXlsx.Create());
        var actor = new CellBridgeActor(new("ocs:reader", "reader", "Reader"));
        await SetAccessAsync(DocumentAccess.Read);
        var reader = fixture.ReadTicket(await fixture.ReadPropertiesAsync(head, actor, [Token, Source]));
        var proof = fixture.Ocs.IssueSession(reader, "client", "session", "participant");
        Assert.False(reader.CanWrite);

        fixture.Clock.Advance(TimeSpan.FromMinutes(1));
        var renewedReader = fixture.ReadTicket(await fixture.ReadPropertiesAsync(head, actor, [Token, Source]));
        Assert.True(fixture.Ocs.TryReadSession(renewedReader, "client", "session", "participant", proof, out var proofTicket));
        Assert.Equal(reader.Id, proofTicket);

        fixture.Clock.Advance(TimeSpan.FromMinutes(1));
        await SetAccessAsync(DocumentAccess.Write);
        var writer = fixture.ReadTicket(await fixture.ReadPropertiesAsync(head, actor, [Token, Source]));
        Assert.True(writer.CanWrite);
        Assert.False(fixture.Ocs.TryReadSession(writer, "client", "session", "participant", proof, out _));
        var admission = await fixture.Ocs.AuthorizeAsync(reader, CancellationToken.None);
        Assert.NotNull(admission);
        Assert.Equal(DocumentAccess.Read, fixture.Service.Access(admission.Actor, admission.Control.Head));

        await SetAccessAsync(DocumentAccess.Read);
        Assert.Null(await fixture.Ocs.AuthorizeAsync(writer, CancellationToken.None));
        Assert.NotNull(await fixture.Ocs.AuthorizeAsync(reader, CancellationToken.None));
        await SetAccessAsync(DocumentAccess.None);
        Assert.Null(await fixture.Ocs.AuthorizeAsync(reader, CancellationToken.None));
        Assert.Null(await fixture.Ocs.AuthorizeAsync(writer, CancellationToken.None));

        Task SetAccessAsync(DocumentAccess access) => TestStorage.SetPermissionsAsync(fixture.Service.Provider,
            head.ResourceId, head.Security with { Grants = head.Security.Grants.SetItem(actor.Identity.Subject, access) });
    }

    [Fact]
    public async Task Ticket_and_session_tokens_enforce_endpoint_source_identity_and_expiry()
    {
        using var fixture = new Fixture();
        var head = await fixture.CreateAsync("/test.xlsx", MinimalXlsx.Create());
        var actor = TestActor.Value with
        {
            AccessLimit = new(head.ResourceId, DocumentAccess.Write) { LifecycleGeneration = head.LifecycleGeneration },
        };
        var properties = await fixture.ReadPropertiesAsync(head, actor, [Token, Source, Endpoint]);
        var ticket = fixture.ReadTicket(properties);
        Assert.True(ticket.CanWrite);
        Assert.Equal(actor.Identity, ticket.Actor.Identity);
        Assert.False(ticket.Actor.CanCreate);
        Assert.Equal(actor.AccessLimit.Access, ticket.Actor.AccessLimit?.Access);
        Assert.Equal(head.LifecycleGeneration, ticket.Actor.AccessLimit?.LifecycleGeneration);
        Assert.Equal(head.ResourceId, ticket.ResourceId);
        Assert.Empty((await fixture.Ocs.AuthorizeAsync(ticket, CancellationToken.None))!.Control.Coordination.SchemaOwners);
        Assert.Null(await fixture.Service.AuthorizeOfficeRealTimeAsync(head.ResourceId, head.LifecycleGeneration,
            actor, null, DocumentAccess.Write, requireOwnedClient: false, CancellationToken.None));

        var request = fixture.TicketRequest(properties);
        request.Request.Scheme = "http";
        Assert.False(fixture.Ocs.TryReadTicket(request, out _));
        request.Request.Scheme = "https";
        request.Request.PathBase = "/different";
        Assert.False(fixture.Ocs.TryReadTicket(request, out _));
        request.Request.PathBase = Mount;
        fixture.Options.PublicOrigin = "https://different.example";
        Assert.False(fixture.Ocs.TryReadTicket(request, out _));
        fixture.Options.PublicOrigin = Origin;
        request.Request.Headers["MOCSI-WopiSrc"] = Origin + Mount + "/another.xlsx";
        Assert.False(fixture.Ocs.TryReadTicket(request, out _));
        request.Request.Headers["MOCSI-WopiSrc"] = new[] { ticket.Source, ticket.Source };
        Assert.False(fixture.Ocs.TryReadTicket(request, out _));
        request.Request.Headers["MOCSI-WopiSrc"] = ticket.Source;
        request.Request.Headers["MOCSI-AccessToken"] = new[] { properties[Token], properties[Token] };
        Assert.False(fixture.Ocs.TryReadTicket(request, out _));
        request.Request.Headers["MOCSI-AccessToken"] = "invalid";
        Assert.False(fixture.Ocs.TryReadTicket(request, out _));

        var session = fixture.Ocs.IssueSession(ticket, "client", "session", "client-session");
        Assert.True(fixture.Ocs.TryReadSession(ticket, "client", "session", "client-session", session, out _));
        Assert.False(fixture.Ocs.TryReadSession(ticket, "other", "session", "client-session", session, out _));
        Assert.False(fixture.Ocs.TryReadSession(ticket, "client", "other", "client-session", session, out _));
        Assert.False(fixture.Ocs.TryReadSession(ticket, "client", "session", "other", session, out _));
        Assert.False(fixture.Ocs.TryReadSession(ticket, "client", "session", "client-session", properties[Token], out _));
        var otherTicket = fixture.ReadTicket(await fixture.ReadPropertiesAsync(head, actor, [Token, Source]));
        Assert.False(fixture.Ocs.TryReadSession(otherTicket, "client", "session", "client-session", session, out _));

        fixture.Clock.Advance(TimeSpan.FromMinutes(19));
        var noCeiling = fixture.ReadTicket(await fixture.ReadPropertiesAsync(head, TestActor.Value, [Token, Source]));
        Assert.False(fixture.Ocs.TryReadSession(noCeiling, "client", "session", "client-session", session, out _));
        var refreshed = fixture.ReadTicket(await fixture.ReadPropertiesAsync(head, actor, [Token, Source]));
        Assert.True(fixture.Ocs.TryReadSession(refreshed, "client", "session", "client-session", session, out _));
        Assert.False(fixture.Ocs.TryReadSession(refreshed, "other", "session", "client-session", session, out _));

        fixture.Clock.Advance(TimeSpan.FromMinutes(1));
        Assert.False(fixture.Ocs.TryReadTicket(fixture.TicketRequest(properties), out _));
        Assert.Null(await fixture.Ocs.AuthorizeAsync(ticket, CancellationToken.None));
        Assert.False(fixture.Ocs.TryReadSession(ticket, "client", "session", "client-session", session, out _));
    }

    [Fact]
    public async Task Fresh_authorization_fences_revocation_policy_changes_renames_and_deletion()
    {
        var authority = new ExternalAuthority();
        using var fixture = new Fixture(authority);
        var actor = TestActor.Value;
        var head = (await fixture.Service.CreateExternalAsync(Guid.NewGuid(), "/test.xlsx", MinimalXlsx.Create(),
            new("tenant", "work"), actor))!;
        var first = fixture.ReadTicket(await fixture.ReadPropertiesAsync(head, actor, [Token, Source]));
        Assert.NotNull(await fixture.Ocs.AuthorizeAsync(first, CancellationToken.None));
        Assert.Equal(DocumentAction.Write, authority.LastRequest!.Action);

        authority.CanWrite = false;
        Assert.Null(await fixture.Ocs.AuthorizeAsync(first, CancellationToken.None));
        var reader = fixture.ReadTicket(await fixture.ReadPropertiesAsync(head, actor, [Token, Source]));
        Assert.False(reader.CanWrite);
        Assert.NotNull(await fixture.Ocs.AuthorizeAsync(reader, CancellationToken.None));
        Assert.Equal(DocumentAction.Read, authority.LastRequest!.Action);
        authority.CanRead = false;
        Assert.Null(await fixture.Ocs.AuthorizeAsync(reader, CancellationToken.None));
        Assert.Equal(DocumentAction.Read, authority.LastRequest!.Action);
        authority.CanRead = true;
        authority.CanWrite = true;
        Assert.True(await fixture.Service.BindExternalAuthorizationAsync(head.ResourceId, head.StateVersion,
            head.Security.AuthorizationPolicy, new("tenant", "different")));
        var lastRequest = authority.LastRequest;
        Assert.Null(await fixture.Ocs.AuthorizeAsync(first, CancellationToken.None));
        Assert.Same(lastRequest, authority.LastRequest);
        var rebound = fixture.ReadTicket(await fixture.ReadPropertiesAsync(head, actor, [Token, Source]));
        Assert.NotNull(await fixture.Ocs.AuthorizeAsync(rebound, CancellationToken.None));

        var moved = await fixture.Service.MoveDocumentAsync(head.ResourceId, "/moved.xlsx", actor);
        Assert.Null(await fixture.Ocs.AuthorizeAsync(rebound, CancellationToken.None));
        var renamed = fixture.ReadTicket(await fixture.ReadPropertiesAsync(moved, actor, [Token, Source]));
        Assert.NotNull(await fixture.Ocs.AuthorizeAsync(renamed, CancellationToken.None));

        Assert.Equal(DocumentDeletionStatus.Deleted, await fixture.Service.DeleteDocumentAsync(moved.ResourceId,
            moved.LifecycleGeneration, moved.StateVersion, actor));
        Assert.Null(await fixture.Ocs.AuthorizeAsync(renamed, CancellationToken.None));

        var storage = fixture.Service.Provider;
        var retired = (await storage.Documents.FindAsync(new DocumentIdentity.Resource(moved.ResourceId, IncludeDeleted: true)))!;
        var replacement = await IndexedDocumentPublicationBuilder.CreateAsync(Guid.NewGuid(), retired.Path,
            MinimalXlsx.Create(), retired.Security, storage.Content, storage.Limits,
            lifecycleGeneration: retired.LifecycleGeneration + 1);
        Assert.True((await storage.Documents.ChangeLifecycleAsync(new DocumentLifecycleCommand.Recreate(
            retired.ResourceId, retired.LifecycleGeneration, retired.StateVersion, replacement))).Applied);
        Assert.Null(await fixture.Ocs.AuthorizeAsync(renamed, CancellationToken.None));
    }

    [Fact]
    public async Task Reader_authorization_rechecks_binding_after_an_external_decision()
    {
        var authority = new ExternalAuthority { CanWrite = false };
        using var fixture = new Fixture(authority);
        var actor = TestActor.Value;
        var head = (await fixture.Service.CreateExternalAsync(Guid.NewGuid(), "/test.xlsx", MinimalXlsx.Create(),
            new("tenant", "work"), actor))!;
        var ticket = fixture.ReadTicket(await fixture.ReadPropertiesAsync(head, actor, [Token, Source]));
        Assert.False(ticket.CanWrite);

        // Change the binding while the authority is deciding against the old binding.
        bool bindingChanged = false;
        authority.BeforeDecision = async () =>
        {
            bindingChanged = await fixture.Service.BindExternalAuthorizationAsync(head.ResourceId, head.StateVersion,
                head.Security.AuthorizationPolicy, new("tenant", "different"));
        };
        Assert.Null(await fixture.Ocs.AuthorizeAsync(ticket, CancellationToken.None));
        Assert.True(bindingChanged);
        Assert.Equal(DocumentAction.Read, authority.LastRequest!.Action);
        Assert.Equal("work", authority.LastRequest.Scope.WorkspaceId);
        authority.BeforeDecision = null;

        var rebound = fixture.ReadTicket(await fixture.ReadPropertiesAsync(head, actor, [Token, Source]));
        Assert.NotNull(await fixture.Ocs.AuthorizeAsync(rebound, CancellationToken.None));
        Assert.Equal("different", authority.LastRequest!.Scope.WorkspaceId);
    }

    private sealed class Fixture : IDisposable
    {
        private readonly ServiceProvider _requestServices;
        internal CellBridgeOptions Options { get; } = new()
        {
            EnableOfficeRealTime = false,
            PublicOrigin = Origin,
        };
        internal ManualClock Clock { get; } = new();
        internal CellBridgeDocumentService Service { get; }
        internal OcsAccess Ocs { get; }
        internal ObservedProperties OcsProperties { get; }
        private readonly OfficeRealTimeAccess _rtc;
        private readonly OcsPackage _package;

        internal Fixture(IDocumentAuthorizationProvider? authority = null)
        {
            _requestServices = new ServiceCollection().AddSingleton(Options).BuildServiceProvider();
            Service = new(TestStorage.Memory(), documentAuthorizationProvider: authority, authorizationTimeProvider: Clock)
            {
                OfficeCollaborationOptions = Options,
            };
            var protection = new EphemeralDataProtectionProvider();
            _package = new(Service.Provider, new());
            Ocs = new(Service, protection, Clock, Options, _package);
            OcsProperties = new(Ocs);
            _rtc = new(Service, protection, Clock, Options);
        }

        internal async Task<DocumentHead> CreateAsync(string path, byte[] bytes) =>
            (await Service.CreateAsync(path, bytes, TestActor.Value))!;

        internal async Task<Dictionary<string, string>> ReadPropertiesAsync(DocumentHead head, CellBridgeActor actor,
            string[]? ids = null, bool rtc = false, string origin = Origin, bool allowOfficeCollaboration = true)
        {
            var response = await ExecutePropertiesAsync(head, actor, ids, rtc, origin, allowOfficeCollaboration);
            Assert.Equal("Success", response.ErrorCode);
            return XElement.Parse(response.SubResponseDataXml!).Elements().ToDictionary(
                element => (string)element.Attribute("id")!, element => (string?)element.Attribute("value") ?? "");
        }

        internal async Task<FssHttpSubResponse> ExecutePropertiesAsync(DocumentHead head, CellBridgeActor actor,
            string[]? ids, bool rtc = false, string origin = Origin, bool allowOfficeCollaboration = true)
        {
            var request = new FssHttpSubRequest { Type = SubRequestType.Properties, SubRequestToken = 1 };
            request.SubRequestDataAttributes.Add("Properties", ids is null ? "PropertyEnumerate" : "PropertyGet");
            if (ids is not null)
                request.SubRequestDataXml = new XElement("SubRequestData", new XElement("PropertyIds",
                    ids.Select(id => new XElement("PropertyId", new XAttribute("id", id))))).ToString();
            var file = new FssHttpRequest
            {
                Url = DocumentRequestResolver.CanonicalUrl(head, origin + Mount),
                ResourceId = head.ResourceId.ToString("N"),
                UseResourceId = true,
                SubRequests = [request],
            };
            var processor = new CellBridgeRequestProcessor(Service, options: Options,
                realTimeProperties: rtc ? _rtc : null, collaborationProperties: OcsProperties);
            var execution = await processor.ExecuteAsync(new() { Requests = [file] }, origin, actor,
                CancellationToken.None, Mount, null, allowOfficeCollaboration);
            return Assert.Single(Assert.Single(execution.Response.Responses).SubResponses);
        }

        internal HttpContext TicketRequest(Dictionary<string, string> properties)
        {
            var context = new DefaultHttpContext { RequestServices = _requestServices };
            context.Request.Scheme = "https";
            context.Request.PathBase = Mount;
            context.Request.Headers["MOCSI-AccessToken"] = properties[Token];
            context.Request.Headers["MOCSI-WopiSrc"] = properties[Source];
            return context;
        }

        internal OcsTicket ReadTicket(Dictionary<string, string> properties)
        {
            Assert.True(Ocs.TryReadTicket(TicketRequest(properties), out var ticket));
            return ticket;
        }

        public void Dispose()
        {
            Ocs.Dispose();
            _rtc.Dispose();
            _package.Dispose();
            _requestServices.Dispose();
        }
    }

    private sealed class ObservedProperties(OcsAccess inner) : IOfficeCollaborationPropertiesProvider
    {
        internal int DiscoveryCalls { get; private set; }
        internal int GetCalls { get; private set; }
        internal int TicketRequests { get; private set; }
        public IReadOnlyCollection<string> PropertyNames => inner.PropertyNames;

        public ValueTask<bool> CanDiscoverAsync(DocumentHead document, CellBridgeActor actor, string publicBase,
            CancellationToken cancellationToken)
        {
            DiscoveryCalls++;
            return inner.CanDiscoverAsync(document, actor, publicBase, cancellationToken);
        }

        public ValueTask<IReadOnlyDictionary<string, string>> GetPropertiesAsync(DocumentHead document, CellBridgeActor actor,
            string publicBase, bool includeAccessToken, CancellationToken cancellationToken)
        {
            GetCalls++;
            if (includeAccessToken) TicketRequests++;
            return inner.GetPropertiesAsync(document, actor, publicBase, includeAccessToken, cancellationToken);
        }
    }

    private sealed class ManualClock : TimeProvider
    {
        private DateTimeOffset _now = new(2026, 12, 1, 0, 0, 0, TimeSpan.Zero);
        public override DateTimeOffset GetUtcNow() => _now;
        internal void Advance(TimeSpan by) => _now += by;
    }

    private sealed class ExternalAuthority : IDocumentAuthorizationProvider
    {
        public string PolicyDomain => "tests:ocs";
        internal bool CanRead { get; set; } = true;
        internal bool CanWrite { get; set; } = true;
        internal DocumentAuthorizationRequest? LastRequest { get; private set; }
        internal Func<Task>? BeforeDecision { get; set; }

        public async ValueTask<DocumentAuthorizationDecision> AuthorizeAsync(DocumentAuthorizationRequest request,
            CancellationToken cancellationToken = default)
        {
            LastRequest = request;
            if (BeforeDecision is { } beforeDecision) await beforeDecision();
            return new(request.Action switch
            {
                DocumentAction.Read => CanRead,
                DocumentAction.Write => CanWrite,
                _ => true,
            });
        }
    }
}
