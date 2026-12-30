using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.WebUtilities;

namespace CellBridge.AspNetCore;

internal sealed class OcsAccess(CellBridgeDocumentService documents, IDataProtectionProvider protection,
    TimeProvider time, CellBridgeOptions options, OcsPackage package) : IOfficeCollaborationPropertiesProvider, IDisposable
{
    internal const string Path = "/_cellbridge/ocs";
    private const string EndpointProperty = "OfficeCollaborationServiceEndpointUrl";
    private const string SourceProperty = "WopiSrc";
    private const string TokenProperty = "WopiAccessToken";
    private const string TtlProperty = "DocumentAccessTokenTtl";
    private const int MaxUrlLength = 4096;
    private const int MaxTicketLength = 12 * 1024;
    private const int MaxSessionTokenLength = 512;
    private const DocumentAccess WriterAccess = DocumentAccess.Read | DocumentAccess.Write;
    private static readonly TimeSpan TicketLifetime = TimeSpan.FromMinutes(20);

    public IReadOnlyCollection<string> PropertyNames { get; } =
        Array.AsReadOnly(new[] { EndpointProperty, SourceProperty, TokenProperty, TtlProperty });

    internal ProtocolRequestAdmission Admission { get; } = new(options);
    public void Dispose() => Admission.Dispose();

    public async ValueTask<bool> CanDiscoverAsync(DocumentHead document, CellBridgeActor actor, string publicBase,
        CancellationToken cancellationToken) =>
        await DiscoverAsync(document, actor, publicBase, cancellationToken) is not null;

    public async ValueTask<IReadOnlyDictionary<string, string>> GetPropertiesAsync(DocumentHead document,
        CellBridgeActor actor, string publicBase, bool includeAccessToken, CancellationToken cancellationToken)
    {
        var discovery = await DiscoverAsync(document, actor, publicBase, cancellationToken);
        if (discovery is null) return new Dictionary<string, string>();
        var (head, source, endpoint, access) = discovery.Value;
        var expires = time.GetUtcNow().Add(TicketLifetime).ToUnixTimeMilliseconds();

        var properties = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            [EndpointProperty] = endpoint,
            [SourceProperty] = source,
            [TtlProperty] = expires.ToString(CultureInfo.InvariantCulture),
        };
        if (includeAccessToken)
        {
            try
            {
                var data = new TicketData(Guid.NewGuid(), head.ResourceId, head.LifecycleGeneration, actor.Identity, access,
                    AccessCeiling.From(actor.AccessLimit), head.Security.AuthorizationPolicy, source, endpoint, expires);
                var token = TicketProtector(endpoint).Protect(JsonSerializer.Serialize(data));
                if (token.Length > MaxTicketLength) return new Dictionary<string, string>();
                properties.Add(TokenProperty, token);
            }
            catch (CryptographicException) { return new Dictionary<string, string>(); }
        }
        return properties;
    }

    private async ValueTask<(DocumentHead Head, string Source, string Endpoint, DocumentAccess Access)?> DiscoverAsync(DocumentHead document,
        CellBridgeActor actor, string publicBase, CancellationToken cancellationToken)
    {
        if (!documents.SupportsOfficeCollaboration(document) || !IsHttpsBase(publicBase) || !ValidIdentity(actor.Identity))
            return null;

        (OfficeCollaborationAdmission Admission, DocumentAccess Access)? result;
        try
        {
            result = await documents.AuthorizeOfficeCollaborationAsync(document.ResourceId, document.LifecycleGeneration,
                actor, cancellationToken).ConfigureAwait(false);
        }
        catch (OfficeRealTimeAdmissionBusyException) { return null; }
        if (result is not { } allowed) return null;

        var head = allowed.Admission.Control.Head;
        if (!await package.CanOpenAsync(head, cancellationToken)) return null;
        var source = DocumentRequestResolver.CanonicalUrl(head, publicBase);
        var endpoint = publicBase + Path;
        if (source.Length > MaxUrlLength || endpoint.Length > MaxUrlLength) return null;
        return (head, source, endpoint, allowed.Access);
    }

    internal bool TryReadTicket(HttpContext context, [NotNullWhen(true)] out OcsTicket? ticket)
    {
        ticket = null;
        if (!options.EnableOfficeCollaboration || !context.Request.IsHttps ||
            !TryReadHeader(context.Request.Headers, "MOCSI-AccessToken", MaxTicketLength, out var token) ||
            !IsProtectedToken(token) ||
            !TryReadHeader(context.Request.Headers, "MOCSI-WopiSrc", MaxUrlLength, out var source))
            return false;

        try
        {
            var origin = CellBridgePublicOrigin.Resolve(context);
            if (origin is null) return false;
            var publicBase = origin.TrimEnd('/') + DocumentUrlPaths.ValidateMount(context.Request.PathBase.Value ?? "");
            if (!IsHttpsBase(publicBase)) return false;
            var endpoint = publicBase + Path;
            var data = JsonSerializer.Deserialize<TicketData>(TicketProtector(endpoint).Unprotect(token));
            if (data is null || data.Id == Guid.Empty || data.ResourceId == Guid.Empty || data.LifecycleGeneration <= 0 ||
                data.Source != source || !source.StartsWith(publicBase + "/", StringComparison.Ordinal) ||
                data.Endpoint != endpoint || !ValidIdentity(data.Identity) ||
                data.Access is not (DocumentAccess.Read or WriterAccess) ||
                data.AccessLimit is { } limit && !limit.Permits(data.ResourceId, data.LifecycleGeneration, data.Access))
                return false;

            var expires = DateTimeOffset.FromUnixTimeMilliseconds(data.ExpiresUnixMilliseconds);
            if (!IsLive(expires)) return false;
            ticket = new(data.Id, data.ResourceId, data.LifecycleGeneration,
                new CellBridgeActor(data.Identity) { AccessLimit = data.AccessLimit?.ToLimit() },
                data.PolicyBinding, source, endpoint, expires, canWrite: data.Access == WriterAccess);
            return true;
        }
        catch (Exception error) when (error is CryptographicException or JsonException or ArgumentException or FormatException)
        {
            return false;
        }
    }

    internal async ValueTask<(CollaborationPoll? Poll, OfficeCollaborationAdmission? Admission)> ReadPollAsync(
        ICollaborationRepository repository, OcsTicket ticket, CollaborationCursor? after, bool needCoordination,
        CancellationToken ct)
    {
        if (!needCoordination && documents.SupportsOfficeRealTimeSnapshots && repository is ICollaborationSnapshotRepository snapshots &&
            ReferenceEquals(repository, documents.Provider.Documents))
        {
            // Stored grants and immutable policies are evaluated entirely from
            // this head. There is no separate authority decision to revalidate.
            var poll = await snapshots.ReadCollaborationPollAsync(ticket.ResourceId, after, ct);
            if (poll is null || !documents.SupportsOfficeCollaboration(poll.Head) || !MatchesTicket(ticket, poll.Head)) return default;
            var required = ticket.CanWrite ? WriterAccess : DocumentAccess.Read;
            return (documents.Access(ticket.Actor, poll.Head) & required) == required && IsLive(ticket.ExpiresUtc)
                ? (poll, null) : default;
        }

        // A possible Word save needs the schema owners. Custom and external
        // policies also use this full admission path.
        var (room, admission) = await ReadAuthorizedAsync(repository, ticket, after, forPoll: true, ct);
        return admission is null ? default : (new(room, admission.Control.Head,
            admission.Control.FileKnowledge), admission);
    }

    internal async ValueTask<(CollaborationRead Room, OfficeCollaborationAdmission? Admission)> ReadAuthorizedAsync(
        ICollaborationRepository repository, OcsTicket ticket, CollaborationCursor? after, bool forPoll, CancellationToken ct)
    {
        // Select the room no later than its grant. A second read of a newer
        // cursor always needs a new authorization decision.
        if (repository is ICollaborationSnapshotRepository snapshots && ReferenceEquals(repository, documents.Provider.Documents))
        {
            var snapshot = await snapshots.ReadCollaborationSnapshotAsync(ticket.ResourceId, after, forPoll, ct);
            return (snapshot.Room, snapshot.Control is null ? null : await AuthorizeAsync(ticket, ct, snapshot.Control));
        }

        var room = await repository.ReadCollaborationAsync(ticket.ResourceId, after, ct);
        return (room, await AuthorizeAsync(ticket, ct));
    }

    private static bool MatchesTicket(OcsTicket ticket, DocumentHead head) =>
        !head.IsDeleted && head.ResourceId == ticket.ResourceId && head.LifecycleGeneration == ticket.LifecycleGeneration &&
        head.Security.AuthorizationPolicy == ticket.PolicyBinding &&
        DocumentRequestResolver.CanonicalUrl(head, ticket.Endpoint[..^Path.Length]) == ticket.Source;

    internal async ValueTask<OfficeCollaborationAdmission?> AuthorizeAsync(OcsTicket ticket, CancellationToken cancellationToken,
        CollaborationControl? selectedControl = null)
    {
        if (!options.EnableOfficeCollaboration || !IsLive(ticket.ExpiresUtc)) return null;
        var admission = await documents.AuthorizeOfficeCollaborationAsync(ticket.ResourceId, ticket.LifecycleGeneration,
            ticket.Actor, cancellationToken, ticket.CanWrite ? WriterAccess : DocumentAccess.Read,
            head => MatchesTicket(ticket, head), selectedControl).ConfigureAwait(false);
        return IsLive(ticket.ExpiresUtc) ? admission?.Admission : null;
    }

    internal bool TracksExcelBaselines => documents.ExcelCollaboration is not null;

    internal async ValueTask<DateTime?> ReadExcelWriterAsync(OfficeCollaborationAdmission admission,
        string client, CancellationToken ct)
    {
        // JOIN_SESSION accepts a client ID supplied by the caller. Match the
        // editor and schema owner at the same head as the checked room write.
        if (!OcsCheckpoint.IsWriter(admission, client) || !Guid.TryParse(client, out var id)) return null;
        var head = admission.Control.Head;
        var current = await documents.Provider.Documents.ReadControlAsync(head.ResourceId, ct);
        if (current is null || current.Head.StateVersion != head.StateVersion ||
            current.Head.LifecycleGeneration != head.LifecycleGeneration) return null;
        return current.Editors.FirstOrDefault(e => e.ClientId == id && e.AsEditor &&
            e.ExpiresUtc > current.UtcNow && e.Owner?.Subject == admission.Actor.Identity.Subject)?.JoinedUtc;
    }

    internal string IssueSession(OcsTicket ticket, string clientId, string sessionId, string clientSessionId)
    {
        if (!options.EnableOfficeCollaboration || !IsLive(ticket.ExpiresUtc))
            throw new InvalidOperationException("The OCS ticket is expired or unavailable.");
        if (!ValidSessionFields(clientId, sessionId, clientSessionId))
            throw new ArgumentException("Invalid OCS session identifiers.");
        var proof = new SessionProof(ticket.Id, ticket.ExpiresUtc, SessionBinding(ticket, clientId, sessionId, clientSessionId));
        return WebEncoders.Base64UrlEncode(SessionProtector(ticket.Endpoint).Protect(JsonSerializer.SerializeToUtf8Bytes(proof)));
    }

    internal bool TryReadSession(OcsTicket ticket, string clientId, string sessionId, string clientSessionId,
        string sessionToken, out Guid proofTicket)
    {
        proofTicket = default;
        if (!options.EnableOfficeCollaboration || !IsLive(ticket.ExpiresUtc) ||
            !ValidSessionFields(clientId, sessionId, clientSessionId) ||
            sessionToken is not { Length: > 0 and <= MaxSessionTokenLength } || !IsProtectedToken(sessionToken))
            return false;
        try
        {
            var proof = JsonSerializer.Deserialize<SessionProof>(
                SessionProtector(ticket.Endpoint).Unprotect(WebEncoders.Base64UrlDecode(sessionToken)));
            if (proof is null || !IsLive(proof.Expires) ||
                (proof.Ticket == ticket.Id ? ticket.ExpiresUtc != proof.Expires : ticket.ExpiresUtc <= proof.Expires) ||
                !CryptographicOperations.FixedTimeEquals(proof.Binding, SessionBinding(ticket, clientId, sessionId, clientSessionId)))
                return false;
            proofTicket = proof.Ticket;
            return true;
        }
        catch (Exception error) when (error is CryptographicException or ArgumentException or FormatException or JsonException)
        {
            return false;
        }
    }

    internal bool NeedsRefresh(OcsTicket ticket) => ticket.ExpiresUtc - time.GetUtcNow() <= TimeSpan.FromMinutes(1);

    private static byte[] SessionBinding(OcsTicket ticket, string clientId, string sessionId, string clientSessionId)
    {
        var data = new SessionData(ticket.ResourceId, ticket.LifecycleGeneration, ticket.Actor.Identity, ticket.CanWrite,
            AccessCeiling.From(ticket.OriginalAccessLimit), ticket.PolicyBinding, ticket.Source, ticket.Endpoint,
            clientId, sessionId, clientSessionId);
        return SHA256.HashData(JsonSerializer.SerializeToUtf8Bytes(data));
    }

    private IDataProtector TicketProtector(string endpoint) =>
        protection.CreateProtector("CellBridge.OfficeCollaboration.Ticket.v2", endpoint);

    private IDataProtector SessionProtector(string endpoint) =>
        protection.CreateProtector("CellBridge.OfficeCollaboration.Session.v2", endpoint);

    private bool IsLive(DateTimeOffset expires)
    {
        var now = time.GetUtcNow();
        return expires > now && expires - now <= TicketLifetime;
    }

    private static bool IsHttpsBase(string value) =>
        value is { Length: > 0 and <= MaxUrlLength } && !value.EndsWith('/') &&
        Uri.TryCreate(value, UriKind.Absolute, out var uri) && uri.Scheme == "https" &&
        uri.IsWellFormedOriginalString() && uri.UserInfo.Length == 0 && uri.Query.Length == 0 && uri.Fragment.Length == 0;

    private static bool ValidIdentity([NotNullWhen(true)] SubjectIdentity? identity) =>
        identity is not null && !string.IsNullOrWhiteSpace(identity.Subject) && identity.Subject.Length <= 1024 &&
        identity.Login is { Length: <= 1024 } && identity.DisplayName is { Length: <= 1024 } &&
        identity.EmailAddress is not { Length: > 1024 } && identity.SipAddress is not { Length: > 1024 };

    private static bool ValidSessionFields(string clientId, string sessionId, string clientSessionId) =>
        ValidSessionField(clientId) && ValidSessionField(sessionId) && ValidSessionField(clientSessionId);

    private static bool ValidSessionField(string value) =>
        value is { Length: > 0 and <= 1024 } && !string.IsNullOrWhiteSpace(value) && !value.Any(char.IsControl);

    private static bool IsProtectedToken(string token) =>
        token.All(character => char.IsAsciiLetterOrDigit(character) || character is '-' or '_');

    private static bool TryReadHeader(IHeaderDictionary headers, string name, int maximumLength, out string value)
    {
        value = "";
        if (!headers.TryGetValue(name, out var values) || values.Count != 1 ||
            values[0] is not { Length: > 0 } text || text.Length > maximumLength)
            return false;
        value = text;
        return true;
    }

    private sealed record TicketData(Guid Id, Guid ResourceId, long LifecycleGeneration, SubjectIdentity Identity, DocumentAccess Access,
        AccessCeiling? AccessLimit, DocumentAuthorizationBinding? PolicyBinding, string Source, string Endpoint,
        long ExpiresUnixMilliseconds);

    private sealed record SessionProof(Guid Ticket, DateTimeOffset Expires, byte[] Binding);

    private sealed record SessionData(Guid ResourceId, long LifecycleGeneration, SubjectIdentity Identity, bool CanWrite,
        AccessCeiling? AccessLimit, DocumentAuthorizationBinding? PolicyBinding, string Source, string Endpoint,
        string ClientId, string SessionId, string ClientSessionId);

    private sealed record AccessCeiling(Guid ResourceId, DocumentAccess Access, long? LifecycleGeneration)
    {
        internal static AccessCeiling? From(DocumentAccessLimit? limit) =>
            limit is null ? null : new(limit.ResourceId, limit.Access, limit.LifecycleGeneration);

        internal bool Permits(Guid resourceId, long lifecycleGeneration, DocumentAccess access) =>
            ResourceId == resourceId && Access is DocumentAccess.Read or WriterAccess && (Access & access) == access &&
            (LifecycleGeneration is null || LifecycleGeneration == lifecycleGeneration);

        internal DocumentAccessLimit ToLimit() => new(ResourceId, Access) { LifecycleGeneration = LifecycleGeneration };
    }
}

internal sealed class OcsTicket(Guid id, Guid resourceId, long lifecycleGeneration, CellBridgeActor actor,
    DocumentAuthorizationBinding? policyBinding, string source, string endpoint, DateTimeOffset expiresUtc, bool canWrite = true)
{
    internal Guid Id { get; } = id;
    internal Guid ResourceId { get; } = resourceId;
    internal long LifecycleGeneration { get; } = lifecycleGeneration;
    internal bool CanWrite { get; } = canWrite;
    internal DocumentAccessLimit? OriginalAccessLimit { get; } = actor.AccessLimit;
    internal CellBridgeActor Actor { get; } = canWrite ? actor : actor with
    {
        AccessLimit = new(actor.AccessLimit?.ResourceId ?? resourceId,
            (actor.AccessLimit?.Access ?? DocumentAccess.Read) & DocumentAccess.Read)
        { LifecycleGeneration = actor.AccessLimit?.LifecycleGeneration ?? lifecycleGeneration },
    };
    internal DocumentAuthorizationBinding? PolicyBinding { get; } = policyBinding;
    internal string Source { get; } = source;
    internal string Endpoint { get; } = endpoint;
    internal DateTimeOffset ExpiresUtc { get; } = expiresUtc;
}
