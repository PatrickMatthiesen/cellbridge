using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using CellBridge.Lists;
using Microsoft.AspNetCore.Antiforgery;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Http.Features;
using Microsoft.AspNetCore.Routing;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;

namespace CellBridge.Lists.AspNetCore;

public static partial class CellBridgeListsExtensions
{
    public static IServiceCollection AddCellBridgeLists(this IServiceCollection services, Action<CellBridgeListsOptions> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var options = new CellBridgeListsOptions();
        configure(options);
        ArgumentNullException.ThrowIfNull(options.Limits, nameof(options.Limits));
        options.Limits.Validate();
        if (options.MaxRequestBodyBytes is < 1024 or > 16 * 1024 * 1024)
            throw new ArgumentOutOfRangeException(nameof(options.MaxRequestBodyBytes));
        if (options.Limits.MaxPageSize > 10000)
            throw new ArgumentOutOfRangeException(nameof(options.Limits.MaxPageSize));
        if (options.RequestTimeout <= TimeSpan.Zero || options.RequestTimeout > TimeSpan.FromHours(1))
            throw new ArgumentOutOfRangeException(nameof(options.RequestTimeout));
        ArgumentNullException.ThrowIfNull(options.ActorResolver, nameof(options.ActorResolver));
        services.AddSingleton(options);
        services.AddDataProtection();
        services.AddAntiforgery();
        return services;
    }

    public static IEndpointRouteBuilder MapCellBridgeLists(this IEndpointRouteBuilder endpoints,
        string prefix = "/api/workspaces/{workspaceId:guid}/lists")
    {
        var group = endpoints.MapGroup(prefix);
        Map(group, "GET", "", async s => Results.Json(await s.Engine.GetListsAsync(s.Actor, s.Workspace, s.Ct), HttpState.Json));
        Map(group, "GET", "/page", async s =>
        {
            s.CheckQuery("pageSize", "continuation");
            var pageSize = s.SingleQuery("pageSize") is { } raw
                ? int.TryParse(raw, out var parsed) ? parsed : throw HttpState.Invalid()
                : 256;
            if (s.Engine is not IPagedListEngine paged) throw new ListException(ListFailure.NotSupported,
                "The list engine does not support definition paging.");
            return Results.Json(await paged.GetListsPageAsync(s.Actor, s.Workspace,
                s.SingleQuery("continuation"), pageSize, s.Ct), HttpState.Json);
        });
        Map(group, "POST", "", async s => Results.Json(await s.Engine.CreateListAsync(s.Actor, s.Workspace, await s.Read<CreateListRequest>(), s.Ct), HttpState.Json, statusCode: 201));
        Map(group, "GET", "/{listId:guid}", async s => Results.Json(await s.Definition(), HttpState.Json));
        Map(group, "PUT", "/{listId:guid}/schema", async s => Results.Json(await s.Engine.PublishSchemaAsync(s.Actor, s.Workspace, s.List, await s.Read<PublishSchemaRequest>(), s.Ct), HttpState.Json));
        Map(group, "POST", "/{listId:guid}/records", async s => Results.Json(await s.Engine.CreateRecordAsync(s.Actor, s.Workspace, s.List, await s.Read<CreateRecordRequest>(), s.Ct), HttpState.Json, statusCode: 201));
        Map(group, "GET", "/{listId:guid}/records/{recordId:guid}", async s => Results.Json(await s.Engine.GetRecordAsync(s.Actor, s.Workspace, s.List, s.Record, s.Ct), HttpState.Json));
        Map(group, "PATCH", "/{listId:guid}/records/{recordId:guid}", async s => Results.Json(await s.Engine.UpdateRecordAsync(s.Actor, s.Workspace, s.List, s.Record, await s.Read<UpdateRecordRequest>(), s.Ct), HttpState.Json));
        Map(group, "DELETE", "/{listId:guid}/records/{recordId:guid}", async s =>
        {
            s.CheckQuery("expectedRevision");
            if (!long.TryParse(s.SingleQuery("expectedRevision"), out var revision) || revision < 1) throw HttpState.Invalid();
            await s.Engine.DeleteRecordAsync(s.Actor, s.Workspace, s.List, s.Record, revision, s.Ct);
            return Results.NoContent();
        });
        MapRecordHistory(group);
        MapRecordDiscussions(group);
        Map(group, "POST", "/{listId:guid}/records/batch-mutations", ApplyRecordBatchAsync);
        Map(group, "GET", "/{listId:guid}/changes", ReadListChangesAsync);
        MapListArchive(group);
        MapResourceLinks(group);
        MapListSummaries(group);
        MapListRollups(group);
        MapListForms(group, endpoints.ServiceProvider.GetService<CellBridgeListsOptions>()?.Forms);
        Map(group, "POST", "/{listId:guid}/records/query", async s =>
        {
            var body = await s.Read<ListQueryRequest>();
            var definition = await s.Definition();
            var query = s.Query(body.Query, body.Cursor, definition);
            var page = await s.Engine.QueryAsync(s.Actor, s.Workspace, s.List, query, s.Ct);
            s.CheckSchema(definition, page);
            return Results.Json(new ListQueryResponse(page.Records, page.SchemaVersion, s.Cursor(body.Query, definition, page.NextRecordId)), HttpState.Json);
        });
        Map(group, "POST", "/{listId:guid}/records/{recordId:guid}/merge-preview", async s => Results.Json(await s.Engine.PreviewMergeAsync(s.Actor, s.Workspace, s.List, s.Record, await s.Read<MergeRequest>(), s.Ct), HttpState.Json));
        Map(group, "GET", "/{listId:guid}/views", async s => Results.Json(await s.Engine.GetViewsAsync(s.Actor, s.Workspace, s.List, s.Ct), HttpState.Json));
        Map(group, "PUT", "/{listId:guid}/views", async s =>
        {
            var body = await s.Read<SaveViewRequest>();
            if (body.Query is null || body.Query.AfterRecordId is not null) throw HttpState.Invalid();
            return Results.Json(await s.Engine.SaveViewAsync(s.Actor, s.Workspace, s.List, body, s.Ct), HttpState.Json);
        });
        Map(group, "DELETE", "/{listId:guid}/views/{viewId:guid}", async s =>
        {
            s.CheckQuery("expectedVersion", "scope");
            if (!long.TryParse(s.SingleQuery("expectedVersion"), out var version) || version < 1) throw HttpState.Invalid();
            var scope = ListViewScope.Shared;
            if (s.SingleQuery("scope") is { } raw &&
                (!Enum.TryParse(raw, ignoreCase: true, out scope) || !Enum.IsDefined(scope))) throw HttpState.Invalid();
            await s.Engine.DeleteViewAsync(s.Actor, s.Workspace, s.List, s.Route("viewId"), version, scope, s.Ct);
            return Results.NoContent();
        });
        Map(group, "GET", "/{listId:guid}/records/{recordId:guid}/references/{fieldId:guid}", async s => Results.Json(await s.Engine.ResolveReferenceAsync(s.Actor, s.Workspace, s.List, s.Record, s.Route("fieldId"), s.Ct), HttpState.Json));
        Map(group, "POST", "/{listId:guid}/references/resolve", async s =>
        {
            var body = await s.Read<ResolveReferencesRequest>();
            return Results.Json(await s.Engine.ResolveReferencesAsync(s.Actor, s.Workspace, s.List, body.Lookups, s.Ct), HttpState.Json);
        });
        Map(group, "PUT", "/{listId:guid}/grants", async s =>
        {
            var body = await s.Read<ListGrantRequest>();
            await s.Engine.SetListGrantAsync(s.Actor, s.Workspace, s.List, body.Subject, body.Access, s.Ct);
            return Results.NoContent();
        });
        Map(group, "GET", "/{listId:guid}/export.csv", s => ListExtract.Export(s, false));
        Map(group, "GET", "/{listId:guid}/export.xlsx", s => ListExtract.Export(s, true));
        ListSpreadsheetExchange.MapRoutes(group, Map);
        Map(group, "GET", "/{listId:guid}/odata", ODataFeed.Service);
        Map(group, "GET", "/{listId:guid}/odata/$metadata", ODataFeed.Metadata);
        Map(group, "GET", "/{listId:guid}/odata/Records", ODataFeed.Records);
        return endpoints;
    }

    private static void Map(RouteGroupBuilder group, string method, string path, Func<HttpState, Task<IResult>> action)
    {
        group.MapMethods(path, [method], (HttpContext context) =>
        {
            context.Response.Headers.CacheControl = "private, no-store";
            var options = context.RequestServices.GetRequiredService<CellBridgeListsOptions>();
            return (IResult)new DeadlineListResult(options, async () =>
            {
                try
                {
                    context.RequestAborted.ThrowIfCancellationRequested();
                    if (context.User.Identity?.IsAuthenticated != true || options.ActorResolver is null)
                        return Results.StatusCode(401);
                    var actor = options.ActorResolver(context);
                    if (actor is null || string.IsNullOrWhiteSpace(actor.Subject)) return Results.StatusCode(401);
                    if (method != "GET")
                    {
                        if (context.Request.ContentLength > options.MaxRequestBodyBytes)
                            throw new ListException(ListFailure.Limit, "Body limit exceeded.");
                        // Antiforgery may parse form bodies. This API accepts JSON only,
                        // so reject forms before invoking antiforgery's parser.
                        if (context.Request.HasFormContentType || method != "DELETE" && !context.Request.HasJsonContentType())
                            throw HttpState.Invalid();
                        var integration = false;
                        if (!context.Request.Headers.ContainsKey("Cookie") && options.IntegrationAuthenticationScheme is { } scheme)
                        {
                            var auth = await context.AuthenticateAsync(scheme);
                            integration = auth.Succeeded && auth.Principal?.Identity?.IsAuthenticated == true
                                && ResolveIntegrationActor(context, auth.Principal, options) is { } integrationActor
                                && integrationActor.Subject == actor.Subject && integrationActor.TenantId == actor.TenantId;
                        }
                        if (!integration) await context.RequestServices.GetRequiredService<IAntiforgery>().ValidateRequestAsync(context);
                    }
                    return await action(new HttpState(context, actor, options));
                }
                catch (AntiforgeryValidationException) { return Results.Json(new { error = "antiforgery" }, statusCode: 400); }
                catch (ListException e)
                {
                    return e.Failure switch
                    {
                        ListFailure.Validation => ClientError(e, 400, "Check the request fields and values."),
                        ListFailure.Conflict => ClientError(e, 409, "Refresh the list and check the current schema and record revision."),
                        ListFailure.Limit => ClientError(e, 413, "The request exceeds a configured list limit."),
                        ListFailure.NotFound or ListFailure.Forbidden => Results.Json(new { error = "NotFound" }, statusCode: 404),
                        ListFailure.NotSupported => Results.Json(new { error = "NotSupported" }, statusCode: 501),
                        _ => Unavailable(context, method, path, e)
                    };
                }
                catch (JsonException) { return Results.Json(new { error = "Validation" }, statusCode: 400); }
                catch (BadHttpRequestException) { return Results.StatusCode(400); }
                catch (OperationCanceledException) when (context.RequestAborted.IsCancellationRequested) { throw; }
                catch (Exception e) { return Unavailable(context, method, path, e); }
            });
        });
    }

    private static IResult ClientError(ListException exception, int status, string fallback)
    {
        // Engines can include private values in their messages. Only return reviewed literals.
        var detail = exception.Message switch
        {
            "Unknown sort field." or "Unknown filter field." or "Unknown filter operator." or
            "A required field is missing or null." or "Unknown field ID." or "Duplicate field IDs." or
            "Schema changed." or "The current schema version is required." or "The list schema changed." or
            "The list changed while the export was being generated." or
            "The record revision changed." or "That record ID was already used." or
            "The discussion version changed." or "The discussion thread ID was already used." or
            "The discussion message ID was already used." or "Reopen the discussion before replying." or
            "The discussion already has the requested state." or "The record has reached its discussion thread limit." or
            "The discussion thread has reached its message limit." or "The discussion message exceeds its byte limit." or
            "Body limit exceeded." or "Record body limit exceeded." or "Filter limit exceeded." or
            "Filter count exceeds the configured limit." or "Field count exceeds the configured limit." or
            "XLSX cell text exceeds 32767 UTF-16 units." or
            "This field type only supports null comparisons." or "This field type does not support sorting." or
            "This field type only supports equality comparisons." => exception.Message,
            _ => fallback
        };
        return Results.Json(new { error = exception.Failure.ToString(), detail }, statusCode: status);
    }

    private static IResult Unavailable(HttpContext context, string method, string path, Exception exception)
    {
        // Log the route template, never the URL, actor, request data or store exception text.
        context.RequestServices.GetRequiredService<ILoggerFactory>().CreateLogger(typeof(CellBridgeListsExtensions))
            .LogError("Lists {Method} {Route} unavailable. Exception type {ExceptionType}, trace {TraceId}",
                method, path, exception.GetType().FullName, context.TraceIdentifier);
        return Results.Json(new { error = "Unavailable" }, statusCode: 503);
    }

    private static ListActor? ResolveIntegrationActor(HttpContext context, System.Security.Claims.ClaimsPrincipal principal, CellBridgeListsOptions options)
    {
        var original = context.User;
        try { context.User = principal; return options.ActorResolver!(context); }
        finally { context.User = original; }
    }

}

internal sealed class DeadlineListResult(CellBridgeListsOptions options, Func<Task<IResult>> action) : IResult
{
    public async Task ExecuteAsync(HttpContext context)
    {
        var originalAbort = context.RequestAborted;
        var originalResponse = context.Features.Get<IHttpResponseBodyFeature>()!;
        var deadline = new CancellationTokenSource(options.RequestTimeout);
        var cancellation = CancellationTokenSource.CreateLinkedTokenSource(originalAbort, deadline.Token);
        context.RequestAborted = cancellation.Token;
        // Some framework results flush BodyWriter without passing RequestAborted.
        // Apply the deadline at the stream boundary as well.
        context.Response.Body = new DeadlineResponseStream(originalResponse.Stream, cancellation.Token);
        // Cancellation alone does not bound an uncooperative stream or response
        // writer. Abort the transport at the absolute deadline, even after headers.
        var abort = deadline.Token.Register(context.Abort);
        try { await ExecuteResponse(context); }
        catch (OperationCanceledException) when (cancellation.IsCancellationRequested) { context.Abort(); }
        finally
        {
            // Hosts must honor cancellation. If custom code does not, abort still
            // bounds the client connection, while awaiting it keeps request-scoped
            // dependencies alive until the work ends.
            abort.Dispose();
            cancellation.Dispose();
            deadline.Dispose();
            context.RequestAborted = originalAbort;
            context.Features.Set(originalResponse);
        }
    }

    private async Task ExecuteResponse(HttpContext context)
    {
        var result = await action();
        context.RequestAborted.ThrowIfCancellationRequested();
        await result.ExecuteAsync(context);
    }
}

internal sealed class DeadlineResponseStream(Stream inner, CancellationToken requestCancellation) : Stream
{
    public override bool CanRead => inner.CanRead;
    public override bool CanSeek => inner.CanSeek;
    public override bool CanWrite => inner.CanWrite;
    public override long Length => inner.Length;
    public override long Position { get => inner.Position; set => inner.Position = value; }
    public override void Flush() { requestCancellation.ThrowIfCancellationRequested(); inner.Flush(); }
    public override async Task FlushAsync(CancellationToken cancellationToken)
    {
        using var linked = Link(cancellationToken);
        await inner.FlushAsync(linked?.Token ?? requestCancellation);
    }
    public override int Read(byte[] buffer, int offset, int count) => inner.Read(buffer, offset, count);
    public override long Seek(long offset, SeekOrigin origin) => inner.Seek(offset, origin);
    public override void SetLength(long value) => inner.SetLength(value);
    public override void Write(byte[] buffer, int offset, int count)
    { requestCancellation.ThrowIfCancellationRequested(); inner.Write(buffer, offset, count); }
    public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken)
        => WriteAsync(buffer.AsMemory(offset, count), cancellationToken).AsTask();
    public override async ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default)
    {
        using var linked = Link(cancellationToken);
        await inner.WriteAsync(buffer, linked?.Token ?? requestCancellation);
    }
    private CancellationTokenSource? Link(CancellationToken supplied) => supplied.CanBeCanceled && supplied != requestCancellation
        ? CancellationTokenSource.CreateLinkedTokenSource(supplied, requestCancellation) : null;
    // The host owns the underlying response stream.
    protected override void Dispose(bool disposing) { }
}

internal sealed class HttpState(HttpContext context, ListActor actor, CellBridgeListsOptions options)
{
    internal static readonly JsonSerializerOptions Json = new(JsonSerializerDefaults.Web)
    {
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow,
        PropertyNameCaseInsensitive = false,
        Converters = { new JsonStringEnumConverter<ListRecordBatchOperationKind>(allowIntegerValues: false), new JsonStringEnumConverter() },
        RespectNullableAnnotations = true,
        RespectRequiredConstructorParameters = true,
    };
    public HttpContext Context { get; } = context;
    public ListActor Actor { get; } = actor;
    public CellBridgeListsOptions Options { get; } = options;
    public IListEngine Engine => Context.RequestServices.GetRequiredService<IListEngine>();
    public CancellationToken Ct => Context.RequestAborted;
    public Guid Workspace => Route("workspaceId");
    public Guid List => Route("listId");
    public Guid Record => Route("recordId");
    public Guid Route(string name) => Guid.Parse(Context.Request.RouteValues[name]!.ToString()!);
    public Task<ListDefinition> Definition() => Engine.GetListAsync(Actor, Workspace, List, Ct);
    public static ListException Invalid() => new(ListFailure.Validation, "Invalid request.");

    public async Task<T> Read<T>()
    {
        if (Context.Request.ContentLength > Options.MaxRequestBodyBytes) throw new ListException(ListFailure.Limit, "Body limit exceeded.");
        if (!Context.Request.HasJsonContentType()) throw Invalid();
        using var buffer = new MemoryStream();
        var bytes = new byte[8192];
        int read;
        while ((read = await Context.Request.Body.ReadAsync(bytes, Ct)) > 0)
        {
            if (buffer.Length + read > Options.MaxRequestBodyBytes) throw new ListException(ListFailure.Limit, "Body limit exceeded.");
            buffer.Write(bytes, 0, read);
        }
        using var doc = JsonDocument.Parse(buffer.GetBuffer().AsMemory(0, (int)buffer.Length), new JsonDocumentOptions { MaxDepth = 32 });
        try
        {
            RejectDuplicates(doc.RootElement);
            var result = doc.RootElement.Deserialize<T>(Json) ?? throw Invalid();
            ValidateEnvelope(result);
            return result;
        }
        catch (InvalidOperationException) { throw Invalid(); }
        catch (ArgumentException) { throw Invalid(); }
    }

    private void ValidateEnvelope<T>(T value)
    {
        switch (value)
        {
            case CreateListRequest request:
                ValidateFields(request.Fields);
                break;
            case PublishSchemaRequest request:
                ValidateFields(request.Fields);
                break;
            case CreateRecordRequest request:
                ValidateJson(request.Values);
                break;
            case SubmitListFormRequest request:
                ValidateJson(request.Values);
                break;
            case UpdateRecordRequest request:
                ValidateChanges(request.Changes);
                break;
            case SaveViewRequest request:
                ValidateQueryEnvelope(request.Query);
                if (request.Presentation?.FormattingRules is { } rules)
                {
                    if (rules.Count > ListViewPresentation.MaxFormattingRules)
                        throw new ListException(ListFailure.Limit, "Too many view formatting rules.");
                    foreach (var rule in rules)
                    {
                        if (rule?.Condition is not { } condition) throw Invalid();
                        ValidateJson(condition.Value);
                    }
                }
                break;
            case ResolveReferencesRequest request:
                if (request.Lookups is not { Count: > 0 } ||
                    request.Lookups.Any(lookup => lookup.RecordId == Guid.Empty || lookup.FieldId == Guid.Empty)) throw Invalid();
                if (request.Lookups.Count > Options.Limits.MaxReferenceResolutions)
                    throw new ListException(ListFailure.Limit, "Reference lookup count exceeds the configured limit.");
                break;
            case MergeRequest request:
                ValidateJson(request.OriginalValues);
                ValidateChanges(request.Changes);
                break;
        }
    }

    private void ValidateFields(IReadOnlyList<ListField> fields)
    {
        foreach (var field in fields)
        {
            if (field is null) throw Invalid();
            if (field.Choices is { } choices && choices.Any(choice => choice is null)) throw Invalid();
            if (field.Display?.Tags is { } tags && tags.Any(tag => tag is null)) throw Invalid();
        }
    }

    private void ValidateChanges(IReadOnlyList<FieldChange> changes)
    {
        foreach (var change in changes)
        {
            if (change is null) throw Invalid();
            ValidateJson(change.Value);
        }
    }

    private void ValidateQueryEnvelope(ListQuery query)
    {
        if (query is null) throw Invalid();
        if (query.Filters is not { } filters) return;
        foreach (var filter in filters)
        {
            if (filter is null) throw Invalid();
            ValidateJson(filter.Value);
        }
    }

    private void ValidateJson(System.Text.Json.Nodes.JsonNode? node)
    {
        if (node is not null && Encoding.UTF8.GetByteCount(node.ToJsonString()) > Options.Limits.MaxRecordBytes)
            throw new ListException(ListFailure.Limit, "Record body limit exceeded.");
    }

    private static void RejectDuplicates(JsonElement value)
    {
        if (value.ValueKind == JsonValueKind.Object)
        {
            var keys = new HashSet<string>(StringComparer.Ordinal);
            foreach (var property in value.EnumerateObject())
            { if (!keys.Add(property.Name)) throw Invalid(); RejectDuplicates(property.Value); }
        }
        else if (value.ValueKind == JsonValueKind.Array) foreach (var item in value.EnumerateArray()) RejectDuplicates(item);
    }

    public void CheckQuery(params string[] allowed)
    {
        if (Context.Request.Query.Any(x => !allowed.Contains(x.Key, StringComparer.Ordinal) || x.Value.Count != 1)) throw Invalid();
    }
    public string? SingleQuery(string name)
    {
        var value = Context.Request.Query[name];
        if (value.Count > 1 || (value.Count == 1 && value[0]!.Length > 8192)) throw Invalid();
        return value.Count == 0 ? null : value[0];
    }
    public void CheckSchema(ListDefinition definition, RecordPage page)
    {
        if (definition.SchemaVersion != page.SchemaVersion ||
            (page.LifecycleVersion != 0 && definition.LifecycleVersion != page.LifecycleVersion))
            throw new ListException(ListFailure.Conflict, "The list schema or archive state changed.");
    }

    public ListQuery Query(ListQuery query, string? cursor, ListDefinition definition, string purpose = "native")
    {
        if (query is null || query.AfterRecordId is not null || query.Limit < 1 || query.Limit > Options.Limits.MaxPageSize) throw Invalid();
        ValidateQueryEnvelope(query);
        ListValidation.ValidateQuery(definition, query, Options.Limits);
        if (cursor is null) return query;
        if (cursor.Length > 8192) throw Invalid();
        try
        {
            var payload = JsonSerializer.Deserialize<CursorPayload>(Protector.Unprotect(cursor), Json) ?? throw Invalid();
            if (payload.Workspace != Workspace || payload.List != List || payload.Schema != definition.SchemaVersion
                || payload.LifecycleVersion != definition.LifecycleVersion
                || payload.SubjectHash != Fingerprint(Actor.Subject) || payload.TenantHash != Fingerprint(Actor.TenantId)
                || payload.Digest != Digest(query, purpose) || payload.Expires < DateTimeOffset.UtcNow) throw Invalid();
            return query with { AfterRecordId = payload.After };
        }
        catch (CryptographicException) { throw Invalid(); }
    }
    public string? Cursor(ListQuery query, ListDefinition definition, Guid? next, string purpose = "native") => next is null ? null
        : Protector.Protect(JsonSerializer.Serialize(new CursorPayload(Workspace, List, definition.SchemaVersion, Fingerprint(Actor.Subject), Fingerprint(Actor.TenantId),
            Digest(query, purpose), next.Value, DateTimeOffset.UtcNow.AddHours(1), definition.LifecycleVersion), Json));
    private IDataProtector Protector => Context.RequestServices.GetRequiredService<IDataProtectionProvider>().CreateProtector("CellBridge.Lists.Cursor.v2");
    // Hash the exact UTF-16 code units without normalizing identity text. Null is distinct from empty.
    private static string? Fingerprint(string? value) => value is null ? null
        : Convert.ToHexString(SHA256.HashData(MemoryMarshal.AsBytes(value.AsSpan())));
    private static string Digest(ListQuery query, string purpose) => Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(purpose + "\n" + JsonSerializer.Serialize(query, Json))));
    private sealed record CursorPayload(Guid Workspace, Guid List, long Schema, string? SubjectHash, string? TenantHash,
        string Digest, Guid After, DateTimeOffset Expires, long LifecycleVersion);
}
