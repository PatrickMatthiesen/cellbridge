using CellBridge.AspNetCore;
using CellBridge.Client;
using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using ModelContextProtocol;
using System.Net;
using System.Security.Cryptography;

namespace CellBridge.Mcp.AspNetCore;

internal sealed class McpWorkbookRegistry(
    CellBridgeInProcessHost host, CellBridgeMcpOptions options, CellBridgeOptions protocolOptions,
    McpTransportSessions sessions, IServiceScopeFactory scopes, TimeProvider clock, ILogger<McpWorkbookRegistry> logger)
    : BackgroundService
{
    private const int HandleBytes = 32;
    private static readonly TimeSpan ReadRenewalInterval = TimeSpan.FromSeconds(30);
    private static readonly TimeSpan ReleaseRetryDelay = TimeSpan.FromSeconds(1);
    private readonly object _gate = new();
    private readonly Dictionary<string, McpWorkbookEntry> _handles = new(StringComparer.Ordinal);
    private readonly Dictionary<WorkbookKey, McpWorkbookEntry> _workbooks = [];
    private readonly int _leaseTimeoutSeconds = (int)Math.Clamp(Math.Ceiling(options.IdleSessionTimeout.TotalSeconds), 60, 120000);
    private bool _stopping;

    public int MaxReadCells => options.MaxReadCells;

    public int MaxOfficeReadItems => Math.Min(options.MaxReadCells, 1000);

    public override async Task StartAsync(CancellationToken cancellationToken)
    {
        await using var scope = scopes.CreateAsyncScope();
        await McpTransportAuthorization.ValidateConfigurationAsync(scope.ServiceProvider, options);
        await base.StartAsync(cancellationToken);
    }

    public async Task<bool> CanWriteAsync(McpWorkbookEntry entry, CancellationToken cancellationToken)
    {
        var invocation = entry.Transport.Invocation!;
        return invocation.CanWrite ??
            await ResolveAccessAsync(entry, invocation, DocumentAccess.Write, cancellationToken) is not null;
    }

    public async Task<McpOpenDocument> OpenAsync(McpRequestIdentity identity, DocumentIdentity target,
        McpDocumentFormat format, CancellationToken cancellationToken)
    {
        var invocation = ResolveInvocation(identity);
        using var deadline = invocation.CreateDeadline();
        using var lifetime = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken, deadline?.Token ?? default);
        var requestToken = lifetime.Token;
        while (true)
        {
            var document = await host.ResolveDocumentAsync(target, invocation.Actor, invocation.PublicOrigin,
                invocation.PathBase, DocumentAccess.Read, requestToken) ?? throw Unavailable(format);
            if (!MatchesPath(document.Path, format))
                throw Unavailable(format);
            var key = new WorkbookKey(invocation.Actor.Identity.Subject, invocation.SessionId, document.ResourceId);
            McpWorkbookEntry entry;
            bool opening;
            lock (_gate)
            {
                ThrowIfStopping();
                // A transport can end while the initial document lookup is still in flight.
                if (!sessions.IsOwnedBy(key.SessionId, key.Subject))
                    throw Unavailable(format);
                opening = !_workbooks.TryGetValue(key, out entry!);
                if (opening)
                {
                    if (_handles.Count >= options.MaxTotalSessions ||
                        _workbooks.Keys.Count(candidate => candidate.Subject == key.Subject) >=
                        options.MaxConcurrentSessionsPerActor)
                        throw new McpException(format == McpDocumentFormat.Excel
                            ? "The open workbook session limit was reached."
                            : "The open document session limit was reached.");
                    // Reserve the entire per-document allowance before starting any package I/O.
                    if (_handles.Count >= options.MaxTotalSessionBytes / options.SessionBytes)
                        throw new McpException("The MCP document memory budget was reached. Close an open document and retry.");
                    entry = new McpWorkbookEntry(key, format, document.LifecycleGeneration,
                        invocation.ExpiresAt, options.IdleSessionTimeout, clock.GetUtcNow(),
                        Convert.ToHexString(RandomNumberGenerator.GetBytes(HandleBytes)),
                        new McpWorkbookTransport(host, key.ResourceId, document.LifecycleGeneration, key.Subject,
                            _leaseTimeoutSeconds, clock, options.GraphBytes));
                    entry.Gate.Wait(0);
                    _workbooks.Add(key, entry);
                    _handles.Add(entry.Handle, entry);
                }
            }

            var waited = !opening && !entry.Gate.Wait(0);
            if (waited)
                await WaitForRequestAsync(entry, requestToken);

            try
            {
                requestToken.ThrowIfCancellationRequested();
                if (entry.Closing)
                    throw Unavailable(format);
                if (entry.Removed)
                    continue;
                if (entry.Closed || entry.Format != format)
                    throw Unavailable(format);
                if (entry.LifecycleGeneration != document.LifecycleGeneration || entry.IsExpired(clock.GetUtcNow()))
                {
                    if (!await CloseEntryAsync(entry))
                        throw Unavailable(format);
                    continue;
                }

                var token = requestToken;
                // Authorization may have changed while this open waited for another operation.
                if (waited)
                    document = await EnsureAccessAsync(entry, invocation, DocumentAccess.Read, token);

                entry.ExpiresAt = invocation.ExpiresAt;
                entry.Transport.Invocation = invocation.Bind(entry, document.CanWrite);
                var packageReads = entry.Transport.PackageReads;
                if (opening)
                {
                    entry.ParticipationTimestamp = clock.GetTimestamp();
                    entry.Document = await CellBridgeDocumentSession.OpenAsync(entry.Transport, new Uri(document.CanonicalUrl),
                        new CellBridgeDocumentSessionOptions
                        {
                            Mode = CellBridgeDocumentSessionMode.LazyWriter,
                            AutomaticallyRenewParticipation = false,
                            LeaseTimeoutSeconds = _leaseTimeoutSeconds,
                            MaxPackageBytes = checked((int)options.PackageBytes),
                            MaxGraphBytes = options.GraphBytes,
                        }, token);
                    entry.Initialize(options);
                }
                else
                {
                    await RenewIfDueAsync(entry, DocumentAccess.Read, token);
                }

                var revision = format == McpDocumentFormat.Excel ? entry.Workbook!.GetValidatedRevision() : entry.Revision;
                await RevalidatePackageReadsAsync(entry, invocation, packageReads, token);
                if (entry.Closing)
                    throw Unavailable(format);
                entry.LastUsed = clock.GetUtcNow();
                return new(entry.Handle, key.ResourceId, entry.TokenFor(revision));
            }
            catch
            {
                if (opening)
                    await CloseEntryAsync(entry);
                throw;
            }
            finally
            {
                entry.Transport.Invocation = null;
                entry.Gate.Release();
            }
        }
    }

    public async Task<T> UseAsync<T>(McpRequestIdentity identity, string handle, McpDocumentFormat format, DocumentAccess access,
        Func<McpWorkbookEntry, CancellationToken, Task<T>> use, CancellationToken cancellationToken,
        bool closing = false)
    {
        var invocation = ResolveInvocation(identity);
        McpWorkbookEntry entry;
        lock (_gate)
        {
            ThrowIfStopping();
            if (handle is not { Length: HandleBytes * 2 } || !_handles.TryGetValue(handle, out entry!))
            {
                logger.LogDebug("MCP {Format} handle lookup failed: unknown handle.", format);
                throw Unavailable(format);
            }
            if (entry.Format != format)
            {
                logger.LogDebug("MCP {Format} handle lookup failed: handle belongs to {EntryFormat}.", format, entry.Format);
                throw Unavailable(format);
            }
            if (entry.Key.Subject != invocation.Actor.Identity.Subject)
            {
                logger.LogWarning("MCP {Format} handle lookup rejected: subject mismatch for resource {ResourceId}.",
                    format, entry.Key.ResourceId);
                throw Unavailable(format);
            }
            if (entry.Key.SessionId != invocation.SessionId)
            {
                if (!sessions.IsOwnedBy(entry.Key.SessionId, entry.Key.Subject))
                    throw Unavailable(format);
                logger.LogDebug("MCP {Format} handle for resource {ResourceId} accessed from a different MCP session.",
                    format, entry.Key.ResourceId);
            }
        }

        // An expired session can still be closed promptly and never reaches a tool callback.
        await WaitForRequestAsync(entry, cancellationToken);
        try
        {
            if (entry.Closing || entry.Removed || (entry.Closed && !closing))
            {
                logger.LogDebug("MCP {Format} handle for resource {ResourceId} is unavailable because the entry is closing or closed.",
                    format, entry.Key.ResourceId);
                throw Unavailable(format);
            }
            if (entry.IsExpired(clock.GetUtcNow()) || invocation.IsExpired)
            {
                logger.LogDebug("MCP {Format} handle for resource {ResourceId} expired.", format, entry.Key.ResourceId);
                await CloseEntryAsync(entry);
                throw Unavailable(format);
            }

            using var deadline = invocation.CreateDeadline();
            using var lifetime = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken, deadline?.Token ?? default);
            var token = lifetime.Token;
            var document = await EnsureAccessAsync(entry, invocation, access, token);
            entry.ExpiresAt = invocation.ExpiresAt;
            entry.Transport.Invocation = invocation.Bind(entry, document.CanWrite);
            var packageReads = entry.Transport.PackageReads;
            if (closing)
            {
                if (!await CloseEntryAsync(entry))
                    throw new McpException(format switch
                    {
                        McpDocumentFormat.Excel => "Workbook participation release could not be confirmed. Retry close_workbook.",
                        McpDocumentFormat.Word => "Document participation release could not be confirmed. Retry close_word_document.",
                        _ => "Presentation participation release could not be confirmed. Retry close_presentation.",
                    });
            }
            else
                await RenewIfDueAsync(entry, access, token);

            var result = await use(entry, token);
            await RevalidatePackageReadsAsync(entry, invocation, packageReads, token);
            entry.LastUsed = clock.GetUtcNow();
            return result;
        }
        finally
        {
            entry.Transport.Invocation = null;
            entry.Gate.Release();
        }
    }

    private async Task RevalidatePackageReadsAsync(McpWorkbookEntry entry, McpWorkbookInvocation invocation,
        long packageReads, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        if (entry.Transport.PackageReads == packageReads)
            return;

        // A callback can read from both the current and retained revisions. A write
        // can also expose their contents in conflict details, so recheck read access.
        await EnsureAccessAsync(entry, invocation, DocumentAccess.Read, token);
        token.ThrowIfCancellationRequested();
        if (entry.Closing || !sessions.IsOwnedBy(entry.Key.SessionId, entry.Key.Subject))
            throw Unavailable(entry.Format);
    }

    private async Task RenewIfDueAsync(McpWorkbookEntry entry, DocumentAccess access, CancellationToken token)
    {
        // Reads still require fresh authorization. Writes always refresh so a lost writer lock
        // is detected and rejoined by the client before a new save.
        var now = clock.GetTimestamp();
        if (access == DocumentAccess.Read &&
            clock.GetElapsedTime(entry.ParticipationTimestamp, now) < ReadRenewalInterval)
            return;
        await entry.Document!.RenewParticipationAsync(token);
        entry.ParticipationTimestamp = now;
    }

    public async Task CloseSessionAsync(string sessionId)
    {
        McpWorkbookEntry[] entries;
        lock (_gate)
        {
            entries = _handles.Values.Where(entry => entry.Key.SessionId == sessionId).ToArray();
            foreach (var entry in entries)
                entry.Closing = true;
        }
        await CloseEntriesWhenIdleAsync(entries);
    }

    protected override async Task ExecuteAsync(CancellationToken stoppingToken)
    {
        var interval = TimeSpan.FromMilliseconds(Math.Clamp(options.IdleSessionTimeout.TotalMilliseconds / 4, 50, 1000));
        using var timer = new PeriodicTimer(interval, clock);
        while (await timer.WaitForNextTickAsync(stoppingToken))
        {
            McpWorkbookEntry[] entries;
            lock (_gate)
                entries = _handles.Values.ToArray();
            foreach (var entry in entries)
                await MaintainEntryAsync(entry, stoppingToken);
        }
    }

    public override async Task StopAsync(CancellationToken cancellationToken)
    {
        McpWorkbookEntry[] entries;
        lock (_gate)
        {
            _stopping = true;
            entries = _handles.Values.ToArray();
            foreach (var entry in entries)
                entry.Closing = true;
        }
        try
        {
            await base.StopAsync(cancellationToken);
            var parallel = new ParallelOptions
            {
                MaxDegreeOfParallelism = protocolOptions.MaxConcurrentRequests,
                CancellationToken = cancellationToken,
            };
            while (entries.Length > 0)
            {
                await Parallel.ForEachAsync(entries.GroupBy(entry => entry.Key.Subject), parallel,
                    (group, token) => CloseEntriesWhenIdleAsync(group, token));
                entries = entries.Where(entry => !entry.Removed).ToArray();
                if (entries.Length > 0)
                    await Task.Delay(ReleaseRetryDelay, clock, cancellationToken);
            }
        }
        finally
        {
            int pending;
            lock (_gate)
                pending = _handles.Count;
            if (pending > 0)
                logger.LogWarning("Shutdown did not confirm participation release for {DocumentCount} MCP documents.", pending);
        }
    }

    private Task WaitForRequestAsync(McpWorkbookEntry entry, CancellationToken cancellationToken) =>
        entry.WaitForRequestAsync(protocolOptions.MaxQueuedRequestsPerSubject, protocolOptions.RequestTimeout,
            cancellationToken);

    private async Task<CellBridgeResolvedDocument> EnsureAccessAsync(McpWorkbookEntry entry, McpWorkbookInvocation invocation,
        DocumentAccess access, CancellationToken cancellationToken)
    {
        if (await ResolveAccessAsync(entry, invocation, access, cancellationToken) is { } document)
            return document;

        // Losing only write access does not invalidate a workbook the actor can still read.
        if (access == DocumentAccess.Read ||
            await ResolveAccessAsync(entry, invocation, DocumentAccess.Read, cancellationToken) is null)
            await CloseEntryAsync(entry);
        throw Unavailable(entry.Format);
    }

    private async Task<CellBridgeResolvedDocument?> ResolveAccessAsync(McpWorkbookEntry entry, McpWorkbookInvocation invocation,
        DocumentAccess access, CancellationToken cancellationToken)
    {
        try
        {
            var target = new DocumentIdentity.Resource(entry.Key.ResourceId);
            var document = await host.ResolveDocumentAsync(target, invocation.Actor, invocation.PublicOrigin,
                invocation.PathBase, access, cancellationToken);
            return document?.LifecycleGeneration == entry.LifecycleGeneration ? document : null;
        }
        catch (HttpRequestException error) when (error.StatusCode == HttpStatusCode.Forbidden)
        {
            return null;
        }
    }

    private McpWorkbookInvocation ResolveInvocation(McpRequestIdentity identity)
    {
        var actor = CellBridgeActor.FromPrincipal(identity.Context.User);
        if (actor is null || actor.Identity.Subject != identity.TransportSubject)
            throw Unavailable();
        var origin = CellBridgeInProcessHost.ResolvePublicOrigin(identity.Context) ??
            throw new McpException("The CellBridge public origin is unavailable.");
        var invocation = new McpWorkbookInvocation(actor with { CanCreate = false }, identity.SessionId, identity.ExpiresAt,
            origin, identity.Context.Request.PathBase.Value ?? "", clock);
        if (invocation.IsExpired)
            throw Unavailable();
        return invocation;
    }

    private async Task MaintainEntryAsync(McpWorkbookEntry entry, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (!entry.Gate.Wait(0))
            return;
        try
        {
            var now = clock.GetUtcNow();
            if (entry.Closed)
            {
                if (entry.RetryReleaseAt <= now)
                    await CloseEntryAsync(entry, cancellationToken);
            }
            else if (entry.IsExpired(now))
            {
                var reason = entry.ExpiresAt <= now ? "bearer expiry" : "idle timeout";
                logger.LogDebug("Evicting expired MCP {Format} handle for resource {ResourceId} ({Reason}).",
                    entry.Format, entry.Key.ResourceId, reason);
                await CloseEntryAsync(entry, cancellationToken);
            }
        }
        finally { entry.Gate.Release(); }
    }

    private async ValueTask CloseEntriesWhenIdleAsync(IEnumerable<McpWorkbookEntry> entries,
        CancellationToken cancellationToken = default)
    {
        // One waiter per admitted handle. A busy handle must not occupy a release slot.
        using var releases = new SemaphoreSlim(Math.Min(protocolOptions.MaxConcurrentRequestsPerSubject,
            protocolOptions.MaxConcurrentRequests));
        await Task.WhenAll(entries.Select(CloseWhenIdleAsync));

        async Task CloseWhenIdleAsync(McpWorkbookEntry entry)
        {
            await entry.Gate.WaitAsync(cancellationToken);
            try
            {
                await releases.WaitAsync(cancellationToken);
                try { await CloseEntryAsync(entry, cancellationToken); }
                finally { releases.Release(); }
            }
            finally { entry.Gate.Release(); }
        }
    }

    private async Task<bool> CloseEntryAsync(McpWorkbookEntry entry, CancellationToken cancellationToken = default)
    {
        if (entry.Removed)
            return true;
        if (!entry.Closed)
        {
            entry.Closed = true;
            var document = entry.Document;
            entry.ClearDocument();
            try
            {
                if (document is not null)
                    await document.DisposeAsync();
            }
            catch (Exception error)
            {
                logger.LogWarning(error, "Failed to dispose a CellBridge MCP document session.");
            }
        }

        bool confirmed;
        try
        {
            await entry.Transport.ReleaseAsync(cancellationToken);
            confirmed = true;
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
        {
            return false;
        }
        catch (Exception error)
        {
            logger.LogWarning(error, "Failed to release CellBridge MCP document participation.");
            if (!entry.Transport.LeaseExpired)
            {
                // Keep the session slot until cleanup can retry.
                entry.RetryReleaseAt = clock.GetUtcNow() + ReleaseRetryDelay;
                return false;
            }
            confirmed = false;
        }

        lock (_gate)
        {
            entry.Removed = true;
            _workbooks.Remove(entry.Key);
            _handles.Remove(entry.Handle);
        }
        return confirmed;
    }

    private void ThrowIfStopping()
    {
        if (_stopping)
            throw new McpException("The workbook registry is shutting down.");
    }

    public static McpException Unavailable(McpDocumentFormat format = McpDocumentFormat.Excel) => new(format switch
    {
        McpDocumentFormat.Excel => "Workbook unavailable.",
        McpDocumentFormat.Word => "Word document unavailable.",
        _ => "Presentation unavailable.",
    });

    private static bool MatchesPath(string path, McpDocumentFormat format)
    {
        return format switch
        {
            McpDocumentFormat.Word => Path.GetExtension(path).Equals(".docx", StringComparison.OrdinalIgnoreCase),
            McpDocumentFormat.PowerPoint => Path.GetExtension(path).Equals(".pptx", StringComparison.OrdinalIgnoreCase),
            _ => true,
        };
    }

    internal sealed record WorkbookKey(string Subject, string SessionId, Guid ResourceId);
}

internal enum McpDocumentFormat { Excel, Word, PowerPoint }
internal sealed record McpOpenDocument(string Handle, Guid ResourceId, string Revision);
