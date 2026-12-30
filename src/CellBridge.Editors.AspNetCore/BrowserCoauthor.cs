using System.Buffers.Binary;
using System.Globalization;
using System.Net;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using CellBridge.AspNetCore;
using CellBridge.Client;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.Authentication;

namespace CellBridge.Editors.AspNetCore;

internal static class BrowserCoauthor
{
    private const int MaxPackageBytes = 16 * 1024 * 1024;
    private const DocumentAccess SaveAccess = DocumentAccess.Read | DocumentAccess.Write;
    private static readonly TimeSpan CommitTimeout = TimeSpan.FromSeconds(30);
    private static readonly TimeSpan ReleaseTimeout = TimeSpan.FromSeconds(10);
    private static readonly ConditionalWeakTable<CellBridgeInProcessHost, HostParticipants> Participants = new();

    internal static async Task<DocumentPackage> CommitAsync(HttpContext context, CellBridgeActor actor,
        DocumentPackage expected, MemoryStream updated, CancellationToken cancellationToken)
    {
        var (subject, expiresAt) = GetRequestIdentity(context, actor);
        if (actor.AccessLimit is { } limit && (limit.ResourceId != expected.ResourceId ||
            limit.LifecycleGeneration is { } generation && generation != expected.LifecycleGeneration ||
            (limit.Access & SaveAccess) != SaveAccess))
            throw Failure(HttpStatusCode.Forbidden);
        if (expected.Length > MaxPackageBytes || updated.Length > MaxPackageBytes)
            throw Failure(HttpStatusCode.ServiceUnavailable);

        var services = context.RequestServices;
        var host = services.GetService<CellBridgeInProcessHost>() ?? throw Failure(HttpStatusCode.ServiceUnavailable);
        var origin = CellBridgeInProcessHost.ResolvePublicOrigin(context) ?? throw Failure(HttpStatusCode.ServiceUnavailable);
        var pathBase = context.Request.PathBase.Value ?? "";
        var clock = services.GetService<TimeProvider>() ?? TimeProvider.System;
        var remaining = expiresAt - clock.GetUtcNow();
        if (remaining <= TimeSpan.Zero) throw Failure(HttpStatusCode.Forbidden);
        using var timeout = new CancellationTokenSource(remaining < CommitTimeout ? remaining.Value : CommitTimeout, clock);
        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(timeout.Token, cancellationToken);

        // Resolve with the original generation ceiling, then pin every protocol operation to the selected generation.
        var scopedActor = actor with
        {
            CanCreate = false,
            AccessLimit = new(expected.ResourceId, SaveAccess) { LifecycleGeneration = actor.AccessLimit?.LifecycleGeneration },
        };
        var boundActor = scopedActor with
        {
            AccessLimit = new(expected.ResourceId, SaveAccess) { LifecycleGeneration = expected.LifecycleGeneration },
        };
        var participants = Participants.GetValue(host, static _ => new());
        var clientId = participants.GetClientId(expected, subject);
        var transport = new CommitTransport(host, boundActor, expected, origin, pathBase, clock, expiresAt);
        try
        {
            using var admission = await participants.EnterCommitAsync(expected.ResourceId, deadline.Token);
            try
            {
                transport.CheckExpiry();
                var document = await host.ResolveDocumentAsync(new DocumentIdentity.Resource(expected.ResourceId), scopedActor,
                    origin, pathBase, SaveAccess, deadline.Token);
                if (document is null)
                {
                    // Concealed write denial and a removed document both yield null. The metadata API distinguishes them.
                    await services.GetRequiredService<CellBridgeDocumentService>()
                        .GetDocumentMetadataAsync(expected.ResourceId, scopedActor, deadline.Token);
                    throw Failure(HttpStatusCode.Forbidden);
                }
                if (document.ResourceId != expected.ResourceId || document.LifecycleGeneration != expected.LifecycleGeneration)
                    throw Failure(HttpStatusCode.Conflict);

                var delta = updated as CompositePackageStream;
                if (delta is not null && delta.ParentPackage != expected)
                    throw Failure(HttpStatusCode.Conflict);

                var documentUri = new Uri(document.CanonicalUrl);
                await using var session = await CellBridgeDocumentSession.OpenCoreAsync(transport, documentUri,
                    new()
                    {
                        Mode = CellBridgeDocumentSessionMode.EagerWriter,
                        AutomaticallyRenewParticipation = false,
                        // The server notifies connected peers after the file commits.
                        EnableRealTime = false,
                        LeaseTimeoutSeconds = 60,
                        MaxPackageBytes = MaxPackageBytes,
                        MaxGraphBytes = 128L * 1024 * 1024,
                        HostManagedCommit = (clientId, expected),
                        JoinExcelCoauthoring = documentUri.AbsolutePath.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) &&
                            services.GetService<CellBridgeOptions>() is { EnableOfficeRealTime: true, EnableOfficeCollaboration: true },
                    }, synchronize: delta is null, deadline.Token);
                var storageIndex = expected.Root.StorageIndex;
                var expectedRevision = new ExGuid(storageIndex.Value, storageIndex.Guid).ToString();
                CellBridgeCommitResult? result = null;
                try
                {
                    result = delta is null
                        ? await session.TryCommitAsync(expectedRevision, BrowserPackageInput.GetCommitBytes(updated), deadline.Token)
                        : await session.CommitHostDeltaAsync(delta, services.GetRequiredService<CellBridgeDocumentService>().Provider.Documents,
                            deadline.Token);
                }
                catch (Exception error) when (transport.Accepted is not null && IsOperationalFailure(error))
                {
                    // Cancellation or a failed response check can follow publication. Use the exact receipt below.
                }
                if (result?.Status == CellBridgeCommitStatus.Conflict) throw Failure(HttpStatusCode.Conflict);
                var expectedDigest = session.LastSubmittedPackageDigest;
                if (transport.Accepted is not { } accepted || accepted.ResourceId != expected.ResourceId ||
                    accepted.LifecycleGeneration != expected.LifecycleGeneration ||
                    accepted.Package.ResourceId != expected.ResourceId || accepted.Package.LifecycleGeneration != expected.LifecycleGeneration ||
                    accepted.Package.RevisionNumber != expected.RevisionNumber + 1 ||
                    accepted.Package.Length != updated.Length ||
                    expectedDigest is null || accepted.Package.PackageDigest != expectedDigest)
                    throw Failure(HttpStatusCode.ServiceUnavailable, outcomeUnknown: true);
                return accepted.Package;
            }
            finally
            {
                if (transport.LeaseAttempted)
                    await ReleaseAsync(context, host, expected, subject, clientId);
            }
        }
        catch (OperationCanceledException) when (!transport.UploadAttempted && cancellationToken.IsCancellationRequested)
        {
            throw;
        }
        catch (Exception error) when (IsOperationalFailure(error))
        {
            if (error is HttpRequestException { StatusCode: HttpStatusCode.Conflict or HttpStatusCode.Locked or
                HttpStatusCode.Forbidden or HttpStatusCode.ServiceUnavailable }) throw;
            if (transport.UploadAttempted && error is not CellBridgeProtocolException)
                throw Failure(HttpStatusCode.ServiceUnavailable, error, outcomeUnknown: true);
            throw Failure(error switch
            {
                UnauthorizedAccessException or HttpRequestException { StatusCode: HttpStatusCode.Unauthorized } => HttpStatusCode.Forbidden,
                OperationCanceledException when transport.IsExpired => HttpStatusCode.Forbidden,
                KeyNotFoundException => HttpStatusCode.Conflict,
                CellBridgeProtocolException { ErrorCode: "FileUnauthorizedAccess" or "AccessDenied" or "HResult 2147942405" } => HttpStatusCode.Forbidden,
                CellBridgeProtocolException { ErrorCode: "FileNotExistsOrCannotBeCreated" or "CoherencyFailure" } => HttpStatusCode.Conflict,
                CellBridgeProtocolException { ErrorCode: "FileAlreadyLockedOnServer" or "InvalidCoauthSession" or "FileNotLockedOnServer" } => HttpStatusCode.Locked,
                _ => HttpStatusCode.ServiceUnavailable,
            }, error);
        }
    }

    internal static (string Subject, DateTimeOffset? ExpiresAt) GetRequestIdentity(HttpContext context, CellBridgeActor actor)
    {
        var identity = context.User.Identities.FirstOrDefault(identity => identity.IsAuthenticated &&
            identity.HasClaim(claim => claim.Type == CellBridgeActor.SubjectClaim));
        var subject = identity?.FindFirst(CellBridgeActor.SubjectClaim)?.Value;
        if (string.IsNullOrWhiteSpace(subject) || !StringComparer.Ordinal.Equals(subject, actor.Identity.Subject))
            throw Failure(HttpStatusCode.Forbidden);

        var expiresAt = context.Features.Get<IAuthenticateResultFeature>()?.AuthenticateResult?.Properties?.ExpiresUtc;
        if (identity!.FindFirst("exp") is { } expiry)
        {
            if (!long.TryParse(expiry.Value, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var seconds) ||
                seconds < DateTimeOffset.MinValue.ToUnixTimeSeconds() || seconds > DateTimeOffset.MaxValue.ToUnixTimeSeconds())
                throw Failure(HttpStatusCode.Forbidden);
            var claimExpiry = DateTimeOffset.FromUnixTimeSeconds(seconds);
            if (expiresAt is null || claimExpiry < expiresAt) expiresAt = claimExpiry;
        }
        return (subject, expiresAt);
    }

    private static async Task ReleaseAsync(HttpContext context, CellBridgeInProcessHost host, DocumentPackage expected,
        string subject, Guid clientId)
    {
        using var timeout = new CancellationTokenSource(ReleaseTimeout);
        try
        {
            while (true)
            {
                try
                {
                    await host.ReleaseParticipationAsync(expected.ResourceId, expected.LifecycleGeneration, subject, clientId, timeout.Token);
                    return;
                }
                catch (HttpRequestException error) when (!timeout.IsCancellationRequested &&
                    error.StatusCode is HttpStatusCode.TooManyRequests or HttpStatusCode.ServiceUnavailable)
                {
                    await Task.Delay(TimeSpan.FromMilliseconds(100), timeout.Token);
                }
            }
        }
        catch (Exception error) when (error is not OutOfMemoryException)
        {
            context.RequestServices.GetService<ILoggerFactory>()?.CreateLogger(typeof(BrowserCoauthor))
                .LogWarning(error, "Could not release browser coauthoring participation for {ResourceId}.", expected.ResourceId);
        }
    }


    private static bool IsOperationalFailure(Exception error) => error is HttpRequestException or CellBridgeProtocolException or
        IOException or InvalidDataException or OperationCanceledException or TimeoutException or UnauthorizedAccessException or
        KeyNotFoundException or UriFormatException or StorageQuotaExceededException;

    private static HttpRequestException Failure(HttpStatusCode status, Exception? inner = null, bool outcomeUnknown = false) =>
        new(status switch
        {
            HttpStatusCode.Conflict => "The document changed before the browser save.",
            HttpStatusCode.Locked => "The document has an incompatible lock.",
            HttpStatusCode.Forbidden => "Document write access denied.",
            _ when outcomeUnknown => "The browser save outcome is unknown. Reopen the document before editing.",
            _ => "Browser coauthoring is unavailable.",
        }, inner, status);

    internal sealed class HostParticipants
    {
        private const int MaxConcurrentCommits = 32;
        private readonly byte[] _key = RandomNumberGenerator.GetBytes(32);
        private readonly Lock _documentsLock = new();
        private readonly Dictionary<Guid, DocumentGate> _documents = new();
        private readonly SemaphoreSlim _commitSlots = new(MaxConcurrentCommits, MaxConcurrentCommits);

        internal Guid GetClientId(DocumentPackage package, string subject)
        {
            var subjectBytes = MemoryMarshal.AsBytes(subject.AsSpan());
            var identity = new byte[24 + subjectBytes.Length];
            package.ResourceId.TryWriteBytes(identity);
            BinaryPrimitives.WriteInt64LittleEndian(identity.AsSpan(16), package.LifecycleGeneration);
            subjectBytes.CopyTo(identity.AsSpan(24));
            Span<byte> digest = stackalloc byte[32];
            HMACSHA256.HashData(_key, identity, digest);
            digest[8] = (byte)((digest[8] & 0x3f) | 0x80);
            return new Guid(digest[..16]);
        }

        internal int TrackedDocumentCount
        {
            get { lock (_documentsLock) return _documents.Count; }
        }

        internal async ValueTask<IDisposable> EnterCommitAsync(Guid resourceId, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            DocumentGate? gate;
            lock (_documentsLock)
            {
                if (!_documents.TryGetValue(resourceId, out gate))
                {
                    gate = new(resourceId);
                    _documents.Add(resourceId, gate);
                }
                // Count waiters before they begin waiting so the gate survives handoff.
                gate.Users++;
            }

            var enteredDocument = false;
            try
            {
                // Queue on the document before taking a host slot. Both cover lease cleanup.
                await gate.Semaphore.WaitAsync(cancellationToken);
                enteredDocument = true;
                var admission = new CommitAdmission(this, gate);
                await _commitSlots.WaitAsync(cancellationToken);
                return admission;
            }
            catch
            {
                if (enteredDocument) gate.Semaphore.Release();
                ReleaseReference(gate);
                throw;
            }
        }

        private void ReleaseReference(DocumentGate gate)
        {
            lock (_documentsLock)
            {
                if (--gate.Users == 0)
                {
                    _documents.Remove(gate.ResourceId);
                    gate.Semaphore.Dispose();
                }
            }
        }

        private sealed class DocumentGate(Guid resourceId)
        {
            internal Guid ResourceId { get; } = resourceId;
            internal SemaphoreSlim Semaphore { get; } = new(1, 1);
            internal int Users { get; set; }
        }

        private sealed class CommitAdmission(HostParticipants owner, DocumentGate gate) : IDisposable
        {
            private HostParticipants? _owner = owner;

            public void Dispose()
            {
                if (Interlocked.Exchange(ref _owner, null) is not { } participants) return;
                participants._commitSlots.Release();
                gate.Semaphore.Release();
                participants.ReleaseReference(gate);
            }
        }
    }

    private sealed class CommitTransport(CellBridgeInProcessHost host, CellBridgeActor actor, DocumentPackage expected,
        string origin, string pathBase, TimeProvider clock, DateTimeOffset? expiresAt) : ICellBridgeClientTransport
    {
        internal bool LeaseAttempted { get; private set; }
        internal bool UploadAttempted { get; private set; }
        internal AcceptedSave? Accepted { get; private set; }
        internal bool IsExpired => expiresAt <= clock.GetUtcNow();

        internal void CheckExpiry()
        {
            if (IsExpired) throw Failure(HttpStatusCode.Forbidden);
        }

        public async Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request, CancellationToken cancellationToken = default)
        {
            CheckExpiry();
            cancellationToken.ThrowIfCancellationRequested();
            var file = request.Requests.Single();
            file.UseResourceId = true;
            file.ResourceId = expected.ResourceId.ToString("D");
            var operation = file.SubRequests.Single();
            operation.IsBrowserCoauthor = operation.Type == SubRequestType.Coauth &&
                operation.SubRequestDataAttributes.GetValueOrDefault("CoauthRequestType") == "JoinCoauthoring";
            if (operation.IsBrowserCoauthor || operation.Type == SubRequestType.SchemaLock &&
                operation.SubRequestDataAttributes.GetValueOrDefault("SchemaLockRequestType") == "GetLock")
                LeaseAttempted = true;

            if (operation.IsCellUpload != true)
                return await host.ExecuteAsync(request, actor, origin, pathBase, cancellationToken);

            if (UploadAttempted) throw Failure(HttpStatusCode.ServiceUnavailable, outcomeUnknown: true);
            UploadAttempted = true;
            try
            {
                var execution = await host.ExecuteAsync(request, actor, origin, pathBase, cancellationToken);
                if (execution.AcceptedSaves is [var accepted]) Accepted = accepted;
                return execution;
            }
            catch (AcceptedSaveException error)
            {
                if (error.AcceptedSaves is [var accepted]) Accepted = accepted;
                throw;
            }
        }

        public Task<ICellBridgeRealTimeChannel?> TryConnectRealTimeAsync(RealTimeConnectionTarget target,
            CancellationToken cancellationToken = default)
        {
            CheckExpiry();
            return host.CreateRealTimeConnector(actor).TryConnectRealTimeAsync(target, cancellationToken);
        }
    }
}
