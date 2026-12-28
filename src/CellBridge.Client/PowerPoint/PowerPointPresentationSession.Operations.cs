using System.Buffers.Text;
using System.Net;
using System.Security.Cryptography;
using System.Text;
using CellBridge.AspNetCore;

namespace CellBridge.Client.PowerPoint;

public sealed partial class PowerPointPresentationSession
{
    private readonly CellBridgeDocumentSession _document;
    private readonly string _versionPrefix;
    private readonly SessionGate _commandGate = new();
    private bool _hasPendingOperation;
    private OfficeWriteResult? _writeRequiringRefresh;

    private bool CanEdit => !_document.IsReader && _document.SupportsConditionalReview &&
        Guid.TryParse(_document.ResourceId, out _);
    private bool? KnownEditPermission => CanEdit ? _document.IsEagerWriter ? true : null : false;

    public Task<PowerPointDocumentResult> ExecuteAsync(PowerPointDocumentCommand command,
        CancellationToken cancellationToken = default) => InSessionAsync(async () =>
    {
        if (PowerPointDocumentPackage.Validate(command) is { } message)
            return new PowerPointDocumentResult(PowerPointDocumentStatus.InvalidCommand, message);
        if (_session.HasPendingCommit)
            return PendingOutcome();

        if (PowerPointDocumentPackage.IsRead(command.Operation))
        {
            try
            {
                var revision = await _session.SyncAsync(cancellationToken).ConfigureAwait(false);
                var result = _session.Read(package => PowerPointDocumentPackage.ExecuteSnapshot(package, command,
                    GetVersion(revision), CanEdit, cancellationToken).Result);
                if (result.Status == PowerPointDocumentStatus.Success)
                    _writeRequiringRefresh = null;
                return WithKnownEditPermission(result);
            }
            catch (Exception error) when (IsOperationError(error, cancellationToken))
            {
                return MapError(error);
            }
        }

        if (_writeRequiringRefresh is { } blocked)
            return MapWriteResult(blocked);
        if (_document.IsReader)
            return new(PowerPointDocumentStatus.AccessDenied, "The presentation is read-only.", CanEdit: false);
        if (!CanEdit)
            return UnsupportedProvider();
        if (GetRevision(command.Version!) is not { } baseRevision)
            return BaseUnavailable(_session.Revision);

        return await WriteOperationAsync(async () =>
        {
            PowerPointDocumentResult? resultWithoutProposal = null;
            var result = await TrackWriteAsync(_session.ApplyAsync(baseRevision, (_, current) =>
            {
                var (result, updatedPackage) = PowerPointDocumentPackage.ExecuteSnapshot(current, command,
                    GetVersion(baseRevision), canEdit: true, cancellationToken);
                if (updatedPackage is null)
                    resultWithoutProposal = result;
                return new(updatedPackage, [], result.AddedSlideId);
            }, cancellationToken, requireExactRevision: true)).ConfigureAwait(false);

            return resultWithoutProposal is { } prepared ? WithKnownEditPermission(prepared) : MapWriteResult(result);
        }, cancellationToken).ConfigureAwait(false);
    }, cancellationToken);

    /// <summary>Retries an unresolved command with its original base revision and package.</summary>
    public Task<PowerPointDocumentResult> RetryPendingOperationAsync(CancellationToken cancellationToken = default) =>
        InSessionAsync(() =>
        {
            if (!_hasPendingOperation)
                return Task.FromResult(_writeRequiringRefresh is { } blocked ? MapWriteResult(blocked) :
                    new PowerPointDocumentResult(PowerPointDocumentStatus.InvalidCommand,
                        "There is no unresolved PowerPoint command to retry."));
            if (!_document.CanRetryConditionalCommit)
                return Task.FromResult(PendingOutcome());

            return WriteOperationAsync(async () => MapWriteResult(
                await TrackWriteAsync(_session.RetryPendingCommitAsync(cancellationToken)).ConfigureAwait(false)),
                cancellationToken);
        }, cancellationToken);

    private async Task<PowerPointDocumentResult> WriteOperationAsync(Func<Task<PowerPointDocumentResult>> write,
        CancellationToken cancellationToken)
    {
        try
        {
            return await write().ConfigureAwait(false);
        }
        catch (Exception error) when (IsOperationError(error, cancellationToken))
        {
            return _session.HasPendingCommit ? PendingOutcome() : MapError(error);
        }
        finally
        {
            _hasPendingOperation = _session.HasPendingCommit;
        }
    }

    private async Task<TResult> InSessionAsync<TResult>(Func<Task<TResult>> action,
        CancellationToken cancellationToken)
    {
        await _commandGate.WaitAsync(cancellationToken).ConfigureAwait(false);
        try { return await action().ConfigureAwait(false); }
        finally { _commandGate.Release(); }
    }

    private PowerPointDocumentResult MapWriteResult(OfficeWriteResult result) => result.Status switch
    {
        OfficeWriteStatus.Success => new(PowerPointDocumentStatus.Success, Version: GetVersion(result.Revision),
            CanEdit: true, AddedSlideId: result.AddedSlideId),
        OfficeWriteStatus.Conflict => new(PowerPointDocumentStatus.Conflict,
            "The presentation has changed. Read the current version.", GetVersion(result.Revision), KnownEditPermission),
        OfficeWriteStatus.BaseRevisionUnavailable => BaseUnavailable(result.Revision),
        OfficeWriteStatus.RetryExhausted => new(PowerPointDocumentStatus.RetryExhausted,
            "The PowerPoint command could not commit.", GetVersion(result.Revision), KnownEditPermission),
        OfficeWriteStatus.OutcomeUnknown when _session.HasPendingCommit => PendingOutcome(),
        OfficeWriteStatus.OutcomeUnknown => new(PowerPointDocumentStatus.OutcomeUnknown,
            result.Detail ?? "The save outcome is unknown. Read the presentation before editing."),
        OfficeWriteStatus.AcknowledgedButUnverified => new(PowerPointDocumentStatus.AcknowledgedButUnverified,
            result.Detail ?? "The save was acknowledged. Read the presentation to verify its content before editing."),
        OfficeWriteStatus.ContentMismatch => new(PowerPointDocumentStatus.ContentMismatch,
            result.Detail ?? "The saved content differs from the proposal. Read the presentation before editing."),
        _ => new(PowerPointDocumentStatus.RequestFailed, "The Office provider returned an unrecognized write status."),
    };

    private async Task<OfficeWriteResult> TrackWriteAsync(Task<OfficeWriteResult> write)
    {
        var result = await write.ConfigureAwait(false);
        if (!_session.HasPendingCommit && result.Status is
            OfficeWriteStatus.OutcomeUnknown or OfficeWriteStatus.AcknowledgedButUnverified or OfficeWriteStatus.ContentMismatch)
            _writeRequiringRefresh = result;
        return result;
    }

    private PowerPointDocumentResult MapError(Exception error) => error switch
    {
        CellBridgeQueryException query => new(PowerPointDocumentStatus.RequestFailed, query.Context),
        _ when IsAccessDenied(error) =>
            new(PowerPointDocumentStatus.AccessDenied, "The server denied access to the PowerPoint presentation.",
                CanEdit: false),
        HttpRequestException { StatusCode: HttpStatusCode.NotFound } or CellBridgeProtocolException
            { IsSoapFault: false, ErrorCode: "FileNotExistsOrCannotBeCreated" } =>
            new(PowerPointDocumentStatus.NotFound, "The PowerPoint presentation was not found."),
        NotSupportedException when !_document.SupportsConditionalReview => UnsupportedProvider(),
        _ when PowerPointDocumentPackage.IsPackageError(error) =>
            new(PowerPointDocumentStatus.Unsupported, "The command cannot process this PowerPoint presentation."),
        _ => new(PowerPointDocumentStatus.RequestFailed, "The PowerPoint request failed."),
    };

    private static bool IsAccessDenied(Exception error) => error is
        HttpRequestException { StatusCode: HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden } ||
        error is CellBridgeProtocolException { IsSoapFault: false } protocol &&
        (protocol.ErrorCode is "FileUnauthorizedAccess" or "AccessDenied" ||
            protocol.ErrorCode == $"HResult {CellBridgeAuthorization.AccessDeniedHResult}");

    private static bool IsOperationError(Exception error, CancellationToken cancellationToken) =>
        error is OperationCanceledException ? !cancellationToken.IsCancellationRequested :
            error is HttpRequestException or IOException or TimeoutException or InvalidOperationException ||
            PowerPointDocumentPackage.IsPackageError(error);

    private PowerPointDocumentResult BaseUnavailable(string revision) => new(PowerPointDocumentStatus.BaseRevisionUnavailable,
        "The supplied PowerPoint version is unavailable. Read the current version.", GetVersion(revision), KnownEditPermission);

    private PowerPointDocumentResult WithKnownEditPermission(PowerPointDocumentResult result) =>
        result.CanEdit == true ? result with { CanEdit = KnownEditPermission } : result;

    private static PowerPointDocumentResult UnsupportedProvider() => new(PowerPointDocumentStatus.Unsupported,
        "PowerPoint writes require an Office provider with conditional writes and stable resource identity.", CanEdit: false);

    private static PowerPointDocumentResult PendingOutcome() => new(PowerPointDocumentStatus.OutcomeUnknown,
        "The save outcome is unknown. Resolve the pending proposal before reading or editing the presentation.");

    private string GetVersion(string revision) => _versionPrefix + Base64Url.EncodeToString(Encoding.UTF8.GetBytes(revision));

    private string? GetRevision(string version)
    {
        if (!version.StartsWith(_versionPrefix, StringComparison.Ordinal))
            return null;

        Span<byte> bytes = stackalloc byte[64];
        if (!Base64Url.TryDecodeFromChars(version.AsSpan(_versionPrefix.Length), bytes, out int length) || length == 0)
            return null;

        var revision = Encoding.UTF8.GetString(bytes[..length]);
        return string.Equals(version, GetVersion(revision), StringComparison.Ordinal) ? revision : null;
    }

    private static string MakeVersionPrefix(CellBridgeDocumentSession document)
    {
        var uri = document.DocumentUri;
        var identity = Guid.TryParse(document.ResourceId, out var resourceId)
            ? $"resource:{uri.GetLeftPart(UriPartial.Authority)}/{resourceId:D}"
            : $"uri:{uri.GetLeftPart(UriPartial.Query)}";
        return "pptx-office." + Base64Url.EncodeToString(SHA256.HashData(Encoding.UTF8.GetBytes(identity))) + ".";
    }
}
