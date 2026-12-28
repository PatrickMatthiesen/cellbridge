using System.Net;
using CellBridge.AspNetCore;

namespace CellBridge.Client.Word;

/// <summary>Lists and decides tracked changes for a single Word document.</summary>
public interface IWordReviewSession
{
    Task<WordReviewResult> ListAsync(CancellationToken cancellationToken = default);

    /// <summary>Decides one tracked change at the exact version returned by <see cref="ListAsync"/>.</summary>
    Task<WordReviewResult> DecideAsync(string version, int source, string id, WordReviewDecision decision,
        CancellationToken cancellationToken = default);
}

public enum WordReviewStatus
{
    Success,
    Conflict,
    BaseRevisionUnavailable,
    NotFound,
    Unsupported,
    AccessDenied,
    RequestFailed,
    RetryExhausted,
    OutcomeUnknown,
    /// <summary>The provider acknowledged the save, but verification could not complete.</summary>
    AcknowledgedButUnverified,
    /// <summary>Verification found different content from the submitted document.</summary>
    ContentMismatch,
}

/// <param name="Status">The result of the review operation.</param>
/// <param name="Message">An optional description of the result.</param>
/// <param name="Version">The document version associated with the result, if available.</param>
/// <param name="CanReview">Whether the caller can review the document. Null means permission was not determined.</param>
/// <param name="Revisions">The tracked changes, if available.</param>
public sealed record WordReviewResult(WordReviewStatus Status, string? Message = null, string? Version = null,
    bool? CanReview = null, IReadOnlyList<WordTrackedChange>? Revisions = null);

/// <summary>Adapts a caller-owned Office document session. Decisions require a writer-capable session.</summary>
public sealed class OfficeWordReviewSession(CellBridgeDocumentSession document) : IWordReviewSession
{
    private readonly WordDocumentSession _word = new(document);
    private readonly SessionGate _gate = new();
    private bool _used;
    private WordReviewResult? _decisionRequiringRefresh;

    public async Task<WordReviewResult> ListAsync(CancellationToken cancellationToken = default)
    {
        await _gate.WaitAsync(cancellationToken).ConfigureAwait(false);
        try
        {
            if (_word.HasPendingCommit)
                return PendingOutcome(_word.Revision);
            if (_used)
                await _word.SyncAsync(cancellationToken).ConfigureAwait(false);
            _used = true;

            bool reviewUnavailable = document.IsReader || !document.SupportsConditionalReview;
            var revisions = _word.ListTrackedChanges();
            _decisionRequiringRefresh = null;
            return new(WordReviewStatus.Success, Version: _word.Revision, CanReview: reviewUnavailable ? false : null,
                Revisions: reviewUnavailable ? revisions.Select(change => change with { CanReview = false }).ToArray() : revisions);
        }
        finally { _gate.Release(); }
    }

    public async Task<WordReviewResult> DecideAsync(string version, int source, string id, WordReviewDecision decision,
        CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(version);
        ArgumentException.ThrowIfNullOrWhiteSpace(id);
        ArgumentOutOfRangeException.ThrowIfNegative(source);
        if (decision is not (WordReviewDecision.Accept or WordReviewDecision.Reject))
            throw new ArgumentOutOfRangeException(nameof(decision));

        await _gate.WaitAsync(cancellationToken).ConfigureAwait(false);
        try
        {
            _used = true;
            return await DecideCoreAsync(version, source, id, decision, cancellationToken).ConfigureAwait(false);
        }
        finally { _gate.Release(); }
    }

    private async Task<WordReviewResult> DecideCoreAsync(string version, int source, string id, WordReviewDecision decision,
        CancellationToken cancellationToken)
    {
        if (_word.HasPendingCommit)
            return PendingOutcome(_word.Revision);
        if (_decisionRequiringRefresh is { } blocked)
            return blocked;
        if (document.IsReader)
            return new(WordReviewStatus.Unsupported, "Office review writes require a writer-capable document session.");
        if (!document.SupportsConditionalReview)
            return UnsupportedProvider();
        if (!string.Equals(version, _word.Revision, StringComparison.Ordinal))
            return BaseUnavailable(_word.Revision);

        var target = _word.ListTrackedChanges().FirstOrDefault(change => change.Source == source && change.Id == id);
        if (target is null)
            return new(WordReviewStatus.NotFound, "The requested Word revision was not found.");
        if (!target.CanReview)
            return new(WordReviewStatus.Unsupported, "The requested Word revision cannot be reviewed.");

        OfficeWriteResult result;
        try
        {
            result = await _word.ReviewAsync(source, id, decision, version, cancellationToken).ConfigureAwait(false);
        }
        catch (NotSupportedException) when (!document.SupportsConditionalReview)
        {
            return UnsupportedProvider();
        }
        catch (Exception error) when (_word.HasPendingCommit &&
            error is OperationCanceledException or HttpRequestException or IOException or InvalidOperationException)
        {
            return PendingOutcome(_word.Revision);
        }
        catch (HttpRequestException error) when (error.StatusCode is HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden)
        {
            return new(WordReviewStatus.AccessDenied, "The server denied write access to the Word document.");
        }
        catch (CellBridgeProtocolException error) when (!error.IsSoapFault &&
            (error.ErrorCode == "FileUnauthorizedAccess" || error.ErrorCode == $"HResult {CellBridgeAuthorization.AccessDeniedHResult}"))
        {
            return new(WordReviewStatus.AccessDenied, "The server denied write access to the Word document.");
        }
        WordReviewResult review = result.Status switch
        {
            OfficeWriteStatus.Success => new(WordReviewStatus.Success, Version: result.Revision),
            OfficeWriteStatus.Conflict => new(WordReviewStatus.Conflict,
                "The Word document changed. List revisions again before reviewing.", result.Revision),
            OfficeWriteStatus.BaseRevisionUnavailable => BaseUnavailable(result.Revision),
            OfficeWriteStatus.RetryExhausted => new(WordReviewStatus.RetryExhausted,
                "The Word review could not commit because the document changed.", result.Revision),
            OfficeWriteStatus.OutcomeUnknown when _word.HasPendingCommit => PendingOutcome(result.Revision),
            OfficeWriteStatus.OutcomeUnknown => new(WordReviewStatus.OutcomeUnknown,
                result.Detail ?? "The review outcome is unknown. List revisions before reviewing again.", result.Revision),
            OfficeWriteStatus.AcknowledgedButUnverified => new(WordReviewStatus.AcknowledgedButUnverified,
                result.Detail ?? "The save was acknowledged. List revisions to verify the document before reviewing again.",
                result.Revision),
            OfficeWriteStatus.ContentMismatch => new(WordReviewStatus.ContentMismatch,
                result.Detail ?? "The saved content differs from the proposal. List revisions before reviewing again.",
                result.Revision),
            _ => new(WordReviewStatus.RequestFailed, "The Word review returned an unrecognized status."),
        };
        if (!_word.HasPendingCommit && result.Status is
            OfficeWriteStatus.OutcomeUnknown or OfficeWriteStatus.AcknowledgedButUnverified or OfficeWriteStatus.ContentMismatch)
            _decisionRequiringRefresh = review;
        return review;
    }

    private static WordReviewResult UnsupportedProvider() => new(WordReviewStatus.Unsupported,
        "Office review writes require a CellBridge server with conditional review support.");

    private static WordReviewResult BaseUnavailable(string version) => new(WordReviewStatus.BaseRevisionUnavailable,
        "The supplied Word revision version is unavailable. List revisions again before reviewing.", version);

    private static WordReviewResult PendingOutcome(string version) => new(WordReviewStatus.OutcomeUnknown,
        "The review outcome is unknown. Reopen the document and list revisions before attempting another review.", version);
}
