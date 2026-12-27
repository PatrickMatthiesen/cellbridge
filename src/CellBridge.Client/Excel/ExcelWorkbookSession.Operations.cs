using System.Net;
using System.Security.Cryptography;
using System.Text;
using CellBridge.AspNetCore;

namespace CellBridge.Client.Excel;

public sealed partial class ExcelWorkbookSession
{
    private bool _operationOutcomeUnknown;

    public Task<ExcelDocumentResult> ExecuteAsync(ExcelDocumentCommand command, CancellationToken cancellationToken = default) =>
        ExecuteAsync(command, _limits.MaxCellsPerOperation, cancellationToken);

    /// <summary>Executes a typed operation with a caller-provided maximum for a range read.</summary>
    public async Task<ExcelDocumentResult> ExecuteAsync(ExcelDocumentCommand command, int maxReadCells,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(command);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxReadCells);
        if (!command.IsValid())
            return ExcelDocumentPackage.InvalidCommand();

        await _gate.WaitAsync(cancellationToken).ConfigureAwait(ConfigureAwaitOptions.ForceYielding);
        try
        {
            if (_operationOutcomeUnknown || _unresolved is not null)
                return UnknownOperationOutcome();

            if (command.IsWrite)
            {
                if (_document.IsReader)
                    return AccessDenied();
                if (!CanWriteOperations)
                    return UnsupportedProvider();

                var existing = Remember(_document.BorrowOfficeRevision());
                if (OperationVersion(existing.Revision) != command.Version)
                {
                    if (_history.Any(snapshot => OperationVersion(snapshot.Revision) == command.Version))
                        return OperationConflict(OperationVersion(existing.Revision));
                    return new(ExcelDocumentStatus.BaseRevisionUnavailable,
                        "The supplied Excel version is unavailable. Read the workbook again.", OperationVersion(existing.Revision));
                }
            }

            var current = Remember(await (command.IsWrite ? _document.SyncOfficeAsync(explicitSync: false, cancellationToken) :
                _document.SyncOfficeAsync(explicitSync: true, cancellationToken)).ConfigureAwait(false));
            if (command.IsWrite && !CanWriteOperations)
                return UnsupportedProvider();

            var (result, updated) = _view.Execute(command,
                OperationVersion(current.Revision), CanWriteOperations, maxReadCells, cancellationToken);
            if (!command.IsWrite && result.CanEdit is true && !_document.IsEagerWriter)
                result = result with { CanEdit = null };
            return updated is null ? result :
                await CommitOperationAsync(new(current.Revision, updated, result.AddedSheetId, IsTyped: true),
                    cancellationToken).ConfigureAwait(false);
        }
        catch (Exception error) when (RequestFailure(error) is { } failure)
        {
            return failure;
        }
        finally { Release(); }
    }

    /// <summary>Resends the retained typed proposal with its original version, request identity, and package.</summary>
    public async Task<ExcelDocumentResult> RetryPendingOperationAsync(CancellationToken cancellationToken = default)
    {
        await _gate.WaitAsync(cancellationToken).ConfigureAwait(ConfigureAwaitOptions.ForceYielding);
        try
        {
            if (_unresolved is not { IsTyped: true } pending)
                return _operationOutcomeUnknown ? UnknownOperationOutcome() :
                    new(ExcelDocumentStatus.InvalidCommand, "There is no retained typed Excel proposal.");
            if (!_document.CanRetryConditionalCommit)
                return UnknownOperationOutcome();
            return await CommitOperationAsync(pending, cancellationToken).ConfigureAwait(false);
        }
        catch (Exception error) when (RequestFailure(error) is { } failure)
        {
            return failure;
        }
        finally { Release(); }
    }

    private async Task<ExcelDocumentResult> CommitOperationAsync(Proposal proposal, CancellationToken cancellationToken)
    {
        CellBridgeCommitResult commit;
        try
        {
            commit = await SendProposalAsync(proposal, cancellationToken).ConfigureAwait(false);
        }
        catch (Exception error) when (_unresolved is { IsTyped: true } &&
            error is IOException or HttpRequestException or InvalidOperationException or OperationCanceledException)
        {
            _operationOutcomeUnknown = true;
            cancellationToken.ThrowIfCancellationRequested();
            return UnknownOperationOutcome();
        }

        _operationOutcomeUnknown = commit.Status == CellBridgeCommitStatus.OutcomeUnknown;
        if (_operationOutcomeUnknown)
            return UnknownOperationOutcome();
        return commit.Succeeded
            ? new(ExcelDocumentStatus.Success, Version: OperationVersion(commit.Revision), CanEdit: true,
                AddedSheetId: proposal.AddedSheetId)
            : OperationConflict();
    }

    private bool CanWriteOperations => !_document.IsReader && _document.SupportsConditionalReview &&
        Guid.TryParse(_document.ResourceId, out var resource) && resource != Guid.Empty;

    private string OperationVersion(string revision)
    {
        var uri = _document.DocumentUri;
        var identity = Guid.TryParse(_document.ResourceId, out var resource) ? resource.ToString("D") : uri.AbsolutePath;
        var data = $"office-excel-v1\n{uri.GetLeftPart(UriPartial.Authority)}\n{identity}\n{revision}";
        return Convert.ToHexStringLower(SHA256.HashData(Encoding.UTF8.GetBytes(data)));
    }

    private static ExcelDocumentResult? RequestFailure(Exception error) => error switch
    {
        HttpRequestException { StatusCode: HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden } => AccessDenied(),
        CellBridgeProtocolException { IsSoapFault: false } protocol when protocol.ErrorCode == "FileUnauthorizedAccess" ||
            protocol.ErrorCode == $"HResult {CellBridgeAuthorization.AccessDeniedHResult}" => AccessDenied(),
        HttpRequestException { StatusCode: HttpStatusCode.NotFound } or CellBridgeProtocolException
            { IsSoapFault: false, ErrorCode: "FileNotExistsOrCannotBeCreated" } =>
            new(ExcelDocumentStatus.NotFound, "The workbook was not found."),
        HttpRequestException or CellBridgeProtocolException or IOException or InvalidDataException =>
            new(ExcelDocumentStatus.RequestFailed, "The Office provider could not complete the Excel operation."),
        _ => null,
    };

    private static ExcelDocumentResult AccessDenied() =>
        new(ExcelDocumentStatus.AccessDenied, "The session does not allow access to the requested Excel operation.");

    private static ExcelDocumentResult UnsupportedProvider() => new(ExcelDocumentStatus.Unsupported,
        "Excel writes require an Office provider with conditional writes and stable resource identity.", CanEdit: false);

    private static ExcelDocumentResult OperationConflict(string? version = null) =>
        new(ExcelDocumentStatus.Conflict, "The workbook version changed. Read the workbook again.", version);

    private static ExcelDocumentResult UnknownOperationOutcome() => new(ExcelDocumentStatus.OutcomeUnknown,
        "The Excel write outcome is unknown. Reopen the workbook and inspect its contents before editing.");
}
