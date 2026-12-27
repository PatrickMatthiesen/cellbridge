namespace CellBridge.Client.Excel;

public sealed partial class ExcelWorkbookSession
{
    // Only the gate owner touches history. A synchronous reader arriving during a network
    // operation can use the last published revision without waiting on the transport.
    private ReadView _view = null!;

    private ReadView Capture()
    {
        var current = Volatile.Read(ref _view);
        if (current.Revision == _document.Revision)
            return current;
        if (!_gate.TryEnter())
            return Volatile.Read(ref _view);
        try
        {
            var snapshot = _document.BorrowOfficeRevision();
            if (_view.Revision != snapshot.Revision)
                Remember(snapshot);
            return _view;
        }
        finally { _gate.Release(); }
    }

    private void Publish(OfficePackageRevision snapshot)
    {
        var available = _limits.MaxSessionBytes - _retainedBytes - (_unresolved?.Package.Length ?? 0);
        if (_view is null || _view.Revision != snapshot.Revision || _view.Available != available)
            Volatile.Write(ref _view, new ReadView(snapshot, _limits, available));
    }

    private void Release()
    {
        // A pending proposal or an eviction can change the budget without changing the revision.
        Publish(_view.Source);
        _gate.Release();
    }

    // Cache detached projections, never live archives or caller-provided collections.
    // Standard commands and legacy reads differ in how they resolve worksheet parts.
    private sealed class ReadView(OfficePackageRevision source, ExcelWorkbookLimits limits, long available)
    {
        private ExcelWorkbookSummary? _summary;
        private (uint Sheet, string Range, int Limit, ExcelCell[] Cells)? _range;
        private bool _validated;
        private (ExcelDocumentCommand Command, string Version, bool CanEdit, int Limit, ExcelDocumentResult Result)? _command;

        internal OfficePackageRevision Source => source;
        internal string Revision => source.Revision;
        internal long Available => available;
        private RawOfficeZip.Snapshot Package => source.Package;

        // Keep only small results between operations. Large ranges still use the full operation budget.
        private bool Cacheable(IReadOnlyList<ExcelSheet>? sheets, IReadOnlyList<ExcelCell>? cells, string? range)
        {
            var remaining = Math.Min(4L * 1024 * 1024, available / 16) - (range?.Length ?? 0) * 2L;
            foreach (var sheet in sheets ?? [])
                if ((remaining -= 64L + sheet.Name.Length * 2L) < 0)
                    return false;
            foreach (var cell in cells ?? [])
                if ((remaining -= 200L + (cell.Value.RawValue?.Length ?? 0) * 2L +
                    (cell.CachedValue?.RawValue?.Length ?? 0) * 2L) < 0)
                    return false;
            return remaining >= 0;
        }

        internal string Validate()
        {
            lock (this)
            {
                if (!_validated)
                {
                    using var workbook = new ExcelPackage(Package, limits, new(available), requireStandardWorkbook: true);
                    workbook.Worksheets();
                    _validated = true;
                }
                return Revision;
            }
        }

        internal ExcelWorkbookSummary Summary()
        {
            lock (this)
            {
                if (_summary is null)
                {
                    using var workbook = new ExcelPackage(Package, limits, new(available));
                    var sheets = workbook.ListSheets();
                    if (!Cacheable(sheets, null, null))
                        return new(Revision, sheets, workbook.Date1904);
                    _summary = new(Revision, sheets, workbook.Date1904);
                }
                return _summary with { Sheets = _summary.Sheets.ToArray() };
            }
        }

        internal ExcelRangeSnapshot Range(uint sheetId, string range, int maxCells)
        {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxCells);
            var limit = Math.Min(maxCells, limits.MaxCellsPerOperation);
            lock (this)
            {
                if (_range is { } cached && cached.Sheet == sheetId && cached.Range == range && cached.Limit == limit)
                    return new(Revision, cached.Cells.ToList());

                var budget = new PackageMemoryBudget(available);
                using var workbook = new ExcelPackage(Package, limits, budget);
                var cells = ExcelWorkbook.ReadRange(workbook.Sheet(sheetId), range, limit, budget);
                if (Cacheable(null, cells, range))
                    _range = (sheetId, range, limit, cells.ToArray());
                return new(Revision, cells);
            }
        }

        internal (ExcelDocumentResult Result, OfficePackageUpdate? Updated) Execute(ExcelDocumentCommand command,
            string version, bool canEdit, int maxReadCells, CancellationToken cancellationToken)
        {
            var settings = limits with { MaxSessionBytes = available + Package.Length };
            if (command.IsWrite)
                return ExcelDocumentPackage.Execute(Package, command, version, canEdit, settings, maxReadCells, cancellationToken);

            lock (this)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (_command is { } hit && hit.Command == command && hit.Version == version &&
                    hit.CanEdit == canEdit && hit.Limit == maxReadCells)
                    return (Copy(hit.Result), null);

                var (result, _) = ExcelDocumentPackage.Execute(Package, command, version, canEdit, settings, maxReadCells, cancellationToken);
                if (result.Status == ExcelDocumentStatus.Success)
                {
                    _validated = true;
                    if (Cacheable(result.Sheets, result.Cells, command.Range))
                        _command = (command, version, canEdit, maxReadCells, Copy(result));
                }
                return (result, null);
            }

            static ExcelDocumentResult Copy(ExcelDocumentResult result) =>
                result with { Sheets = result.Sheets?.ToList(), Cells = result.Cells?.ToList() };
        }
    }
}
