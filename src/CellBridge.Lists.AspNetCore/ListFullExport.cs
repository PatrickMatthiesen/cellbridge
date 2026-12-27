using System.Globalization;
using System.Runtime.CompilerServices;
using CellBridge.Lists;
using Microsoft.AspNetCore.Http;

namespace CellBridge.Lists.AspNetCore;

internal static class ListFullExport
{
    private const int MaxRows = 10_000;
    private const int MaxPageSize = 500;
    private const int MaxFileBytes = 32 * 1024 * 1024;
    private const string Changed = "The list changed while the export was being generated.";

    internal static async Task<IResult> Export(HttpState s, bool xlsx)
    {
        s.CheckQuery();
        var request = await s.Read<ExportRequest>();
        if (request.SchemaVersion <= 0) throw HttpState.Invalid();
        if (s.Engine is not IListExportVersionProvider versions)
            throw new ListException(ListFailure.NotSupported, "The engine does not track full-view export consistency.");

        var baseline = await Version();
        var definition = await s.Definition();
        ListSpreadsheetExchange.CheckVersion(request.SchemaVersion, definition.SchemaVersion);
        var query = s.Query(request.Query, null, definition);
        var available = definition.Fields.ToDictionary(field => field.Id);
        if (request.VisibleFields.Count > available.Count) throw HttpState.Invalid();
        if (xlsx && request.VisibleFields.Count > 16_382)
            throw new ListException(ListFailure.Limit, "The export exceeds the XLSX column limit.");
        var fields = request.VisibleFields.Select(id => available.Remove(id, out var field)
            ? field
            : throw HttpState.Invalid()).ToArray();

        // Stage a bounded file so clients only receive an attachment after the last version check.
        var fileOptions = new FileStreamOptions
        {
            Mode = FileMode.CreateNew, Access = FileAccess.ReadWrite, Share = FileShare.None,
            Options = FileOptions.Asynchronous | FileOptions.DeleteOnClose | FileOptions.SequentialScan,
        };
        if (!OperatingSystem.IsWindows()) fileOptions.UnixCreateMode = UnixFileMode.UserRead | UnixFileMode.UserWrite;
        var file = new FileStream(Path.Combine(Path.GetTempPath(), Path.GetRandomFileName()), fileOptions);
        var count = 0;
        try
        {
            await ListExtract.Write(new ExportStream(file, s.Ct), fields, ReadRecords(s.Ct), xlsx, s.Ct);
            await file.FlushAsync(s.Ct);
            if (await Version() != baseline) throw Conflict();

            s.Context.Response.Headers["X-CellBridge-Export-Count"] = count.ToString(CultureInfo.InvariantCulture);
            s.Context.Response.Headers["X-CellBridge-Schema-Version"] = definition.SchemaVersion.ToString(CultureInfo.InvariantCulture);
            file.Position = 0;
            s.Context.Response.RegisterForDisposeAsync(file);
            return xlsx
                ? Results.File(file, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "records.xlsx")
                : Results.File(file, "text/csv; charset=utf-8", "records.csv");
        }
        catch
        {
            await file.DisposeAsync();
            throw;
        }

        Task<string> Version() => versions.GetExportVersionAsync(s.Actor, s.Workspace, s.List, s.Ct);

        async IAsyncEnumerable<ListRecord> ReadRecords([EnumeratorCancellation] CancellationToken ct)
        {
            var ids = new HashSet<Guid>();
            var currentQuery = query with { Limit = Math.Min(MaxPageSize, s.Options.Limits.MaxPageSize) };
            while (true)
            {
                RecordPage page;
                try
                {
                    page = await s.Engine.QueryAsync(s.Actor, s.Workspace, s.List, currentQuery, ct);
                }
                catch (ListException exception) when (exception.Failure == ListFailure.Validation)
                {
                    if (currentQuery.AfterRecordId is not null || await Version() != baseline) throw Conflict();
                    throw;
                }

                s.CheckSchema(definition, page);
                foreach (var record in page.Records)
                {
                    ct.ThrowIfCancellationRequested();
                    if (!ids.Add(record.Id)) throw Conflict();
                    if (++count > MaxRows) throw new ListException(ListFailure.Limit, "The full view exceeds the export row limit.");
                    yield return record;
                }

                if (page.NextRecordId is not { } cursor) yield break;
                if (page.Records.Count == 0 || page.Records[^1].Id != cursor)
                    throw Conflict();
                if (count == MaxRows) throw new ListException(ListFailure.Limit, "The full view exceeds the export row limit.");
                currentQuery = currentQuery with { AfterRecordId = cursor };
            }
        }
    }

    private static ListException Conflict() => new(ListFailure.Conflict, Changed);

    private sealed record ExportRequest(ListQuery Query, IReadOnlyList<Guid> VisibleFields, long SchemaVersion);

    // Expose an append-only stream so ZIP offsets do not permit writes outside the staging limit.
    private sealed class ExportStream(Stream target, CancellationToken ct) : Stream
    {
        private int _written;
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() { ct.ThrowIfCancellationRequested(); target.Flush(); }
        public override Task FlushAsync(CancellationToken cancellationToken) => target.FlushAsync(ct);
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => Write(buffer.AsSpan(offset, count));
        public override void Write(ReadOnlySpan<byte> buffer)
        {
            Reserve(buffer.Length);
            target.Write(buffer);
        }
        public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) =>
            WriteAsync(buffer.AsMemory(offset, count), cancellationToken).AsTask();
        public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default)
        {
            Reserve(buffer.Length);
            return target.WriteAsync(buffer, ct);
        }
        private void Reserve(int count)
        {
            ct.ThrowIfCancellationRequested();
            if (count > MaxFileBytes - _written) throw new ListException(ListFailure.Limit, "The file exceeds the export byte limit.");
            _written += count;
        }
    }
}
