using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Http.Extensions;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Net.Http.Headers;

namespace CellBridge.AspNetCore;

internal static class DocumentDelivery
{
    public static async Task<IResult> SendAsync(HttpContext context, CellBridgeDocumentService service,
        CellBridgeActor actor, DocumentIdentity identity, ulong? revision = null, long? generation = null)
    {
        context.Response.Headers.CacheControl = "private, no-store";
        Selection? selection = null;
        ReadOnlyMemory<byte> prefix = default;
        DocumentPackage? notebook = null;
        OneNoteExportLease? notebookExport = null;
        int? exportError = null;
        DocumentDownload? download;
        var copies = revision is null && HttpMethods.IsGet(context.Request.Method) &&
            context.Request.Query["download"] == "true"
            ? context.RequestServices.GetService<OcsWordDownload>() : null;
        try
        {
            for (var attempt = 0; ; attempt++)
            {
                try
                {
                    (download, _) = await service.OpenDocumentIfAsync(identity, revision, actor, ShouldOpen, context.RequestAborted,
                        PrepareTransferAsync, includeZipIndex: false, openCurrentCopy: copies is null ? null : OpenCopyAsync);
                    break;
                }
                catch (OcsWordDownloadConflictException) when (attempt == 0)
                {
                    // A concurrent checkpoint can change the base. Select both parts again.
                    selection = null;
                    prefix = default;
                }
            }
        }
        catch (OcsWordDownloadConflictException)
        {
            return Results.Conflict();
        }
        catch (UnauthorizedAccessException)
        {
            notebookExport?.Dispose();
            return revision.HasValue || context.RequestServices.GetRequiredService<CellBridgeOptions>().ConcealUnauthorizedDownloads
                ? Results.NotFound() : Results.StatusCode(StatusCodes.Status403Forbidden);
        }
        catch (KeyNotFoundException)
        {
            notebookExport?.Dispose();
            return Results.NotFound();
        }
        catch
        {
            notebookExport?.Dispose();
            throw;
        }

        // Wait for the service's final permission and lifecycle check before disclosing metadata.
        using (notebookExport)
        await using (download)
        {
            context.RequestAborted.ThrowIfCancellationRequested();
            if (selection is null) return Results.NotFound();
            if (exportError is { } status) return Results.StatusCode(status);
            selection.Apply(context);
            if (download is not null)
            {
                if (notebookExport is not null && HttpMethods.IsGet(context.Request.Method))
                {
                    if (selection.Status == StatusCodes.Status200OK)
                        await notebookExport.WriteRangeAsync(0, notebookExport.Length, context.Response.Body, context.RequestAborted);
                    else if (selection.Status == StatusCodes.Status206PartialContent)
                    {
                        var range = selection.Range!;
                        await notebookExport.WriteRangeAsync(range.From!.Value,
                            range.To!.Value - range.From.Value + 1, context.Response.Body, context.RequestAborted);
                    }
                }
                else if (prefix.Length != 0)
                {
                    await context.Response.Body.WriteAsync(prefix, context.RequestAborted);
                    if (notebook is null && context.Response.ContentLength > prefix.Length)
                        await StreamCopyOperation.CopyToAsync(download.Content, context.Response.Body,
                            context.Response.ContentLength - prefix.Length, context.RequestAborted);
                }
            }
        }
        return Results.Empty;

        async ValueTask<(Stream? Copy, bool OpenBase)> OpenCopyAsync(DocumentHead head, CancellationToken ct)
        {
            var copy = await copies!.RefreshAsync(head, actor, ct);
            if (copy is null)
                return (null, selection!.Status is StatusCodes.Status200OK or StatusCodes.Status206PartialContent);
            var (content, tag) = copy.Value;
            try
            {
                StorageLimits.Check("document bytes", content.Length, service.Provider.Limits.MaxDocumentBytes);
                // Pending edits have no published modification time. Only the copy's ETag identifies its bytes.
                selection = Select(context.Request, head.Path, new(tag), null, content.Length);
                return (content, false);
            }
            catch
            {
                await content.DisposeAsync();
                throw;
            }
        }

        // The first physical read can block. Recheck access after it completes and
        // before sending either the selected headers or any bytes to the client.
        async ValueTask PrepareTransferAsync(Stream content, CancellationToken ct)
        {
            if (notebook is not null)
            {
                var cacheKey = new OneNoteExportKey(notebook.ResourceId, notebook.LifecycleGeneration,
                    notebook.RevisionNumber, notebook.PackageDigest, notebook.ContentSha256, service.Provider.Limits);
                notebookExport = OneNoteExportCache.TryRent(cacheKey);
                if (notebookExport is null)
                {
                    var store = await OneNoteOnlinePackage.ReadAsync(content, notebook.HostFileExtension!, service.Provider.Limits, ct);
                    if (store.PendingCells.Count != 0)
                    {
                        exportError = StatusCodes.Status409Conflict;
                        return;
                    }
                    byte[] exported;
                    try
                    {
                        // Keep a single byte representation for all ranges of this immutable revision.
                        var seedHex = notebook.ContentSha256 ?? notebook.PackageDigest;
                        var seed = new Guid(Convert.FromHexString(seedHex.AsSpan(0, 32)));
                        exported = OneNoteStandaloneWriter.Write(store, seed);
                    }
                    catch (Exception ex) when (ex is NotSupportedException or InvalidDataException)
                    {
                        exportError = StatusCodes.Status422UnprocessableEntity;
                        return;
                    }
                    ct.ThrowIfCancellationRequested();
                    StorageLimits.Check("standalone OneNote bytes", exported.Length, service.Provider.Limits.MaxDocumentBytes);
                    notebookExport = OneNoteExportCache.StoreAndRent(cacheKey, exported);
                }
                else
                {
                    StorageLimits.Check("standalone OneNote bytes", notebookExport.Length, service.Provider.Limits.MaxDocumentBytes);
                }
                selection = Select(context.Request, selection!.Path, selection.Tag, selection.Modified, notebookExport.Length);
                return;
            }
            if (selection!.Status is not (StatusCodes.Status200OK or StatusCodes.Status206PartialContent)) return;
            var start = selection.Range?.From ?? 0;
            var length = selection.Range?.To is { } end ? end - start + 1 : selection.Length;
            content.Position = start;
            var buffer = GC.AllocateUninitializedArray<byte>((int)Math.Min(length, 64 * 1024));
            await content.ReadExactlyAsync(buffer, ct);
            prefix = buffer;
        }

        bool ShouldOpen(DocumentHead head, DocumentPackage package, DateTime modifiedUtc)
        {
            if (generation.HasValue && generation != package.LifecycleGeneration) return false;
            StorageLimits.Check("document bytes", package.Length, service.Provider.Limits.MaxDocumentBytes);
            var tag = revision.HasValue
                ? FormattableString.Invariant($"\"{head.ResourceId:D}:{package.LifecycleGeneration}:{revision}\"")
                : head.Etag;
            var modified = new DateTimeOffset(modifiedUtc.Ticks - modifiedUtc.Ticks % TimeSpan.TicksPerSecond, TimeSpan.Zero);
            selection = Select(context.Request, revision.HasValue ? null : head.Path, new(tag), modified, package.Length);
            if (package.IsOneNoteOnline)
            {
                // Conditions depend on the selected revision. Range and length
                // depend on the standalone file, including for HEAD.
                notebook = package;
                return selection.Status is not (StatusCodes.Status304NotModified or StatusCodes.Status412PreconditionFailed);
            }
            // The stored ETag and length cannot decide conditions or ranges for pending edits.
            if (copies is not null && service.CanProjectWordCopy(head)) return true;
            return HttpMethods.IsGet(context.Request.Method) &&
                selection.Status is StatusCodes.Status200OK or StatusCodes.Status206PartialContent;
        }
    }

    private static Selection Select(HttpRequest request, string? path, EntityTagHeaderValue tag,
        DateTimeOffset? modified, long length)
    {
        var headers = request.GetTypedHeaders();
        var full = new Selection(path, tag, modified, length, StatusCodes.Status200OK);
        // RFC 9110 section 13.2.2 gives each tag condition precedence over its date counterpart.
        if (headers.IfMatch is { Count: > 0 } match
            ? !match.Any(item => item.Equals(EntityTagHeaderValue.Any) || item.Compare(tag, useStrongComparison: true))
            : headers.IfUnmodifiedSince < modified)
            return full with { Status = StatusCodes.Status412PreconditionFailed };
        // A current document can be saved twice in one second or carry a
        // client-supplied modification time. Only history is immutable by URL.
        if (headers.IfNoneMatch is { Count: > 0 } none
            ? none.Any(item => item.Equals(EntityTagHeaderValue.Any) || item.Compare(tag, useStrongComparison: false))
            : path is null && headers.IfModifiedSince >= modified)
            return full with { Status = StatusCodes.Status304NotModified };

        // Serve a single byte range. Ignore other units, malformed or multiple ranges, and Range on HEAD.
        if (!HttpMethods.IsGet(request.Method) || request.Headers.Range is not [string rawRange] ||
            rawRange.Contains(',') || headers.Range is not { Ranges.Count: 1 } range ||
            !range.Unit.Equals("bytes", StringComparison.OrdinalIgnoreCase)) return full;
        if (request.Headers.ContainsKey(HeaderNames.IfRange))
        {
            var condition = headers.IfRange;
            if (condition?.EntityTag is { } expected
                ? !expected.Compare(tag, useStrongComparison: true)
                : path is not null || condition?.LastModified != modified) return full;
        }

        var item = range.Ranges.Single();
        var start = item.From ?? Math.Max(0, length - item.To!.Value);
        if (start >= length)
            return full with { Status = StatusCodes.Status416RangeNotSatisfiable, Range = new(length) };
        var end = item.From.HasValue && item.To.HasValue ? Math.Min(item.To.Value, length - 1) : length - 1;
        return full with { Status = StatusCodes.Status206PartialContent, Range = new(start, end, length) };
    }

    private sealed record Selection(string? Path, EntityTagHeaderValue Tag, DateTimeOffset? Modified, long Length,
        int Status, ContentRangeHeaderValue? Range = null)
    {
        public void Apply(HttpContext context)
        {
            var response = context.Response;
            response.StatusCode = Status;
            var headers = response.GetTypedHeaders();
            headers.ETag = Tag;
            headers.LastModified = Modified;
            response.Headers.AcceptRanges = "bytes";
            if (Range is not null) headers.ContentRange = Range;
            if (Status == StatusCodes.Status200OK) response.ContentLength = Length;
            if (Status == StatusCodes.Status206PartialContent) response.ContentLength = Range!.To - Range.From + 1;
            response.Headers["X-Content-Type-Options"] = "nosniff";
            response.Headers.ContentSecurityPolicy = "sandbox; default-src 'none'";
            if (Path is not null) ApplyCurrent(context, Path);
            else
            {
                response.ContentType = "application/octet-stream";
                response.Headers.ContentDisposition = "attachment";
            }
        }
    }

    private static void ApplyCurrent(HttpContext context, string path)
    {
        // Only Office formats are returned with their native media types. Arbitrary
        // imported or renamed content must not execute in the application's origin.
        var type = OfficeDocumentFormat.ForPath(path)?.MediaType;
        context.Response.ContentType = type ?? "application/octet-stream";
        if (type is null || context.Request.Query["download"] == "true")
            context.Response.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment")
            { FileNameStar = Path.GetFileName(path) }.ToString();
    }

    private readonly record struct OneNoteExportKey(Guid ResourceId, long LifecycleGeneration, ulong RevisionNumber,
        string PackageDigest, string? ContentSha256, StorageLimits Limits);

    private sealed class OneNoteExportLease(OneNoteExportEntry entry) : IDisposable
    {
        private OneNoteExportEntry? _entry = entry;
        public long Length => _entry?.Length ?? 0;

        public async ValueTask WriteRangeAsync(long offset, long length, Stream destination, CancellationToken ct)
        {
            var entry = _entry ?? throw new ObjectDisposedException(nameof(OneNoteExportLease));
            await entry.WriteRangeAsync(offset, length, destination, ct);
        }

        public void Dispose() => Interlocked.Exchange(ref _entry, null)?.Release();
    }

    private sealed class OneNoteExportEntry
    {
        private readonly byte[]? _inline;
        private readonly FileStream? _file;
        private int _refCount = 1; // 1 for cache ownership

        public long Length { get; }

        private OneNoteExportEntry(ReadOnlySpan<byte> data)
        {
            Length = data.Length;
            var path = Path.Combine(Path.GetTempPath(), "cellbridge-onenote-export-" + Guid.NewGuid().ToString("N") + ".tmp");
            var file = ConfidentialFileSystem.CreateFile(path,
                options: FileOptions.Asynchronous | FileOptions.RandomAccess | FileOptions.DeleteOnClose, bufferSize: 1);
            try
            {
                RandomAccess.Write(file.SafeFileHandle, data, 0);
                _file = file;
            }
            catch
            {
                file.Dispose();
                throw;
            }
        }

        private OneNoteExportEntry(byte[] inline)
        {
            _inline = inline;
            Length = inline.Length;
        }

        internal static OneNoteExportEntry Create(byte[] data, bool allowDiskSpill)
        {
            if (!allowDiskSpill)
                return new OneNoteExportEntry(data);
            try { return new OneNoteExportEntry(data.AsSpan()); }
            catch (IOException) { return new OneNoteExportEntry(data); }
            catch (UnauthorizedAccessException) { return new OneNoteExportEntry(data); }
        }

        public bool TryAddRef()
        {
            while (true)
            {
                int current = Volatile.Read(ref _refCount);
                if (current <= 0) return false;
                if (Interlocked.CompareExchange(ref _refCount, current + 1, current) == current) return true;
            }
        }

        public void Release()
        {
            if (Interlocked.Decrement(ref _refCount) == 0)
                _file?.Dispose();
        }

        public async ValueTask WriteRangeAsync(long offset, long length, Stream destination, CancellationToken ct)
        {
            if (_inline is not null)
            {
                await destination.WriteAsync(_inline.AsMemory((int)offset, (int)length), ct);
                return;
            }
            var buffer = System.Buffers.ArrayPool<byte>.Shared.Rent((int)Math.Min(length, 64 * 1024));
            try
            {
                long pos = offset;
                long remaining = length;
                while (remaining > 0)
                {
                    int toRead = (int)Math.Min(remaining, buffer.Length);
                    int read = await RandomAccess.ReadAsync(_file!.SafeFileHandle, buffer.AsMemory(0, toRead), pos, ct);
                    if (read == 0) throw new EndOfStreamException("Unexpected end of cached OneNote export.");
                    await destination.WriteAsync(buffer.AsMemory(0, read), ct);
                    pos += read;
                    remaining -= read;
                }
            }
            finally
            {
                System.Buffers.ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
            }
        }
    }

    private static class OneNoteExportCache
    {
        private const int MaxEntries = 16;
        private const long MaxTotalBytes = 128L * 1024 * 1024;
        private const int DiskSpillThresholdBytes = 256 * 1024;
        private static readonly Lock Gate = new();
        private static readonly Dictionary<OneNoteExportKey, LinkedListNode<(OneNoteExportKey Key, OneNoteExportEntry Entry)>> Map = [];
        private static readonly LinkedList<(OneNoteExportKey Key, OneNoteExportEntry Entry)> Lru = [];
        private static long _totalBytes;

        internal static OneNoteExportLease? TryRent(OneNoteExportKey key)
        {
            lock (Gate)
            {
                if (!Map.TryGetValue(key, out var node)) return null;
                if (!node.Value.Entry.TryAddRef()) return null;
                if (node != Lru.Last)
                {
                    Lru.Remove(node);
                    Lru.AddLast(node);
                }
                return new OneNoteExportLease(node.Value.Entry);
            }
        }

        internal static OneNoteExportLease StoreAndRent(OneNoteExportKey key, byte[] exported)
        {
            if (exported.Length > MaxTotalBytes)
                return new OneNoteExportLease(OneNoteExportEntry.Create(exported, allowDiskSpill: false));
            var created = OneNoteExportEntry.Create(exported, exported.Length > DiskSpillThresholdBytes);
            List<OneNoteExportEntry>? evicted = null;
            lock (Gate)
            {
                if (Map.TryGetValue(key, out var existing) && existing.Value.Entry.TryAddRef())
                {
                    created.Release();
                    return new OneNoteExportLease(existing.Value.Entry);
                }
                while ((Map.Count >= MaxEntries || _totalBytes + created.Length > MaxTotalBytes) && Lru.First is { } oldest)
                {
                    Map.Remove(oldest.Value.Key);
                    Lru.RemoveFirst();
                    _totalBytes -= oldest.Value.Entry.Length;
                    (evicted ??= []).Add(oldest.Value.Entry);
                }
                created.TryAddRef(); // Caller lease ref in addition to cache ownership ref
                Map[key] = Lru.AddLast((key, created));
                _totalBytes += created.Length;
            }
            if (evicted is not null)
                foreach (var old in evicted) old.Release();
            return new OneNoteExportLease(created);
        }
    }
}
