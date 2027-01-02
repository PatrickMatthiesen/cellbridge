using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Http.Extensions;
using Microsoft.Extensions.Caching.Memory;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Net.Http.Headers;
using static CellBridge.FssHttpB.GenericPartitionGraphSnapshot.DeferredBlobInfo;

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
        OneNoteStandaloneDocument? notebookExport = null;
        (OneNoteDeferredOffsetCache Cache, string Key, Dictionary<ExGuid, int> Offsets)? pendingOffsets = null;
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
                    // A concurrent checkpoint can change the base. Discard the previous selection and transfer.
                    selection = null;
                    prefix = default;
                    notebook = null;
                    notebookExport = null;
                    pendingOffsets = null;
                    exportError = null;
                }
            }
        }
        catch (OcsWordDownloadConflictException)
        {
            return Results.Conflict();
        }
        catch (UnauthorizedAccessException)
        {
            return revision.HasValue || context.RequestServices.GetRequiredService<CellBridgeOptions>().ConcealUnauthorizedDownloads
                ? Results.NotFound() : Results.StatusCode(StatusCodes.Status403Forbidden);
        }
        catch (KeyNotFoundException)
        {
            return Results.NotFound();
        }

        // Wait for the service's final permission and lifecycle check before disclosing metadata.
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
        if (pendingOffsets is { } entry)
        {
            context.RequestAborted.ThrowIfCancellationRequested();
            entry.Cache.Set(entry.Key, entry.Offsets);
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
                var store = await OneNoteOnlinePackage.ReadMetadataAsync(content, notebook.HostFileExtension!, service.Provider.Limits, ct);
                if (store.PendingCells.Count != 0)
                {
                    exportError = StatusCodes.Status409Conflict;
                    return;
                }
                try
                {
                    // Use the same byte representation for all ranges of this immutable revision.
                    var seedHex = notebook.ContentSha256 ?? notebook.PackageDigest;
                    var seed = new Guid(Convert.FromHexString(seedHex.AsSpan(0, 32)));
                    var deferred = store.Graph.DeferredBlobs;
                    if (deferred.Values.Any(info => info.FileDataOffset == UnknownFileDataOffset))
                    {
                        var offsetCache = context.RequestServices?.GetService<OneNoteDeferredOffsetCache>();
                        string cacheKey = $"{notebook.PackageDigest}:{notebook.ContentSha256 ?? ""}";
                        IReadOnlyDictionary<ExGuid, int>? knownOffsets = null;
                        offsetCache?.TryGet(cacheKey, out knownOffsets);
                        if (content is ChunkMapStream chunkStream)
                        {
                            var probes = deferred.Values
                                .Where(info => info.FileDataOffset == UnknownFileDataOffset &&
                                    (knownOffsets is null || !knownOffsets.ContainsKey(info.Id)))
                                .Select(info => (info.PayloadOffset,
                                    (long)Math.Min(OneNoteStandaloneWriter.DeferredBlobProbeSize, info.PayloadLength))).ToArray();
                            if (probes.Length > 0) chunkStream.PlanBatchReads(probes);
                        }
                        // A cache miss records every unknown offset in this package.
                        var probedOffsets = offsetCache is not null && knownOffsets is null ? new Dictionary<ExGuid, int>() : null;
                        notebookExport = await OneNoteStandaloneWriter.BuildAsync(store, content, seed, knownOffsets, probedOffsets, ct);
                        if (offsetCache is not null && probedOffsets is { Count: > 0 })
                            pendingOffsets = (offsetCache, cacheKey, probedOffsets);
                    }
                    else notebookExport = await OneNoteStandaloneWriter.BuildAsync(store, content, seed, ct);

                    ct.ThrowIfCancellationRequested();
                    StorageLimits.Check("standalone OneNote bytes", notebookExport.Length, service.Provider.Limits.MaxDocumentBytes);
                    selection = Select(context.Request, selection!.Path, selection.Tag, selection.Modified, notebookExport.Length);
                    if (HttpMethods.IsGet(context.Request.Method))
                    {
                        if (selection.Status == StatusCodes.Status206PartialContent)
                        {
                            var range = selection.Range!;
                            long rangeStart = range.From!.Value;
                            await notebookExport.VerifyRangeAsync(rangeStart, range.To!.Value - rangeStart + 1, ct);
                        }
                        else if (selection.Status == StatusCodes.Status200OK)
                        {
                            // Keep pre-header probes near the start of the export so the chunk cache can
                            // serve the initial writes. The writer verifies later attachments as it reaches them.
                            await notebookExport.VerifyRangeAsync(0, Math.Min(notebookExport.Length, 4L * 1024 * 1024), ct);
                        }
                    }
                }
                catch (Exception ex) when (ex is NotSupportedException or InvalidDataException)
                {
                    pendingOffsets = null;
                    exportError = StatusCodes.Status422UnprocessableEntity;
                    return;
                }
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
}

internal sealed class OneNoteDeferredOffsetCache : IDisposable
{
    private const int SizeLimit = 16 * 1024;
    private readonly MemoryCache cache = new(new MemoryCacheOptions { SizeLimit = SizeLimit });

    internal bool TryGet(string key, out IReadOnlyDictionary<ExGuid, int>? offsets) => cache.TryGetValue(key, out offsets);

    internal void Set(string key, Dictionary<ExGuid, int> offsets)
    {
        int size = offsets.Count + 1;
        if (size <= SizeLimit)
            cache.Set(key, offsets, new MemoryCacheEntryOptions { Size = size, SlidingExpiration = TimeSpan.FromMinutes(10) });
    }

    public void Dispose() => cache.Dispose();
}
