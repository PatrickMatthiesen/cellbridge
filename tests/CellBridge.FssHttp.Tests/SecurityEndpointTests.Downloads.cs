using System.IO.Compression;
using System.Net;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.FssHttp.Tests;

public sealed partial class SecurityEndpointTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task PartialDownloadsOpenOnlyChunksCoveringTheRequestedBytes(bool history)
    {
        await using var fixture = await Fixture.Start();
        using var buffer = new MemoryStream();
        buffer.Write(fixture.DownloadBytes);
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true))
        {
            var image = new byte[3 * 1024 * 1024];
            new Random(41).NextBytes(image);
            using var entry = zip.CreateEntry("word/media/data.bin", CompressionLevel.NoCompression).Open();
            entry.Write(image);
        }
        var bytes = buffer.ToArray();
        var state = (await fixture.Service.CreateAsync("/shared/large.docx", bytes, TestActor.Value))!;
        await using var package = await fixture.Service.Provider.Packages.OpenReadAsync(state.Package);
        var slices = Assert.IsType<ChunkMapStream>(package).ChunkMap.Slices;
        Assert.True(slices.Length >= 5);
        int boundary = checked((int)slices[2].StartOffset);
        using var client = fixture.Client("writer");
        foreach (var (first, length) in new[] { (boundary, 1), (boundary - 2, 4), (boundary + 5, 128 * 1024), (bytes.Length - 1, 1) })
        {
            fixture.Content.Opened.Clear();
            using var request = new HttpRequestMessage(HttpMethod.Get, DownloadPath(state, history));
            request.Headers.Range = new(first, first + length - 1);
            using var response = await client.SendAsync(request);
            Assert.Equal(HttpStatusCode.PartialContent, response.StatusCode);
            Assert.Equal(bytes[first..(first + length)], await response.Content.ReadAsByteArrayAsync());
            var expected = slices.Where(s => s.StartOffset < first + length && s.StartOffset + s.Length > first)
                .Select(s => s.ElementHandle).Distinct();
            Assert.Equal(expected, fixture.Content.Opened);
            Assert.Equal(0, fixture.Content.Active);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ConditionalDownloadsUseTagPrecedenceAndSkipUnneededContent(bool history)
    {
        await using var fixture = await Fixture.Start();
        var state = await DownloadDocument(fixture);
        using var client = fixture.Client("writer");
        var path = DownloadPath(state, history);
        var reads = fixture.Content.Reads;
        using var head = await client.SendAsync(new(HttpMethod.Head, path) { Headers = { Range = new(0, 1) } });
        Assert.Equal(HttpStatusCode.OK, head.StatusCode);
        Assert.Equal(fixture.DownloadBytes.Length, head.Content.Headers.ContentLength);
        Assert.Null(head.Content.Headers.ContentRange);
        Assert.Empty(await head.Content.ReadAsByteArrayAsync());
        var tag = head.Headers.ETag!.ToString();
        var modified = head.Content.Headers.LastModified!.Value;
        Assert.Equal(history ? $"\"{state.ResourceId:D}:{state.LifecycleGeneration}:1\"" : state.Etag, tag);

        foreach (var method in new[] { HttpMethod.Get, HttpMethod.Head })
        {
            foreach (var validator in new[] { $"\"other\", W/{tag}", "*" })
            {
                using var request = new HttpRequestMessage(method, path);
                request.Headers.Add("If-None-Match", validator);
                request.Headers.Range = new(long.MaxValue, null);
                using var result = await client.SendAsync(request);
                Assert.Equal(HttpStatusCode.NotModified, result.StatusCode);
                Assert.Equal(tag, result.Headers.ETag?.ToString());
                Assert.Equal(modified, result.Content.Headers.LastModified);
                Assert.Null(result.Content.Headers.ContentRange);
                Assert.True(result.Content.Headers.ContentLength is null or 0);
                Assert.True(result.Headers.CacheControl?.NoStore);
                Assert.Empty(await result.Content.ReadAsByteArrayAsync());
            }
            foreach (var validator in new[] { ("If-Match", $"W/{tag}"),
                ("If-Unmodified-Since", modified.AddSeconds(-1).ToString("R")) })
            {
                using var request = new HttpRequestMessage(method, path);
                request.Headers.Add(validator.Item1, validator.Item2);
                request.Headers.IfNoneMatch.Add(System.Net.Http.Headers.EntityTagHeaderValue.Any);
                using var result = await client.SendAsync(request);
                Assert.Equal(HttpStatusCode.PreconditionFailed, result.StatusCode);
                Assert.Empty(await result.Content.ReadAsByteArrayAsync());
            }
        }
        Assert.Equal(reads, fixture.Content.Reads);

        using var changed = new HttpRequestMessage(HttpMethod.Get, path);
        changed.Headers.IfMatch.Add(new(tag));
        changed.Headers.IfUnmodifiedSince = modified.AddSeconds(-1);
        changed.Headers.IfNoneMatch.Add(new("\"other\""));
        changed.Headers.IfModifiedSince = modified;
        using var response = await client.SendAsync(changed);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.Equal(fixture.DownloadBytes, await response.Content.ReadAsByteArrayAsync());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task DateOnlyRevalidationSkipsOnlyImmutableRevisions(bool history)
    {
        await using var fixture = await Fixture.Start();
        var state = await DownloadDocument(fixture);
        using var client = fixture.Client("writer");
        var path = DownloadPath(state, history);
        using var head = await client.SendAsync(new(HttpMethod.Head, path));
        var modified = head.Content.Headers.LastModified!.Value;

        // Equal dates can mean a second save within the same second. A later
        // validator can mean the new save supplied an older modification time.
        foreach (var validator in new[] { modified, modified.AddSeconds(1) })
        foreach (var method in new[] { HttpMethod.Head, HttpMethod.Get })
        {
            var reads = fixture.Content.Reads;
            using var request = new HttpRequestMessage(method, path);
            request.Headers.IfModifiedSince = validator;
            using var result = await client.SendAsync(request);
            Assert.Equal(history ? HttpStatusCode.NotModified : HttpStatusCode.OK, result.StatusCode);
            Assert.Equal(head.Headers.ETag, result.Headers.ETag);
            Assert.Equal(modified, result.Content.Headers.LastModified);
            if (history || method == HttpMethod.Head)
            {
                Assert.Empty(await result.Content.ReadAsByteArrayAsync());
                Assert.Equal(reads, fixture.Content.Reads);
            }
            else
                Assert.Equal(fixture.DownloadBytes, await result.Content.ReadAsByteArrayAsync());
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task SingleRangesCoverOffsetsSuffixesAndStrongIfRangeValidators(bool history)
    {
        await using var fixture = await Fixture.Start();
        var state = await DownloadDocument(fixture);
        using var client = fixture.Client("writer");
        var path = DownloadPath(state, history) + "?download=true";
        using var head = await client.SendAsync(new(HttpMethod.Head, path));
        var tag = head.Headers.ETag!.ToString();
        var modified = head.Content.Headers.LastModified!.Value;
        var bytes = fixture.DownloadBytes;
        var length = bytes.Length;
        var reads = fixture.Content.Reads;
        foreach (var invalid in new[] { $"bytes={length}-", "bytes=-0", $"bytes={long.MaxValue}-" })
        {
            using var result = await Get(invalid);
            Assert.Equal(HttpStatusCode.RequestedRangeNotSatisfiable, result.StatusCode);
            Assert.Equal($"bytes */{length}", result.Content.Headers.ContentRange?.ToString());
            Assert.Empty(await result.Content.ReadAsByteArrayAsync());
        }
        Assert.Equal(reads, fixture.Content.Reads);

        foreach (var (range, validator, first, last) in new (string, string?, int, int)[]
        {
            ("bytes=2-7", tag, 2, 7),
            ("bytes=-4", null, length - 4, length - 1),
            ($"bytes={length - 3}-", null, length - 3, length - 1),
            ($"bytes=5-{long.MaxValue}", null, 5, length - 1),
            ($"bytes=-{long.MaxValue}", null, 0, length - 1)
        })
        {
            using var result = await Get(range, validator);
            Assert.Equal(HttpStatusCode.PartialContent, result.StatusCode);
            Assert.Equal($"bytes {first}-{last}/{length}", result.Content.Headers.ContentRange?.ToString());
            Assert.Equal(last - first + 1, result.Content.Headers.ContentLength);
            Assert.Equal(bytes[first..(last + 1)], await result.Content.ReadAsByteArrayAsync());
            Assert.Equal("bytes", Assert.Single(result.Headers.AcceptRanges));
            Assert.Equal(tag, result.Headers.ETag?.ToString());
            Assert.Equal(modified, result.Content.Headers.LastModified);
            Assert.Equal(head.Content.Headers.ContentType, result.Content.Headers.ContentType);
            Assert.Equal("attachment", result.Content.Headers.ContentDisposition?.DispositionType);
            Assert.Equal("nosniff", Assert.Single(result.Headers.GetValues("X-Content-Type-Options")));
            Assert.Contains("sandbox", Assert.Single(result.Headers.GetValues("Content-Security-Policy")));
            Assert.True(result.Headers.CacheControl?.NoStore);
        }
        // The current resource can change more than once in an HTTP date's
        // one-second resolution. Even an exact date cannot identify its bytes.
        using (var resumed = await Get("bytes=-4", modified.ToString("R")))
        {
            Assert.Equal(history ? HttpStatusCode.PartialContent : HttpStatusCode.OK, resumed.StatusCode);
            Assert.Equal(history ? bytes[^4..] : bytes, await resumed.Content.ReadAsByteArrayAsync());
            Assert.Equal(history, resumed.Content.Headers.ContentRange is not null);
        }
        foreach (var (range, validator) in new (string, string?)[]
        {
            ("bytes=0-1", $"W/{tag}"), ("bytes=0-1", "\"other\""), ("bytes=0-1", "invalid"),
            ("bytes=0-1", modified.AddSeconds(-1).ToString("R")), ("bytes=0-1", modified.AddSeconds(1).ToString("R")),
            ("bytes=0-2,5-9", null), ("items=0-1", null), ("bytes=invalid", null)
        })
        {
            using var result = await Get(range, validator);
            Assert.Equal(HttpStatusCode.OK, result.StatusCode);
            Assert.Null(result.Content.Headers.ContentRange);
            Assert.Equal(bytes, await result.Content.ReadAsByteArrayAsync());
        }

        async Task<HttpResponseMessage> Get(string range, string? validator = null)
        {
            using var request = new HttpRequestMessage(HttpMethod.Get, path);
            request.Headers.TryAddWithoutValidation("Range", range);
            if (validator is not null) request.Headers.TryAddWithoutValidation("If-Range", validator);
            return await client.SendAsync(request);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task RangeAndValidatorsDescribeOneRevisionAcrossConcurrentSave(bool explicitCopy)
    {
        await using var fixture = await Fixture.Start();
        var state = await DownloadDocument(fixture);
        using var client = fixture.Client("writer");
        using var gate = fixture.Content.BlockNextOpen();
        using var request = new HttpRequestMessage(HttpMethod.Get, explicitCopy ? state.Path + "?download=true" : state.Path);
        request.Headers.Range = new(10, null);
        request.Headers.IfRange = new(new System.Net.Http.Headers.EntityTagHeaderValue(state.Etag));
        var pending = client.SendAsync(request);
        await gate.Entered.Task.WaitAsync(TimeSpan.FromSeconds(5));
        var replacement = MinimalDocx.Create("Changed while reading");
        try
        {
            Assert.True((await new SharedDocumentLocks(fixture.Service).ApplyAsync(state.ResourceId,
                HostLockOperation.Acquire, "write", TestActor.Value)).Success);
            using var stream = new MemoryStream(replacement);
            await fixture.Service.SaveWholeFileAsync(state.ResourceId, stream, "publish", TestActor.Value, "write");
        }
        finally { gate.Release(); }
        using var response = await pending;
        if (explicitCopy)
        {
            // The retry sees a new base, so the old If-Range requires the full replacement.
            Assert.Equal(HttpStatusCode.OK, response.StatusCode);
            Assert.NotEqual(state.Etag, response.Headers.ETag?.ToString());
            Assert.Equal(replacement, await response.Content.ReadAsByteArrayAsync());
        }
        else
        {
            Assert.Equal(HttpStatusCode.PartialContent, response.StatusCode);
            Assert.Equal(state.Etag, response.Headers.ETag?.ToString());
            Assert.Equal(fixture.DownloadBytes[10..], await response.Content.ReadAsByteArrayAsync());
        }
        using var current = await client.GetAsync(state.Path);
        Assert.NotEqual(state.Etag, current.Headers.ETag?.ToString());
        Assert.Equal(replacement, await current.Content.ReadAsByteArrayAsync());
        using var historical = await client.GetAsync(DownloadPath(state, true));
        Assert.Equal(fixture.DownloadBytes, await historical.Content.ReadAsByteArrayAsync());
    }

    [Theory]
    [InlineData(false, HttpStatusCode.Forbidden)]
    [InlineData(true, HttpStatusCode.NotFound)]
    public async Task RevocationDuringRangeReconstructionHidesSelectedMetadata(bool history, HttpStatusCode denied)
    {
        await using var fixture = await Fixture.Start(options => options.ConcealUnauthorizedDownloads = false);
        var state = await DownloadDocument(fixture);
        using var client = fixture.Client("reader");
        using var gate = fixture.Content.BlockNextOpen();
        using var request = new HttpRequestMessage(HttpMethod.Get, DownloadPath(state, history));
        request.Headers.Range = new(0, 3);
        var pending = client.SendAsync(request);
        await gate.Entered.Task.WaitAsync(TimeSpan.FromSeconds(5));
        try { await TestStorage.SetPermissionsAsync(fixture.Service.Provider, state.ResourceId, state.Security); }
        finally { gate.Release(); }

        using var result = await pending;
        Assert.Equal(denied, result.StatusCode);
        Assert.Null(result.Headers.ETag);
        Assert.Null(result.Content.Headers.LastModified);
        Assert.Null(result.Content.Headers.ContentRange);
        Assert.Empty(await result.Content.ReadAsByteArrayAsync());
        Assert.Equal(0, fixture.Content.Active);
    }

    [Fact]
    public async Task WrongHistoryGenerationCannotRevealValidatorsOrOpenContent()
    {
        await using var fixture = await Fixture.Start();
        var state = await DownloadDocument(fixture);
        using var client = fixture.Client("writer");
        var reads = fixture.Content.Reads;
        foreach (var method in new[] { HttpMethod.Get, HttpMethod.Head })
        {
            using var request = new HttpRequestMessage(method, DownloadPath(state with { LifecycleGeneration = state.LifecycleGeneration + 1 }, true));
            request.Headers.IfNoneMatch.Add(System.Net.Http.Headers.EntityTagHeaderValue.Any);
            using var result = await client.SendAsync(request);
            Assert.Equal(HttpStatusCode.NotFound, result.StatusCode);
            Assert.Null(result.Headers.ETag);
            Assert.Null(result.Content.Headers.LastModified);
        }
        Assert.Equal(reads, fixture.Content.Reads);
    }
}
