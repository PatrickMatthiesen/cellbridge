using System.Buffers.Binary;
using System.Diagnostics;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json.Nodes;
using CellBridge.AspNetCore;
using CellBridge.Editors.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Lists;
using CellBridge.Lists.PostgreSql;
using CellBridge.Lists.SqlServer;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.Storage.PostgreSql;
using CellBridge.TestFixtures;
using CellBridge.TestInfrastructure;
using CellBridge.WebDemo;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Hosting.Server;
using Microsoft.AspNetCore.Hosting.Server.Features;
using Microsoft.AspNetCore.Http;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using System.Net.Http.Json;
using System.Text.Json;
using Npgsql;
using OpenMcdf;
using CompoundStorage = OpenMcdf.Storage;

internal static class FormatAndCollaborationDiagnostics
{
    private static readonly CellBridgeActor DocOwner = new(new("bench:owner", "owner", "Owner"), CanCreate: true);
    private static readonly CellBridgeActor DocReader = new(new("bench:reader", "reader", "Reader"));
    private static readonly ListActor ListOwner = new("bench:owner");
    private static readonly ListActor ListReader = new("bench:reader");

    public static async Task<int> RunAsync(string[] args)
    {
        var suite = args.FirstOrDefault() ?? "all";
        if (args.Length > 1 || suite is not ("all" or "macro" or "onenote" or "lists" or "lists-pg" or "lists-sql" or "web"))
        {
            Console.Error.WriteLine("Usage: --perf-suite [all|macro|onenote|lists|lists-pg|lists-sql|web]");
            return 2;
        }

        using var deadline = new CancellationTokenSource(TimeSpan.FromMinutes(15));
        var ct = deadline.Token;

        Console.WriteLine($"Runtime: {RuntimeInformation.FrameworkDescription}, {RuntimeInformation.OSDescription}, CPUs={Environment.ProcessorCount}");
        Console.WriteLine("Allocations are mean process-wide managed bytes per operation. SQL counts are mean client executions per operation with each Npgsql batch counted once.");
        if (suite is "all" or "macro" or "onenote")
            Console.WriteLine("Content counts use the generic IContentStore path over an in-memory store. Opened and submitted bytes are handle lengths, including repeat opens and deduplicated writes.");
        Console.WriteLine();

        if (suite is "all" or "macro")
        {
            await RunMacroBenchmarksAsync(ct);
            DiagnosticMeasurements.WritePeakRss("macro");
        }
        if (suite is "all" or "onenote")
        {
            await RunOneNoteBenchmarksAsync(ct);
            DiagnosticMeasurements.WritePeakRss("onenote");
        }
        if (suite is "all" or "lists" or "lists-pg")
        {
            await RunListsPostgreSqlBenchmarksAsync(ct);
            DiagnosticMeasurements.WritePeakRss("lists-pg");
        }
        if (suite is "all" or "lists" or "lists-sql")
        {
            await RunListsSqlServerBenchmarksAsync(ct);
            DiagnosticMeasurements.WritePeakRss("lists-sql");
        }
        if (suite is "all" or "web")
        {
            await RunWebAndDiscussionBenchmarksAsync(ct);
            DiagnosticMeasurements.WritePeakRss("web");
        }

        return 0;
    }

    private static async Task RunMacroBenchmarksAsync(CancellationToken ct)
    {
        Console.WriteLine("=== Macro-enabled Office saves (.xlsm / .docm / .pptm, 16 MiB of synthetic stored media entries each) ===");
        const int mediaCount = 16;
        const int mediaBytesEach = 1024 * 1024;

        foreach (var ext in new[] { ".xlsm", ".docm", ".pptm" })
        {
            var (baseParts, mainPart, mainRels, projectPath) = CreateCanonicalMacroParts(ext, mediaCount, mediaBytesEach);
            var originalBytes = WriteZipWithStoredMedia(baseParts);

            // A) Unchanged-VBA incremental delta save
            {
                var content = new CountingContentStore(new InMemoryContentStore());
                var provider = new StorageProvider(new InMemoryDocumentRepository(content), content);
                var service = new CellBridgeDocumentService(provider);
                var head = (await service.CreateAsync($"/shared/heavy{ext}", originalBytes, DocOwner, ct))!;
                var initialGraph = await QueryGraphAsync(service, head, ct);

                // Warm up 1 edit
                var (warmBytes, warmReq) = BuildMacroDeltaSave(ext, baseParts, originalBytes, initialGraph, mainPart, mainRels, projectPath,
                    editIndex: 1, triggerVbaPreservation: false);
                var warmExec = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, warmReq, new Dictionary<string, string>(), DocOwner, ct);
                Check(warmExec.AcceptedSaves.Length == 1, $"warm unchanged-VBA save failed for {ext}");
                var graph1 = await QueryGraphAsync(service, warmExec.State, ct);

                GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
                const int iters = 3;
                var samples = new List<double>(iters);
                long totalAlloc = 0, totalReadBytes = 0, totalReadOps = 0, totalWrittenBytes = 0, totalWrittenOps = 0;

                var currentGraph = graph1;
                var currentBytes = warmBytes;
                var currentHead = warmExec.State;
                for (int i = 0; i < iters; i++)
                {
                    var (nextBytes, req) = BuildMacroDeltaSave(ext, baseParts, currentBytes, currentGraph, mainPart, mainRels, projectPath,
                        editIndex: i + 2, triggerVbaPreservation: false);
                    content.Reset();
                    long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
                    long t0 = Stopwatch.GetTimestamp();
                    var exec = await service.ExecuteAsync(currentHead.ResourceId, DocumentPartitionKind.FileContents, req, new Dictionary<string, string>(), DocOwner, ct);
                    double elapsedMs = Stopwatch.GetElapsedTime(t0).TotalMilliseconds;
                    long alloc = GC.GetTotalAllocatedBytes(precise: true) - allocBefore;
                    Check(exec.AcceptedSaves.Length == 1, $"unchanged-VBA save failed for {ext}: {exec.Response.SubResponses.FirstOrDefault()?.Error?.ErrorMessage}");
                    samples.Add(elapsedMs);
                    totalAlloc += alloc;
                    totalReadBytes += content.BytesRead;
                    totalReadOps += content.ReadOps;
                    totalWrittenBytes += content.BytesWritten;
                    totalWrittenOps += content.WriteOps;
                    currentHead = exec.State;
                    currentBytes = nextBytes;
                    currentGraph = await QueryGraphAsync(service, currentHead, ct);
                }
                await using var saved = await provider.Packages.OpenReadAsync(currentHead.Package, ct);
                Check((await SHA256.HashDataAsync(saved, ct)).AsSpan().SequenceEqual(SHA256.HashData(currentBytes)),
                    $"Unchanged-VBA delta did not save the requested {ext} package");
                Console.WriteLine($"  macro-delta-unchanged-vba {ext,-5} | p50={DiagnosticMeasurements.Median(samples),7:F1} ms | alloc={totalAlloc / iters / 1024.0 / 1024.0,6:F2} MiB | opened={totalReadBytes / iters / 1024.0,8:F1} KiB ({totalReadOps / (double)iters:F1} calls) | submitted={totalWrittenBytes / iters / 1024.0,8:F1} KiB ({totalWrittenOps / (double)iters:F1} calls)");
            }

            // B) VBA-preservation rewrite save (triggers MacroPackagePreservation.PreserveAsync)
            {
                var content = new CountingContentStore(new InMemoryContentStore());
                var provider = new StorageProvider(new InMemoryDocumentRepository(content), content);
                var service = new CellBridgeDocumentService(provider);
                var head = (await service.CreateAsync($"/shared/preserve{ext}", originalBytes, DocOwner, ct))!;
                var initialGraph = await QueryGraphAsync(service, head, ct);

                // Warm up 1 edit
                var (_, warmReq) = BuildMacroDeltaSave(ext, baseParts, originalBytes, initialGraph, mainPart, mainRels, projectPath,
                    editIndex: 1, triggerVbaPreservation: true);
                content.Reset();
                var warmExec = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, warmReq, new Dictionary<string, string>(), DocOwner, ct);
                long firstRewriteWriteBytes = content.BytesWritten;
                Check(warmExec.AcceptedSaves.Length == 1, $"warm preserve-VBA save failed for {ext}: {warmExec.Response.SubResponses.FirstOrDefault()?.Error?.ErrorMessage}");
                var warmSavedBytes = await ReadPackageBytesAsync(provider, warmExec.State.Package, ct);
                bool mediaBitIdentical = VerifyMacroRewrite(originalBytes, warmSavedBytes, projectPath, baseParts[projectPath]);

                GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
                const int iters = 3;
                var samples = new List<double>(iters);
                long totalAlloc = 0, totalReadBytes = 0, totalReadOps = 0, totalWrittenBytes = 0, totalWrittenOps = 0;

                var currentHead = warmExec.State;
                var currentBytes = warmSavedBytes;
                var currentGraph = await QueryGraphAsync(service, currentHead, ct);
                for (int i = 0; i < iters; i++)
                {
                    var (_, req) = BuildMacroDeltaSave(ext, baseParts, currentBytes, currentGraph, mainPart, mainRels, projectPath,
                        editIndex: i + 2, triggerVbaPreservation: true);
                    content.Reset();
                    long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
                    long t0 = Stopwatch.GetTimestamp();
                    var exec = await service.ExecuteAsync(currentHead.ResourceId, DocumentPartitionKind.FileContents, req, new Dictionary<string, string>(), DocOwner, ct);
                    double elapsedMs = Stopwatch.GetElapsedTime(t0).TotalMilliseconds;
                    long alloc = GC.GetTotalAllocatedBytes(precise: true) - allocBefore;
                    Check(exec.AcceptedSaves.Length == 1, $"preserve-VBA save failed for {ext}: {exec.Response.SubResponses.FirstOrDefault()?.Error?.ErrorMessage}");
                    samples.Add(elapsedMs);
                    totalAlloc += alloc;
                    totalReadBytes += content.BytesRead;
                    totalReadOps += content.ReadOps;
                    totalWrittenBytes += content.BytesWritten;
                    totalWrittenOps += content.WriteOps;
                    currentHead = exec.State;
                    currentBytes = await ReadPackageBytesAsync(provider, currentHead.Package, ct);
                    mediaBitIdentical &= VerifyMacroRewrite(originalBytes, currentBytes, projectPath, baseParts[projectPath]);
                    currentGraph = await QueryGraphAsync(service, currentHead, ct);
                }
                Console.WriteLine($"  macro-preserve-rewrite    {ext,-5} | p50={DiagnosticMeasurements.Median(samples),7:F1} ms | alloc={totalAlloc / iters / 1024.0 / 1024.0,6:F2} MiB | opened={totalReadBytes / iters / 1024.0,8:F1} KiB ({totalReadOps / (double)iters:F1} calls) | firstSubmitted={firstRewriteWriteBytes / 1024.0,8:F1} KiB | steadySubmitted={totalWrittenBytes / iters / 1024.0,8:F1} KiB ({totalWrittenOps / (double)iters:F1} calls) | rawMediaBitIdentical={mediaBitIdentical}");
            }
        }
        Console.WriteLine();
    }

    private static async Task RunOneNoteBenchmarksAsync(CancellationToken ct)
    {
        Console.WriteLine("=== 2. OneNote Online Sync (12 MiB attachment-heavy .one), Standalone Export & Notebook Discovery ===");
        var (store, pageCell, textObjectId, initialRevision) = CreateHeavyOneNoteSection(attachmentCount: 12, attachmentBytesEach: 1024 * 1024);
        var headerCell = store.Graph.Roots.Single(r => !r.Cell.Equals(store.DataCell)).Cell;

        var content = new CountingContentStore(new InMemoryContentStore());
        var provider = new StorageProvider(new InMemoryDocumentRepository(content), content);
        var service = new CellBridgeDocumentService(provider);
        var head = (await service.CreateOneNoteFileAsync("/shared/BenchNotebook/Heavy.one", store.Graph, DocOwner, ct))!;

        // A) Scoped header query
        {
            var req = BuildOneNoteQueryRequest(headerCell, knowledge: null);
            _ = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, req, new Dictionary<string, string>(), DocOwner, ct);
            GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
            const int iters = 5;
            var samples = new List<double>(iters);
            long totalAlloc = 0, totalReadBytes = 0, totalReadOps = 0;
            for (int i = 0; i < iters; i++)
            {
                content.Reset();
                long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
                long t0 = Stopwatch.GetTimestamp();
                var exec = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, req, new Dictionary<string, string>(), DocOwner, ct);
                samples.Add(Stopwatch.GetElapsedTime(t0).TotalMilliseconds);
                totalAlloc += GC.GetTotalAllocatedBytes(precise: true) - allocBefore;
                totalReadBytes += content.BytesRead;
                totalReadOps += content.ReadOps;
                Check(!exec.Response.SubResponses[0].Status, "OneNote scoped header query failed");
            }
            Console.WriteLine($"  onenote-scoped-header-query      | p50={DiagnosticMeasurements.Median(samples),7:F1} ms | alloc={totalAlloc / iters / 1024.0 / 1024.0,6:F2} MiB | opened={totalReadBytes / iters / 1024.0,8:F1} KiB ({totalReadOps / (double)iters:F1} calls)");
        }

        // B) Delta query with current client knowledge. Some metadata may still be returned.
        {
            var fullQuery = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents,
                BuildOneNoteQueryRequest(cell: null, knowledge: null), new Dictionary<string, string>(), DocOwner, ct);
            Check(!fullQuery.Response.SubResponses[0].Status
                && fullQuery.Response.SubResponses[0].Data is QueryChangesSubResponseData { KnowledgeBytes.Length: > 0 },
                "Full OneNote query did not establish client knowledge");
            var fullResp = (QueryChangesSubResponseData)fullQuery.Response.SubResponses[0].Data!;
            Check(fullQuery.Response.DataElementPackage?.DataElements.Count(
                e => e.DataElementType == DataElementType.ObjectDataBLOBDataElementData) == 12,
                "Full OneNote query did not return all 12 attachments");
            var deltaReq = BuildOneNoteQueryRequest(cell: null, knowledge: fullResp.KnowledgeBytes);
            _ = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, deltaReq, new Dictionary<string, string>(), DocOwner, ct);
            GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
            const int iters = 5;
            var samples = new List<double>(iters);
            long totalAlloc = 0, totalReadBytes = 0, totalReadOps = 0;
            for (int i = 0; i < iters; i++)
            {
                content.Reset();
                long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
                long t0 = Stopwatch.GetTimestamp();
                var exec = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, deltaReq, new Dictionary<string, string>(), DocOwner, ct);
                samples.Add(Stopwatch.GetElapsedTime(t0).TotalMilliseconds);
                totalAlloc += GC.GetTotalAllocatedBytes(precise: true) - allocBefore;
                totalReadBytes += content.BytesRead;
                totalReadOps += content.ReadOps;
                Check(!exec.Response.SubResponses[0].Status, "OneNote delta query failed");
                var returned = exec.Response.DataElementPackage?.DataElements ?? [];
                Check(returned.All(e => e.DataElementType != DataElementType.ObjectDataBLOBDataElementData),
                    $"OneNote delta query unexpectedly returned attachment BLOBs ({returned.Count} elements)");
            }
            Console.WriteLine($"  onenote-delta-query (up-to-date) | p50={DiagnosticMeasurements.Median(samples),7:F1} ms | alloc={totalAlloc / iters / 1024.0 / 1024.0,6:F2} MiB | opened={totalReadBytes / iters / 1024.0,8:F1} KiB ({totalReadOps / (double)iters:F1} calls)");
        }

        // C) Small page edit
        {
            var currentStore = await service.ReadOneNoteFileAsync(new DocumentIdentity.Resource(head.ResourceId), null, DocOwner, ct);
            var currentRev = initialRevision;
            // Warm up
            var (warmReq, warmRev) = BuildOneNoteSmallPageEdit(currentStore, pageCell, textObjectId, currentRev, "Warm edit");
            var warmExec = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, warmReq, new Dictionary<string, string>(), DocOwner, ct);
            Check(warmExec.AcceptedSaves.Length == 1, $"OneNote warm edit failed: {warmExec.Response.SubResponses[0].Error?.ErrorMessage}");
            currentRev = warmRev;
            currentStore = await service.ReadOneNoteFileAsync(new DocumentIdentity.Resource(head.ResourceId), null, DocOwner, ct);

            GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
            const int iters = 3;
            var samples = new List<double>(iters);
            long totalAlloc = 0, totalReadBytes = 0, totalReadOps = 0, totalWrittenBytes = 0, totalWrittenOps = 0;
            for (int i = 0; i < iters; i++)
            {
                var (editReq, nextRev) = BuildOneNoteSmallPageEdit(currentStore, pageCell, textObjectId, currentRev, $"Edit iteration {i}");
                content.Reset();
                long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
                long t0 = Stopwatch.GetTimestamp();
                var exec = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, editReq, new Dictionary<string, string>(), DocOwner, ct);
                samples.Add(Stopwatch.GetElapsedTime(t0).TotalMilliseconds);
                totalAlloc += GC.GetTotalAllocatedBytes(precise: true) - allocBefore;
                totalReadBytes += content.BytesRead;
                totalReadOps += content.ReadOps;
                totalWrittenBytes += content.BytesWritten;
                totalWrittenOps += content.WriteOps;
                Check(exec.AcceptedSaves.Length == 1, $"OneNote edit failed: {exec.Response.SubResponses[0].Error?.ErrorMessage}");
                currentRev = nextRev;
                currentStore = await service.ReadOneNoteFileAsync(new DocumentIdentity.Resource(head.ResourceId), null, DocOwner, ct);
            }
            Console.WriteLine($"  onenote-small-page-edit          | p50={DiagnosticMeasurements.Median(samples),7:F1} ms | alloc={totalAlloc / iters / 1024.0 / 1024.0,6:F2} MiB | opened={totalReadBytes / iters / 1024.0,8:F1} KiB ({totalReadOps / (double)iters:F1} calls) | submitted={totalWrittenBytes / iters / 1024.0,8:F1} KiB ({totalWrittenOps / (double)iters:F1} calls)");
        }

        // D) Standalone export (GET, HEAD, repeated Range) via ASP.NET Core Kestrel loopback
        {
            var builder = WebApplication.CreateBuilder();
            builder.WebHost.UseUrls("http://127.0.0.1:0");
            builder.Logging.ClearProviders();
            builder.Services.AddCellBridge(provider, requireDurability: false);
            builder.Services.AddAuthentication("Test").AddScheme<Microsoft.AspNetCore.Authentication.AuthenticationSchemeOptions, BenchAuthHandler>("Test", null);
            builder.Services.AddAuthorization();
            await using var app = builder.Build();
            app.UseAuthentication();
            app.UseAuthorization();
            app.MapCellBridge();
            await app.StartAsync(ct);
            var address = app.Services.GetRequiredService<IServer>().Features.Get<IServerAddressesFeature>()!.Addresses.First();
            using var client = new HttpClient { BaseAddress = new Uri(address) };

            const string exportPath = "/shared/BenchNotebook/Heavy.one";
            const int rangeBytes = 64 * 1024;
            long exportedLen = 0;
            Console.WriteLine("  Export HTTP cases include loopback server and client. The first GET includes cold export and first-request overhead.");

            await MeasureExportAsync("GET (first request)", 1, GetExportAsync);
            Check(exportedLen >= 12 * 1024 * 1024, $"Export is too small to contain 12 MiB of attachments: {exportedLen} bytes");
            await MeasureExportAsync("GET (repeat)", 3, GetExportAsync);

            await HeadExportAsync(0);
            await MeasureExportAsync("HEAD (repeat)", 3, HeadExportAsync);

            await GetExportRangeAsync(0);
            await MeasureExportAsync("Range (64 KiB, repeat)", 4, GetExportRangeAsync);

            async Task GetExportAsync(int _)
            {
                using var resp = await client.GetAsync(exportPath, HttpCompletionOption.ResponseHeadersRead, ct);
                Check(resp.IsSuccessStatusCode, $"OneNote GET export failed: {resp.StatusCode}");
                long length = resp.Content.Headers.ContentLength ?? 0;
                if (exportedLen == 0) exportedLen = length;
                Check(length == exportedLen, "OneNote GET returned a different export length for the same revision");
                await resp.Content.CopyToAsync(Stream.Null, ct);
            }

            async Task HeadExportAsync(int _)
            {
                using var req = new HttpRequestMessage(HttpMethod.Head, exportPath);
                using var resp = await client.SendAsync(req, ct);
                Check(resp.IsSuccessStatusCode && resp.Content.Headers.ContentLength == exportedLen, "OneNote HEAD failed");
            }

            async Task GetExportRangeAsync(int index)
            {
                long first = index * rangeBytes;
                long last = first + rangeBytes - 1;
                using var req = new HttpRequestMessage(HttpMethod.Get, exportPath);
                req.Headers.Range = new System.Net.Http.Headers.RangeHeaderValue(first, last);
                using var resp = await client.SendAsync(req, ct);
                var range = resp.Content.Headers.ContentRange;
                Check(resp.StatusCode == System.Net.HttpStatusCode.PartialContent && range?.From == first
                    && range.To == last && range.Length == exportedLen, "OneNote Range headers mismatch");
                Check((await resp.Content.ReadAsByteArrayAsync(ct)).Length == rangeBytes, "OneNote Range body length mismatch");
            }

            async Task MeasureExportAsync(string label, int iterations, Func<int, Task> request)
            {
                var samples = new List<double>(iterations);
                long allocated = 0;
                content.Reset();
                for (int i = 0; i < iterations; i++)
                {
                    long before = GC.GetTotalAllocatedBytes(precise: true);
                    long started = Stopwatch.GetTimestamp();
                    await request(i);
                    var elapsed = Stopwatch.GetElapsedTime(started).TotalMilliseconds;
                    allocated += GC.GetTotalAllocatedBytes(precise: true) - before;
                    samples.Add(elapsed);
                }

                string timing = iterations == 1 ? "elapsed" : "p50";
                Console.WriteLine($"  onenote-export {label,-23} | {timing}={DiagnosticMeasurements.Median(samples),7:F2} ms | alloc={allocated / (double)iterations / 1048576:F2} MiB | opened={content.BytesRead / (double)iterations / 1024:F1} KiB ({content.ReadOps / (double)iterations:F1} calls)");
            }

            await app.StopAsync(ct);
        }

        // E) Notebook folder discovery (PROPFIND Depth: 1) on PostgreSQL with 25 sections
        {
            await using var env = await PostgreSqlEnvironment.StartAsync(ct, initializeListsRuntime: false);
            await using var ds = CreateTracedNpgsqlDataSource(env.ConnectionString);
            var pgProvider = new StorageProvider(new PostgreSqlStateStore(ds), new PostgreSqlContentStore(ds));
            var pgService = new CellBridgeDocumentService(pgProvider);
            var notebookId = Guid.NewGuid();
            var entries = new List<OneNoteOnlineSectionEntry>();
            for (int i = 0; i < 25; i++)
            {
                var secId = Guid.NewGuid();
                var name = $"Section{i:D2}.one";
                entries.Add(new(name, secId));
                var secHead = (await pgService.CreateOneNoteFileAsync($"/shared/MyBook/{name}",
                    OneNoteOnlineFactory.CreateSection(name, secId, notebookId), DocOwner, ct))!;
                Check(await pgService.SetRecipientGrantAsync(secHead.ResourceId, secHead.LifecycleGeneration,
                    secHead.AuthorityGeneration, DocOwner, DocReader.Identity, DocumentAccess.Read, ct)
                    == DocumentSharingUpdateStatus.Applied, "Notebook section grant failed");
            }
            var tocHead = (await pgService.CreateOneNoteFileAsync("/shared/MyBook/Open Notebook.onetoc2",
                OneNoteOnlineFactory.CreateTableOfContents("Open Notebook.onetoc2", entries, notebookId), DocOwner, ct))!;
            Check(await pgService.SetRecipientGrantAsync(tocHead.ResourceId, tocHead.LifecycleGeneration,
                tocHead.AuthorityGeneration, DocOwner, DocReader.Identity, DocumentAccess.Read, ct)
                == DocumentSharingUpdateStatus.Applied, "Notebook TOC grant failed");

            var builder = WebApplication.CreateBuilder();
            builder.WebHost.UseUrls("http://127.0.0.1:0");
            builder.Logging.ClearProviders();
            builder.Services.AddCellBridge(pgProvider, configure: o =>
            {
                o.PublicOrigin = "https://bench.invalid";
                o.EnableOneNoteDiscovery = true;
            });
            builder.Services.AddAuthentication("Test").AddScheme<Microsoft.AspNetCore.Authentication.AuthenticationSchemeOptions, BenchReaderAuthHandler>("Test", null);
            builder.Services.AddAuthorization();
            await using var app = builder.Build();
            app.UseAuthentication();
            app.UseAuthorization();
            app.MapCellBridge();
            await app.StartAsync(ct);
            var address = app.Services.GetRequiredService<IServer>().Features.Get<IServerAddressesFeature>()!.Addresses.First();
            using var client = new HttpClient { BaseAddress = new Uri(address) };

            const string propfindBody = """<D:propfind xmlns:D="DAV:"><D:allprop/></D:propfind>""";
            async Task CallPropFindAsync()
            {
                using var req = new HttpRequestMessage(new HttpMethod("PROPFIND"), "/shared/MyBook/");
                req.Headers.Add("Depth", "1");
                req.Content = new StringContent(propfindBody, Encoding.UTF8, "application/xml");
                using var resp = await client.SendAsync(req, ct);
                Check((int)resp.StatusCode == 207, $"PROPFIND failed: {resp.StatusCode}");
                var xml = await resp.Content.ReadAsStringAsync(ct);
                Check(xml.Contains("Section24.one"), "PROPFIND missing section");
            }

            for (int i = 0; i < 3; i++) await CallPropFindAsync();

            using var counter = new NpgsqlCommandCounter();
            const int iters = 10;
            var samples = new List<double>(iters);
            long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
            counter.Reset();
            for (int i = 0; i < iters; i++)
            {
                long t0 = Stopwatch.GetTimestamp();
                await CallPropFindAsync();
                samples.Add(Stopwatch.GetElapsedTime(t0).TotalMilliseconds);
            }
            long alloc = (GC.GetTotalAllocatedBytes(precise: true) - allocBefore) / iters;
            double sqlPerOp = counter.Count / (double)iters;
            Console.WriteLine($"  onenote-propfind-depth1 (25 sections) | p50={DiagnosticMeasurements.Median(samples),7:F2} ms | alloc={alloc / 1024.0,7:F1} KiB | sql={sqlPerOp:F1} executions/op");
            await app.StopAsync(ct);
        }
        Console.WriteLine();
    }

    private static async Task RunListsPostgreSqlBenchmarksAsync(CancellationToken ct)
    {
        Console.WriteLine("=== 3A. Lists Engine Operations (PostgreSQL) ===");
        await using var env = await PostgreSqlEnvironment.StartAsync(ct, initializeListsRuntime: true);
        await using var admin = NpgsqlDataSource.Create(env.ListsConnectionString);
        await using var runtime = CreateTracedNpgsqlDataSource(env.ListsRuntimeConnectionString!);
        var engine = new PostgreSqlListEngine(runtime);
        using var counter = new NpgsqlCommandCounter();
        await RunListsSuiteAsync("PG",
            async ws => await PostgreSqlListSetup.RegisterWorkspaceAsync(admin, ws, "Lists bench", ListOwner.Subject, cancellationToken: ct),
            engine, () => counter.Reset(), () => counter.Count, ct);
        Console.WriteLine();
    }

    private static async Task RunListsSqlServerBenchmarksAsync(CancellationToken ct)
    {
        Console.WriteLine("=== 3B. Lists Engine Operations (SQL Server) ===");
        await using var env = await SqlServerEnvironment.StartAsync(ct);
        var adminOptions = new DbContextOptionsBuilder<SqlServerListDbContext>().UseSqlServer(env.ListsConnectionString).Options;
        await new SqlServerListMigrator(adminOptions).MigrateAsync(ct);
        var user = "cb_bench_" + Guid.NewGuid().ToString("N");
        var password = "Cb!" + Convert.ToHexString(RandomNumberGenerator.GetBytes(24));
        await using (var conn = new SqlConnection(env.ListsConnectionString))
        {
            await conn.OpenAsync(ct);
            await using var cmd = new SqlCommand($"""
                CREATE LOGIN [{user}] WITH PASSWORD='{password}';
                CREATE USER [{user}] FOR LOGIN [{user}];
                GRANT VIEW DEFINITION ON SCHEMA::cellbridge_lists TO [{user}];
                GRANT SELECT ON cellbridge_lists.schema_version TO [{user}];
                GRANT SELECT ON cellbridge_lists.templates TO [{user}];
                GRANT SELECT ON cellbridge_lists.__CellBridgeListsMigrationsHistory TO [{user}];
                GRANT SELECT,UPDATE ON cellbridge_lists.workspaces TO [{user}];
                GRANT SELECT,INSERT,UPDATE,DELETE ON cellbridge_lists.memberships TO [{user}];
                GRANT SELECT,INSERT,UPDATE ON cellbridge_lists.lists TO [{user}];
                GRANT SELECT,INSERT ON cellbridge_lists.list_schemas TO [{user}];
                GRANT SELECT,INSERT,UPDATE ON cellbridge_lists.list_counters TO [{user}];
                GRANT SELECT,INSERT,UPDATE,DELETE ON cellbridge_lists.list_grants TO [{user}];
                GRANT SELECT,INSERT,UPDATE,DELETE ON cellbridge_lists.records TO [{user}];
                GRANT SELECT,INSERT ON cellbridge_lists.record_tombstones TO [{user}];
                GRANT SELECT,INSERT,DELETE ON cellbridge_lists.record_revisions TO [{user}];
                GRANT SELECT,INSERT,DELETE ON cellbridge_lists.deleted_records TO [{user}];
                GRANT SELECT,INSERT,DELETE ON cellbridge_lists.record_unique_values TO [{user}];
                GRANT SELECT,INSERT,UPDATE ON cellbridge_lists.record_discussions TO [{user}];
                GRANT SELECT,INSERT ON cellbridge_lists.record_discussion_messages TO [{user}];
                GRANT SELECT,INSERT,DELETE ON cellbridge_lists.create_receipts TO [{user}];
                GRANT SELECT,INSERT,UPDATE,DELETE ON cellbridge_lists.record_references TO [{user}];
                GRANT SELECT,INSERT,UPDATE,DELETE ON cellbridge_lists.saved_views TO [{user}];
                GRANT SELECT,INSERT ON cellbridge_lists.audit_events TO [{user}];
                GRANT EXECUTE ON cellbridge_lists.scalar_key TO [{user}];
                GRANT EXECUTE ON cellbridge_lists.uuid_key TO [{user}];
                GRANT EXECUTE ON cellbridge_lists.key_compare TO [{user}];
                """, conn);
            await cmd.ExecuteNonQueryAsync(ct);
        }
        var runtimeCs = new SqlConnectionStringBuilder(env.ListsConnectionString) { UserID = user, Password = password }.ConnectionString;
        var runtimeOptions = new DbContextOptionsBuilder<SqlServerListDbContext>().UseSqlServer(runtimeCs).Options;
        var engine = new SqlServerListEngine(runtimeOptions);
        await engine.CheckHealthAsync(ct);
        using var counter = new SqlClientCommandCounter();
        await RunListsSuiteAsync("SQL",
            ws => SqlServerListSetup.RegisterWorkspaceAsync(adminOptions, ws, "Lists bench", ListOwner.Subject, ct),
            engine, () => counter.Reset(), () => counter.Count, ct);
        Console.WriteLine();
    }

    private static async Task RunListsSuiteAsync(string label, Func<Guid, Task> registerWorkspace,
        IListEngine engine, Action resetSql, Func<int> readSql, CancellationToken ct)
    {
        var batch = (IListRecordBatchMutations)engine;
        var history = (IListRecordHistory)engine;
        var resourceLinks = (IListResourceLinks)engine;
        var feed = (IListChangeFeed)engine;

        var ws = Guid.NewGuid();
        await registerWorkspace(ws);
        await engine.SetMembershipAsync(ListOwner, ws, ListReader.Subject, true, false, false, ct);

        // 1) ApplyRecordBatchAsync (32-record max batch: 24 patches + 8 deletes)
        {
            const int batchSize = ListRecordBatchRequest.MaxOperations;
            const int patchCount = 24;
            var title = new ListField(Guid.NewGuid(), "Title", ListFieldType.Text, Required: true);
            var count = new ListField(Guid.NewGuid(), "Count", ListFieldType.Integer);
            var list = await engine.CreateListAsync(ListOwner, ws, new(Guid.NewGuid(), "BatchList", [title, count]), ct);

            const int iters = 5;
            var samples = new List<double>(iters);
            long totalAlloc = 0;
            int totalSql = 0;
            for (int iter = -1; iter < iters; iter++)
            {
                var ids = new Guid[batchSize];
                for (int i = 0; i < batchSize; i++)
                {
                    ids[i] = Guid.NewGuid();
                    await engine.CreateRecordAsync(ListOwner, ws, list.Id,
                        new(ids[i], 1, new JsonObject { [title.Id.ToString("D")] = $"Row {iter}-{i}", [count.Id.ToString("D")] = i }), ct);
                }
                var ops = new ListRecordBatchOperation[batchSize];
                for (int i = 0; i < patchCount; i++)
                    ops[i] = new(ids[i], 1, ListRecordBatchOperationKind.Patch,
                        [new(title.Id, JsonValue.Create($"Updated {iter}-{i}")), new(count.Id, JsonValue.Create(i + 100))]);
                for (int i = patchCount; i < batchSize; i++)
                    ops[i] = new(ids[i], 1, ListRecordBatchOperationKind.Delete);

                resetSql();
                long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
                long t0 = Stopwatch.GetTimestamp();
                var res = await batch.ApplyRecordBatchAsync(ListOwner, ws, list.Id, new(1, ops), ct);
                double ms = Stopwatch.GetElapsedTime(t0).TotalMilliseconds;
                long alloc = GC.GetTotalAllocatedBytes(precise: true) - allocBefore;
                int sql = readSql();
                Check(res.Operations.Count == batchSize, "Batch op count mismatch");
                if (iter >= 0)
                {
                    samples.Add(ms);
                    totalAlloc += alloc;
                    totalSql += sql;
                }
            }
            Console.WriteLine($"  [{label}] lists-batch-32 (24p+8d)      | p50={DiagnosticMeasurements.Median(samples),7:F2} ms | alloc={totalAlloc / iters / 1024.0,7:F1} KiB | sql={totalSql / (double)iters:F1} executions/op");
        }

        // 2) ApplyRecordBatchAsync (32-record max batch with 3 unique fields)
        {
            const int batchSize = ListRecordBatchRequest.MaxOperations;
            var u1 = new ListField(Guid.NewGuid(), "Code1", ListFieldType.Text, MaxLength: 256, Unique: true);
            var u2 = new ListField(Guid.NewGuid(), "Code2", ListFieldType.Text, MaxLength: 256, Unique: true);
            var u3 = new ListField(Guid.NewGuid(), "Code3", ListFieldType.Text, MaxLength: 256, Unique: true);
            var list = await engine.CreateListAsync(ListOwner, ws, new(Guid.NewGuid(), "UniqueBatchList", [u1, u2, u3]), ct);
            var ids = new Guid[batchSize];
            for (int i = 0; i < batchSize; i++)
            {
                ids[i] = Guid.NewGuid();
                await engine.CreateRecordAsync(ListOwner, ws, list.Id, new(ids[i], 1, new JsonObject
                {
                    [u1.Id.ToString("D")] = $"A-0-{i}", [u2.Id.ToString("D")] = $"B-0-{i}", [u3.Id.ToString("D")] = $"C-0-{i}",
                }), ct);
            }
            const int iters = 5;
            var samples = new List<double>(iters);
            long totalAlloc = 0;
            int totalSql = 0;
            for (int iter = 0; iter <= iters; iter++)
            {
                long expectedRev = iter + 1;
                var ops = new ListRecordBatchOperation[batchSize];
                for (int i = 0; i < batchSize; i++)
                    ops[i] = new(ids[i], expectedRev, ListRecordBatchOperationKind.Patch,
                    [
                        new(u1.Id, JsonValue.Create($"A-{expectedRev}-{i}")),
                        new(u2.Id, JsonValue.Create($"B-{expectedRev}-{i}")),
                        new(u3.Id, JsonValue.Create($"C-{expectedRev}-{i}")),
                    ]);
                resetSql();
                long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
                long t0 = Stopwatch.GetTimestamp();
                var res = await batch.ApplyRecordBatchAsync(ListOwner, ws, list.Id, new(1, ops), ct);
                double ms = Stopwatch.GetElapsedTime(t0).TotalMilliseconds;
                long alloc = GC.GetTotalAllocatedBytes(precise: true) - allocBefore;
                int sql = readSql();
                Check(res.Operations.Count == batchSize, "Unique batch op count mismatch");
                if (iter > 0) { samples.Add(ms); totalAlloc += alloc; totalSql += sql; }
            }
            Console.WriteLine($"  [{label}] lists-batch-32 (3 unique)    | p50={DiagnosticMeasurements.Median(samples),7:F2} ms | alloc={totalAlloc / iters / 1024.0,7:F1} KiB | sql={totalSql / (double)iters:F1} executions/op");
        }

        // 3) Single record update with 5 unique fields (ReconcileUniqueValuesAsync)
        {
            var uFields = Enumerable.Range(0, 5).Select(i => new ListField(Guid.NewGuid(), $"U{i}", ListFieldType.Text, MaxLength: 256, Unique: true)).ToArray();
            var list = await engine.CreateListAsync(ListOwner, ws, new(Guid.NewGuid(), "Unique5List", uFields), ct);
            var recId = Guid.NewGuid();
            var initValues = new JsonObject();
            for (int f = 0; f < 5; f++) initValues[uFields[f].Id.ToString("D")] = $"init-{f}";
            await engine.CreateRecordAsync(ListOwner, ws, list.Id, new(recId, 1, initValues), ct);

            const int iters = 15;
            var samples = new List<double>(iters);
            long totalAlloc = 0;
            int totalSql = 0;
            for (int iter = 0; iter <= iters; iter++)
            {
                long expectedRev = iter + 1;
                var changes = uFields.Select((f, idx) => new FieldChange(f.Id, JsonValue.Create($"v{expectedRev}-{idx}"))).ToArray();
                resetSql();
                long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
                long t0 = Stopwatch.GetTimestamp();
                var updated = await engine.UpdateRecordAsync(ListOwner, ws, list.Id, recId, new(expectedRev, 1, changes), ct);
                double ms = Stopwatch.GetElapsedTime(t0).TotalMilliseconds;
                long alloc = GC.GetTotalAllocatedBytes(precise: true) - allocBefore;
                int sql = readSql();
                Check(updated.Revision == expectedRev + 1, "Unique update rev mismatch");
                if (iter > 0) { samples.Add(ms); totalAlloc += alloc; totalSql += sql; }
            }
            Console.WriteLine($"  [{label}] lists-reconcile-unique (5f)  | p50={DiagnosticMeasurements.Median(samples),7:F2} ms | alloc={totalAlloc / iters / 1024.0,7:F1} KiB | sql={totalSql / (double)iters:F1} executions/op");
        }

        // 4) ResolveResourceLinksAsync (25 lookups)
        {
            var docField = new ListField(Guid.NewGuid(), "Doc", ListFieldType.Document);
            var list = await engine.CreateListAsync(ListOwner, ws, new(Guid.NewGuid(), "LinksList", [docField]), ct);
            var lookups = new List<ReferenceLookup>(25);
            for (int i = 0; i < 25; i++)
            {
                var recId = Guid.NewGuid();
                await engine.CreateRecordAsync(ListOwner, ws, list.Id,
                    new(recId, 1, new JsonObject { [docField.Id.ToString("D")] = Guid.NewGuid().ToString("D") }), ct);
                lookups.Add(new(recId, docField.Id));
            }
            var resolver = new StubResourceLinkResolver();
            const int iters = 15;
            var samples = new List<double>(iters);
            long totalAlloc = 0;
            int totalSql = 0;
            for (int iter = -2; iter < iters; iter++)
            {
                resetSql();
                long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
                long t0 = Stopwatch.GetTimestamp();
                var res = await resourceLinks.ResolveResourceLinksAsync(ListOwner, ws, list.Id, lookups, resolver, ct);
                double ms = Stopwatch.GetElapsedTime(t0).TotalMilliseconds;
                long alloc = GC.GetTotalAllocatedBytes(precise: true) - allocBefore;
                int sql = readSql();
                Check(res.Count == 25 && res.All(r => r.Label is not null), "Resource link resolution mismatch");
                if (iter >= 0) { samples.Add(ms); totalAlloc += alloc; totalSql += sql; }
            }
            Console.WriteLine($"  [{label}] lists-resource-links (25)    | p50={DiagnosticMeasurements.Median(samples),7:F2} ms | alloc={totalAlloc / iters / 1024.0,7:F1} KiB | sql={totalSql / (double)iters:F1} executions/op");
        }

        // 5) GetRecordHistoryAsync (25 revisions)
        {
            var title = new ListField(Guid.NewGuid(), "Title", ListFieldType.Text);
            var list = await engine.CreateListAsync(ListOwner, ws, new(Guid.NewGuid(), "HistoryList", [title]), ct);
            var recId = Guid.NewGuid();
            await engine.CreateRecordAsync(ListOwner, ws, list.Id, new(recId, 1, new JsonObject { [title.Id.ToString("D")] = "v1" }), ct);
            for (int r = 1; r <= 24; r++)
                await engine.UpdateRecordAsync(ListOwner, ws, list.Id, recId, new(r, 1, [new(title.Id, JsonValue.Create($"v{r + 1}"))]), ct);

            const int iters = 15;
            var samples = new List<double>(iters);
            long totalAlloc = 0;
            int totalSql = 0;
            for (int iter = -2; iter < iters; iter++)
            {
                resetSql();
                long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
                long t0 = Stopwatch.GetTimestamp();
                var page = await history.GetRecordHistoryAsync(ListOwner, ws, list.Id, recId, limit: 20, ct: ct);
                double ms = Stopwatch.GetElapsedTime(t0).TotalMilliseconds;
                long alloc = GC.GetTotalAllocatedBytes(precise: true) - allocBefore;
                int sql = readSql();
                Check(page.CurrentRevision == 25 && page.Revisions.Count == 20, "History page mismatch");
                if (iter >= 0) { samples.Add(ms); totalAlloc += alloc; totalSql += sql; }
            }
            Console.WriteLine($"  [{label}] lists-record-history (20 of 25 revisions) | p50={DiagnosticMeasurements.Median(samples),7:F2} ms | alloc={totalAlloc / iters / 1024.0,7:F1} KiB | sql={totalSql / (double)iters:F1} executions/op");
        }

        // 6) Summaries, Rollups, and ListChanges
        {
            var pTitle = new ListField(Guid.NewGuid(), "Name", ListFieldType.Text);
            var parents = await engine.CreateListAsync(ListOwner, ws, new(Guid.NewGuid(), "Parents", [pTitle]), ct);
            var parentIds = new Guid[10];
            for (int i = 0; i < 10; i++)
            {
                parentIds[i] = Guid.NewGuid();
                await engine.CreateRecordAsync(ListOwner, ws, parents.Id, new(parentIds[i], 1, new JsonObject { [pTitle.Id.ToString("D")] = $"P{i}" }), ct);
            }
            var refField = new ListField(Guid.NewGuid(), "Parent", ListFieldType.Reference, ReferenceListId: parents.Id, ReferenceDisplayFieldId: pTitle.Id);
            var status = new ListField(Guid.NewGuid(), "Status", ListFieldType.Choice, Choices: [new("open", "Open"), new("closed", "Closed")]);
            var amount = new ListField(Guid.NewGuid(), "Amount", ListFieldType.Money, CurrencyCode: "USD");
            var children = await engine.CreateListAsync(ListOwner, ws, new(Guid.NewGuid(), "Children", [refField, status, amount]), ct);
            var cp0 = (await feed.ReadListChangesAsync(ListOwner, ws, children.Id, ct: ct)).Checkpoint!;
            for (int i = 0; i < 50; i++)
            {
                await engine.CreateRecordAsync(ListOwner, ws, children.Id, new(Guid.NewGuid(), 1, new JsonObject
                {
                    [refField.Id.ToString("D")] = parentIds[i % 10].ToString("D"),
                    [status.Id.ToString("D")] = i % 2 == 0 ? "open" : "closed",
                    [amount.Id.ToString("D")] = (decimal)(i + 1) * 10.5m,
                }), ct);
            }

            var sumReq = new ListSummaryRequest(1, new([], Limit: 50),
                [new(amount.Id, ListSummaryOperator.Sum), new(amount.Id, ListSummaryOperator.CountNonEmpty)], status.Id);
            await MeasureListOpAsync(label, "lists-summary (50 rows)", () => engine.SummarizeAsync(ListOwner, ws, children.Id, sumReq, ct: ct),
                result => result.Global.RecordCount == 50 && result.Groups.Count == 2, resetSql, readSql);

            var rollReq = new ListRollupRequest(1, 1, refField.Id, parentIds, new([], Limit: 50),
                [new(amount.Id, ListSummaryOperator.Sum), new(amount.Id, ListSummaryOperator.Average)]);
            await MeasureListOpAsync(label, "lists-rollup (10p/50c)", () => engine.RollupAsync(ListOwner, ws, children.Id, rollReq, ct: ct),
                result => result.Parents.Select(p => p.ParentRecordId).SequenceEqual(parentIds)
                    && result.Parents.All(p => p.Summary.RecordCount == 5), resetSql, readSql);

            await MeasureListOpAsync(label, "lists-changes (50 changes)", () => feed.ReadListChangesAsync(ListOwner, ws, children.Id, cp0, ct: ct),
                page => !page.ResetRequired && !page.HasMore && page.Checkpoint?.Position > cp0.Position && page.Changes.Count == 50,
                resetSql, readSql);
        }
    }

    private static async Task MeasureListOpAsync<T>(string label, string name, Func<Task<T>> op,
        Func<T, bool> valid, Action resetSql, Func<int> readSql)
    {
        for (int w = 0; w < 2; w++) Check(valid(await op()), $"{name} warmup returned an unexpected result");
        const int iters = 15;
        var samples = new List<double>(iters);
        long totalAlloc = 0;
        int totalSql = 0;
        for (int i = 0; i < iters; i++)
        {
            resetSql();
            long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
            long t0 = Stopwatch.GetTimestamp();
            var result = await op();
            samples.Add(Stopwatch.GetElapsedTime(t0).TotalMilliseconds);
            totalAlloc += GC.GetTotalAllocatedBytes(precise: true) - allocBefore;
            totalSql += readSql();
            Check(valid(result), $"{name} returned an unexpected result");
        }
        Console.WriteLine($"  [{label}] {name,-28} | p50={DiagnosticMeasurements.Median(samples),7:F2} ms | alloc={totalAlloc / iters / 1024.0,7:F1} KiB | sql={totalSql / (double)iters:F1} executions/op");
    }

    // --- Macro helpers ---
    private const string WordDataPath = "word/vbaData.xml";
    private const string WordRelationships = "word/_rels/vbaProject.bin.rels";
    private const string SupplementalNamespace = "http://schemas.microsoft.com/office/word/2006/wordml";
    private const string WordData = $"""
        <v:vbaSuppData xmlns:v="{SupplementalNamespace}">
          <v:docEvents><v:eventDocOpen/></v:docEvents>
          <v:mcds><v:mcd v:macroName="PROJECT.MODULE.CHECK" v:name="Project.Module.Check" v:bEncrypt="00" v:cmg="56"/></v:mcds>
        </v:vbaSuppData>
        """;

    private static (Dictionary<string, byte[]> Parts, string Main, string Rels, string Project) CreateCanonicalMacroParts(
        string extension, int mediaCount, int mediaBytesEach)
    {
        var main = extension switch
        {
            ".docm" => "word/document.xml",
            ".xlsm" => "xl/workbook.xml",
            ".pptm" => "ppt/presentation.xml",
            _ => throw new ArgumentOutOfRangeException(nameof(extension)),
        };
        var dir = main[..main.IndexOf('/')];
        var rels = dir + "/_rels/" + Path.GetFileName(main) + ".rels";
        var project = dir + "/vbaProject.bin";
        var parts = InertMacroOfficePackage.ReadParts(InertMacroOfficePackage.Create(extension));
        parts.Remove(dir + "/opaque/project.bin");
        parts[project] = MakeVbaProject([("Module1", "' Bench macro\r\n")], cacheBytes: 0);
        parts[rels] = ReplaceBytes(parts[rels], "Id=\"project\"", "Id=\"rId99\"");
        parts[rels] = ReplaceBytes(parts[rels], "opaque/project.bin", "vbaProject.bin");
        parts["[Content_Types].xml"] = ReplaceBytes(parts["[Content_Types].xml"], "/opaque/project.bin", "/vbaProject.bin");
        if (extension == ".docm")
        {
            parts.Remove("word/opaque/data.xml");
            parts[WordDataPath] = Encoding.UTF8.GetBytes(WordData);
            parts[WordRelationships] = ReplaceBytes(parts["word/opaque/_rels/project.bin.rels"], "Target=\"data.xml\"", "Target=\"vbaData.xml\"");
            parts.Remove("word/opaque/_rels/project.bin.rels");
            parts["[Content_Types].xml"] = ReplaceBytes(parts["[Content_Types].xml"], "/opaque/data.xml", "/vbaData.xml");
        }
        var rng = new Random(12345);
        for (int i = 0; i < mediaCount; i++)
        {
            var blob = new byte[mediaBytesEach];
            rng.NextBytes(blob);
            parts[$"{dir}/media/asset{i:D2}.bin"] = blob;
        }
        return (parts, main, rels, project);
    }

    private static byte[] WriteZipWithStoredMedia(Dictionary<string, byte[]> parts)
    {
        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var (name, bytes) in parts.OrderBy(p => p.Key.Contains("/media/", StringComparison.Ordinal) ? 0 : 1).ThenBy(p => p.Key, StringComparer.Ordinal))
            {
                var level = name.Contains("/media/", StringComparison.Ordinal) ? CompressionLevel.NoCompression : CompressionLevel.Optimal;
                var entry = zip.CreateEntry(name, level);
                entry.LastWriteTime = new DateTimeOffset(2025, 1, 1, 0, 0, 0, TimeSpan.Zero);
                using var dest = entry.Open();
                dest.Write(bytes);
            }
        }
        return ms.ToArray();
    }

    private static (byte[] CandidateBytes, FsshttpbCellRequest Request) BuildMacroDeltaSave(
        string ext, Dictionary<string, byte[]> baseParts, byte[] previousBytes, PartitionGraphSnapshot previousGraph,
        string mainPart, string mainRels, string projectPath, int editIndex, bool triggerVbaPreservation)
    {
        // Rewrite only the changed XML / VBA parts on top of previousBytes while preserving untouched media local records verbatim!
        var edits = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        if (ext == ".xlsm")
        {
            edits[InertMacroOfficePackage.Worksheet] = ReplaceBytes(baseParts[InertMacroOfficePackage.Worksheet], "<sheetData/>",
                $"""<sheetData><row r="1"><c r="A1"><v>{editIndex}</v></c></row></sheetData>""");
        }
        else if (ext == ".docm")
        {
            edits[mainPart] = [.. baseParts[mainPart], .. Encoding.UTF8.GetBytes($"<!-- edit {editIndex} -->")];
        }
        else
        {
            edits[mainPart] = [.. baseParts[mainPart], .. Encoding.UTF8.GetBytes($"<!-- slide edit {editIndex} -->")];
        }

        if (triggerVbaPreservation)
        {
            edits[projectPath] = MakeVbaProject([("Module1", "' Bench macro\r\n")], cacheBytes: editIndex * 120);
            edits[mainRels] = ReplaceBytes(baseParts[mainRels], "Id=\"rId99\"", $"Id=\"rId{100 + editIndex}\"");
            if (ext == ".docm")
            {
                edits[WordDataPath] = ReplaceBytes(baseParts[WordDataPath], "<v:eventDocOpen/>", $"<v:eventDocOpen /><!-- {editIndex} -->");
                edits[WordRelationships] = [.. Encoding.UTF8.GetBytes($"<?xml version='1.0'?>\r\n"), .. baseParts[WordRelationships]];
            }
        }

        var nextBytes = ReplaceZipEntriesRaw(previousBytes, edits);
        // Build a delta PutChanges request reusing matching chunks from the previous graph.
        var req = BuildDeltaPutFromPreviousGraph(previousGraph, nextBytes);
        return (nextBytes, req);
    }

    private static byte[] ReplaceZipEntriesRaw(byte[] zipBytes, Dictionary<string, byte[]> replacements)
    {
        // Minimal ZIP32 raw-record rewriter so the benchmark client itself produces a realistic chunk-aligned delta save
        using var origMs = new MemoryStream(zipBytes, writable: false);
        using var origZip = new ZipArchive(origMs, ZipArchiveMode.Read, leaveOpen: true);

        int eocd = FindEocd(zipBytes);
        int cdOffset = BinaryPrimitives.ReadInt32LittleEndian(zipBytes.AsSpan(eocd + 16));
        int cdCount = BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(eocd + 10));

        var entries = new List<(string Name, int CdOff, int CdLen, int LocalOff, int LocalLen)>(cdCount);
        int pos = cdOffset;
        for (int i = 0; i < cdCount; i++)
        {
            int nLen = BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(pos + 28));
            int eLen = BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(pos + 30));
            int cLen = BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(pos + 32));
            int localOff = BinaryPrimitives.ReadInt32LittleEndian(zipBytes.AsSpan(pos + 42));
            string name = Encoding.UTF8.GetString(zipBytes, pos + 46, nLen);
            entries.Add((name, pos, 46 + nLen + eLen + cLen, localOff, 0));
            pos += 46 + nLen + eLen + cLen;
        }
        var byLocal = entries.OrderBy(e => e.LocalOff).ToList();
        var localLengths = new Dictionary<string, int>(StringComparer.Ordinal);
        for (int i = 0; i < byLocal.Count; i++)
        {
            int nextOff = i + 1 < byLocal.Count ? byLocal[i + 1].LocalOff : cdOffset;
            localLengths[byLocal[i].Name] = nextOff - byLocal[i].LocalOff;
        }

        // Compress replacements into a tiny ZipArchive
        using var repMs = new MemoryStream();
        using (var repZip = new ZipArchive(repMs, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var (name, data) in replacements)
            {
                var entry = repZip.CreateEntry(name, CompressionLevel.Optimal);
                entry.LastWriteTime = new DateTimeOffset(2025, 1, 1, 0, 0, 0, TimeSpan.Zero);
                using var s = entry.Open();
                s.Write(data);
            }
        }
        var repBytes = repMs.ToArray();
        int repEocd = FindEocd(repBytes);
        int repCdOff = BinaryPrimitives.ReadInt32LittleEndian(repBytes.AsSpan(repEocd + 16));
        int repCount = BinaryPrimitives.ReadUInt16LittleEndian(repBytes.AsSpan(repEocd + 10));
        var repEntries = new Dictionary<string, (int CdOff, int CdLen, int LocalOff, int LocalLen)>(StringComparer.Ordinal);
        var repList = new List<(string Name, int CdOff, int CdLen, int LocalOff)>();
        pos = repCdOff;
        for (int i = 0; i < repCount; i++)
        {
            int nLen = BinaryPrimitives.ReadUInt16LittleEndian(repBytes.AsSpan(pos + 28));
            int eLen = BinaryPrimitives.ReadUInt16LittleEndian(repBytes.AsSpan(pos + 30));
            int cLen = BinaryPrimitives.ReadUInt16LittleEndian(repBytes.AsSpan(pos + 32));
            int localOff = BinaryPrimitives.ReadInt32LittleEndian(repBytes.AsSpan(pos + 42));
            string name = Encoding.UTF8.GetString(repBytes, pos + 46, nLen);
            repList.Add((name, pos, 46 + nLen + eLen + cLen, localOff));
            pos += 46 + nLen + eLen + cLen;
        }
        for (int i = 0; i < repList.Count; i++)
        {
            int nextOff = i + 1 < repList.Count ? repList[i + 1].LocalOff : repCdOff;
            repEntries[repList[i].Name] = (repList[i].CdOff, repList[i].CdLen, repList[i].LocalOff, nextOff - repList[i].LocalOff);
        }

        using var outMs = new MemoryStream(zipBytes.Length + 4096);
        var newOffsets = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (var e in byLocal)
        {
            newOffsets[e.Name] = (int)outMs.Position;
            if (repEntries.TryGetValue(e.Name, out var rep))
                outMs.Write(repBytes, rep.LocalOff, rep.LocalLen);
            else
                outMs.Write(zipBytes, e.LocalOff, localLengths[e.Name]);
        }
        int newCdOff = (int)outMs.Position;
        foreach (var e in entries)
        {
            byte[] cdRec;
            if (repEntries.TryGetValue(e.Name, out var rep))
                cdRec = repBytes.AsSpan(rep.CdOff, rep.CdLen).ToArray();
            else
                cdRec = zipBytes.AsSpan(e.CdOff, e.CdLen).ToArray();
            BinaryPrimitives.WriteInt32LittleEndian(cdRec.AsSpan(42), newOffsets[e.Name]);
            outMs.Write(cdRec);
        }
        int newCdSize = (int)outMs.Position - newCdOff;
        var eocdRec = zipBytes.AsSpan(eocd).ToArray();
        BinaryPrimitives.WriteInt32LittleEndian(eocdRec.AsSpan(12), newCdSize);
        BinaryPrimitives.WriteInt32LittleEndian(eocdRec.AsSpan(16), newCdOff);
        outMs.Write(eocdRec);
        return outMs.ToArray();
    }

    private static FsshttpbCellRequest BuildDeltaPutFromPreviousGraph(PartitionGraphSnapshot current, byte[] nextBytes)
    {
        var prevIndex = current.StorageIndexes.Single(e => e.DataElementExtendedGuid.Equals(current.StorageIndex));
        var prevMappings = StorageIndexPatch.Read(prevIndex);
        var cellMapping = prevMappings.Single(m => m.Cell is not null && m.Cell.Equals(current.FileCell));

        // Find the existing chunks by content SHA256
        var existingByHash = new Dictionary<string, (ExGuid GroupId, ExGuid ObjId, int Length)>(StringComparer.Ordinal);
        foreach (var el in current.Elements.Where(e => e.DataElementType == DataElementType.ObjectGroupDataElementData))
        {
            foreach (var obj in ObjectGroupDeclarations(el))
            {
                if (obj.Data is { Length: > 0 } data)
                {
                    var h = Convert.ToHexStringLower(SHA256.HashData(data));
                    existingByHash.TryAdd(h, (el.DataElementExtendedGuid, obj.ObjectId, data.Length));
                }
            }
        }

        // Plan chunks for nextBytes at ZIP record boundaries (matching ZipChunking)
        var boundaries = ComputeZipBoundaries(nextBytes);
        var chunks = new List<(int Start, int Length)>();
        int cursor = 0;
        foreach (var b in boundaries)
        {
            while (b - cursor > 1024 * 1024)
            {
                chunks.Add((cursor, 1024 * 1024));
                cursor += 1024 * 1024;
            }
            if (b > cursor)
            {
                chunks.Add((cursor, b - cursor));
                cursor = b;
            }
        }
        while (nextBytes.Length - cursor > 1024 * 1024)
        {
            chunks.Add((cursor, 1024 * 1024));
            cursor += 1024 * 1024;
        }
        if (nextBytes.Length > cursor)
            chunks.Add((cursor, nextBytes.Length - cursor));

        var serialGuid = Guid.NewGuid();
        ulong serial = 0;
        SerialNumber NextSerial() => new(serialGuid, ++serial);
        ExGuid Fresh() => new(1, Guid.NewGuid());

        var newElements = new List<DataElement>();
        var groupIds = new HashSet<ExGuid>();
        var leafRefs = new List<ExGuid>();
        long newLeafBytes = 0;
        foreach (var (start, len) in chunks)
        {
            var span = nextBytes.AsSpan(start, len);
            var h = Convert.ToHexStringLower(SHA256.HashData(span));
            if (existingByHash.TryGetValue(h, out var reused) && reused.Length == len)
            {
                leafRefs.Add(reused.ObjId);
                groupIds.Add(reused.GroupId);
            }
            else
            {
                var gId = Fresh();
                var oId = Fresh();
                newElements.Add(StorageManifestBuilder.BuildObjectGroupDataElement(gId, NextSerial(), oId, (ulong)len, span.ToArray()));
                leafRefs.Add(oId);
                newLeafBytes += len;
                groupIds.Add(gId);
            }
        }

        Check(newLeafBytes is > 0 and < 1024 * 1024, $"Expected a small delta, got {newLeafBytes} new leaf bytes");

        // Build root object group referencing all leaves
        var rootGroupId = Fresh();
        var rootObjId = Fresh();
        var rootGroup = OneGroup(rootGroupId, (rootObjId, 1, [], leafRefs.ToArray(), [], null));
        rootGroup.SerialNumber = NextSerial();
        newElements.Add(rootGroup);
        groupIds.Add(rootGroupId);

        var newRevId = Fresh();
        var newRevManifestId = Fresh();
        newElements.Add(StorageManifestBuilder.BuildRevisionManifestDataElement(
            newRevManifestId, NextSerial(), newRevId, current.Revision ?? ExGuid.Null,
            new ExGuid(2, StorageManifestBuilder.RootExtendedGuid), rootObjId, groupIds));

        var newCellManifestId = Fresh();
        newElements.Add(StorageManifestBuilder.BuildCellManifestDataElement(newCellManifestId, NextSerial(), newRevId));

        var expectedIndexId = Fresh();
        var expectedIndex = new DataElement(DataElementType.StorageIndexDataElementData, expectedIndexId, SerialNumber.Null)
        {
            Data = StorageIndexPatch.Serialize([cellMapping]),
        };
        var proposedIndexId = Fresh();
        var proposedIndex = new DataElement(DataElementType.StorageIndexDataElementData, proposedIndexId, NextSerial())
        {
            Data = StorageIndexPatch.Serialize([
                new StorageIndexMapping(StreamObjectTypeHeaderStart.StorageIndexCellMapping, null, current.FileCell, newCellManifestId, NextSerial()),
                new StorageIndexMapping(StreamObjectTypeHeaderStart.StorageIndexRevisionMapping, newRevId, null, newRevManifestId, NextSerial()),
            ]),
        };
        newElements.Add(expectedIndex);
        newElements.Add(proposedIndex);

        var req = new FsshttpbCellRequest { DataElementPackage = new() { DataElements = newElements } };
        req.SubRequests.Add(new(RequestTypes.PutChanges)
        {
            RequestId = 1,
            Data = new PutChangesSubRequestData
            {
                StorageIndex = proposedIndexId,
                ExpectedStorageIndex = expectedIndexId,
                Flags = 0x38,
            },
        });
        return req;
    }

    private static List<(ExGuid ObjectId, byte[]? Data)> ObjectGroupDeclarations(DataElement group)
    {
        var result = new List<(ExGuid, byte[]?)>();
        var reader = new BinaryReaderEx(group.Data!);
        var objs = new List<ExGuid>();
        var idx = 0;
        while (reader.Remaining > 0)
        {
            int pos = reader.Position;
            byte first = reader.ReadByte();
            reader.Position = pos;
            if ((first & 3) is 1 or 3)
            {
                StreamObjectHeaderEnd.Parse(reader);
                continue;
            }
            var header = StreamObjectHeaderStart.Parse(reader);
            if (header.Type == StreamObjectTypeHeaderStart.ObjectGroupObjectDeclare)
            {
                var body = new BinaryReaderEx(reader.ReadMemory(header.Length));
                var objId = ExGuid.Deserialize(body);
                _ = Compact64bitInt.Deserialize(body);
                _ = Compact64bitInt.Deserialize(body);
                _ = Compact64bitInt.Deserialize(body);
                _ = Compact64bitInt.Deserialize(body);
                objs.Add(objId);
            }
            else if (header.Type == StreamObjectTypeHeaderStart.ObjectGroupObjectData)
            {
                var body = new BinaryReaderEx(reader.ReadMemory(header.Length));
                var objCount = (int)Compact64bitInt.Deserialize(body).Value;
                for (int i = 0; i < objCount; i++) _ = ExGuid.Deserialize(body);
                var cellCount = (int)Compact64bitInt.Deserialize(body).Value;
                for (int i = 0; i < cellCount; i++) _ = CellId.Deserialize(body);
                var data = BinaryItem.Deserialize(body).Content;
                if (idx < objs.Count) result.Add((objs[idx], data));
                idx++;
            }
            else if (header.Length > 0)
            {
                reader.Skip(header.Length);
            }
        }
        return result;
    }

    private static List<int> ComputeZipBoundaries(byte[] zipBytes)
    {
        int eocd = FindEocd(zipBytes);
        int cdOffset = BinaryPrimitives.ReadInt32LittleEndian(zipBytes.AsSpan(eocd + 16));
        int cdCount = BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(eocd + 10));
        var locals = new List<int>(cdCount);
        int pos = cdOffset;
        for (int i = 0; i < cdCount; i++)
        {
            int nLen = BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(pos + 28));
            int eLen = BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(pos + 30));
            int cLen = BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(pos + 32));
            locals.Add(BinaryPrimitives.ReadInt32LittleEndian(zipBytes.AsSpan(pos + 42)));
            pos += 46 + nLen + eLen + cLen;
        }
        locals.Sort();
        var boundaries = new List<int>();
        for (int i = 0; i < locals.Count; i++)
        {
            int next = i + 1 < locals.Count ? locals[i + 1] : cdOffset;
            if (next - locals[i] >= 65536)
            {
                if (locals[i] > 0) boundaries.Add(locals[i]);
                boundaries.Add(next);
            }
        }
        boundaries.Add(cdOffset);
        return boundaries.Distinct().Order().ToList();
    }

    private static bool CompareMediaRawRecords(byte[] beforeZip, byte[] afterZip)
    {
        var before = ExtractRawMediaRecords(beforeZip);
        var after = ExtractRawMediaRecords(afterZip);
        if (before.Count == 0 || before.Count != after.Count) return false;
        foreach (var (name, bytes) in before)
            if (!after.TryGetValue(name, out var other) || !bytes.Span.SequenceEqual(other.Span))
                return false;
        return true;
    }

    private static Dictionary<string, ReadOnlyMemory<byte>> ExtractRawMediaRecords(byte[] zipBytes)
    {
        int eocd = FindEocd(zipBytes);
        int cdOffset = BinaryPrimitives.ReadInt32LittleEndian(zipBytes.AsSpan(eocd + 16));
        int cdCount = BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(eocd + 10));
        var list = new List<(string Name, int LocalOff)>(cdCount);
        int pos = cdOffset;
        for (int i = 0; i < cdCount; i++)
        {
            int nLen = BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(pos + 28));
            int eLen = BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(pos + 30));
            int cLen = BinaryPrimitives.ReadUInt16LittleEndian(zipBytes.AsSpan(pos + 32));
            int localOff = BinaryPrimitives.ReadInt32LittleEndian(zipBytes.AsSpan(pos + 42));
            list.Add((Encoding.UTF8.GetString(zipBytes, pos + 46, nLen), localOff));
            pos += 46 + nLen + eLen + cLen;
        }
        list.Sort((a, b) => a.LocalOff.CompareTo(b.LocalOff));
        var result = new Dictionary<string, ReadOnlyMemory<byte>>(StringComparer.Ordinal);
        for (int i = 0; i < list.Count; i++)
        {
            if (!list[i].Name.Contains("/media/", StringComparison.Ordinal)) continue;
            int nextOff = i + 1 < list.Count ? list[i + 1].LocalOff : cdOffset;
            result[list[i].Name] = zipBytes.AsMemory(list[i].LocalOff, nextOff - list[i].LocalOff);
        }
        return result;
    }

    private static bool VerifyMacroRewrite(byte[] original, byte[] saved, string projectPath, byte[] expectedProject)
    {
        using var output = new ZipArchive(new MemoryStream(saved, writable: false), ZipArchiveMode.Read);
        using var project = output.GetEntry(projectPath)!.Open();
        using var expected = new MemoryStream(expectedProject, writable: false);
        Check(SHA256.HashData(project).AsSpan().SequenceEqual(SHA256.HashData(expected)), "Rewrite did not preserve the VBA project");

        if (CompareMediaRawRecords(original, saved))
            return true;

        // A baseline implementation may re-encode unchanged ZIP entries.
        using var input = new ZipArchive(new MemoryStream(original, writable: false), ZipArchiveMode.Read);
        foreach (var entry in input.Entries.Where(e => e.FullName.Contains("/media/", StringComparison.Ordinal)))
        {
            using var before = entry.Open();
            using var after = output.GetEntry(entry.FullName)!.Open();
            Check(SHA256.HashData(before).AsSpan().SequenceEqual(SHA256.HashData(after)), $"Rewrite changed media data in {entry.FullName}");
        }
        return false;
    }

    private static int FindEocd(byte[] bytes)
    {
        for (int i = bytes.Length - 22; i >= Math.Max(0, bytes.Length - 22 - ushort.MaxValue); i--)
            if (BinaryPrimitives.ReadUInt32LittleEndian(bytes.AsSpan(i)) == 0x06054b50 &&
                BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan(i + 20)) == bytes.Length - i - 22)
                return i;
        throw new InvalidDataException("Missing EOCD.");
    }

    private static byte[] MakeVbaProject((string Name, string Source)[] modules, int cacheBytes)
    {
        using var bytes = new MemoryStream();
        using (var file = RootStorage.Create(bytes, OpenMcdf.Version.V3, StorageModeFlags.LeaveOpen))
        {
            var vba = file.CreateStorage("VBA");
            var properties = new StringBuilder();
            using var dir = new MemoryStream();
            using var w = new BinaryWriter(dir);
            RecU32(w, 0x0001, 1);
            RecU32(w, 0x0002, 0x0409);
            RecU32(w, 0x0014, 0x0409);
            RecU16(w, 0x0003, 1252);
            RecStr(w, 0x0004, "Project");
            RecPaired(w, 0x0005, 0x0040, "");
            RecPaired(w, 0x0006, 0x003D, "");
            RecU32(w, 0x0007, 0);
            RecU32(w, 0x0008, 0);
            RecU32(w, 0x0009, 1);
            w.Write((ushort)0);
            RecU16(w, 0x000F, (ushort)modules.Length);
            RecU16(w, 0x0013, ushort.MaxValue);
            foreach (var (name, src) in modules)
            {
                RecPaired(w, 0x0019, 0x0047, name);
                RecPaired(w, 0x001A, 0x0032, name);
                RecPaired(w, 0x001C, 0x0048, "");
                RecU32(w, 0x0031, (uint)cacheBytes);
                RecU32(w, 0x001E, 0);
                RecU16(w, 0x002C, ushort.MaxValue);
                RecRaw(w, 0x0021, []);
                RecRaw(w, 0x002B, []);
                properties.Append("Module=").Append(name).Append("\r\n");
                byte[] comp = CompressVba(Encoding.Latin1.GetBytes(src));
                PutStream(vba, name, [.. new byte[cacheBytes], .. comp]);
            }
            RecRaw(w, 0x0010, []);
            properties.Append("Name=\"Project\"\r\n");
            PutStream(vba, "_VBA_PROJECT", [0xCC, 0x61, 0xFF, 0xFF, 0, 0, 0, .. new byte[cacheBytes]]);
            PutStream(vba, "dir", CompressVba(dir.ToArray()));
            PutStream(file, "PROJECT", Encoding.ASCII.GetBytes(properties.ToString()));
        }
        return bytes.ToArray();

        static void PutStream(CompoundStorage storage, string name, byte[] data) { using var s = storage.CreateStream(name); s.Write(data); }
        static void RecRaw(BinaryWriter w, ushort id, ReadOnlySpan<byte> b) { w.Write(id); w.Write(b.Length); w.Write(b); }
        static void RecU32(BinaryWriter w, ushort id, uint v) { Span<byte> b = stackalloc byte[4]; BinaryPrimitives.WriteUInt32LittleEndian(b, v); RecRaw(w, id, b); }
        static void RecU16(BinaryWriter w, ushort id, ushort v) { Span<byte> b = stackalloc byte[2]; BinaryPrimitives.WriteUInt16LittleEndian(b, v); RecRaw(w, id, b); }
        static void RecStr(BinaryWriter w, ushort id, string s) => RecRaw(w, id, Encoding.ASCII.GetBytes(s));
        static void RecPaired(BinaryWriter w, ushort id, ushort uid, string s) { RecRaw(w, id, Encoding.ASCII.GetBytes(s)); RecRaw(w, uid, Encoding.Unicode.GetBytes(s)); }
        static byte[] CompressVba(byte[] input)
        {
            using var ms = new MemoryStream();
            using var bw = new BinaryWriter(ms);
            bw.Write((byte)1);
            foreach (var chunk in input.Chunk(4096))
            {
                if (chunk.Length == 4096) { bw.Write((ushort)0x3FFF); bw.Write(chunk); continue; }
                var groups = chunk.Chunk(8).ToArray();
                bw.Write((ushort)(0xB000 | (chunk.Length + groups.Length - 1)));
                foreach (var g in groups) { bw.Write((byte)0); bw.Write(g); }
            }
            return ms.ToArray();
        }
    }

    // --- OneNote helpers ---
    private static readonly Guid OneNoteRoles = new("4A3717F8-1C14-49E7-9526-81D942DE1741");

    private static (OneNoteOnlineStore Store, CellId PageCell, ExGuid TextObject, ExGuid PageRevision) CreateHeavyOneNoteSection(
        int attachmentCount, int attachmentBytesEach)
    {
        var fileId = new Guid("8DFAB807-A83A-4AC0-9393-E1DD0691CFB8");
        var ancestor = new Guid("E2FA6D4F-08F1-4E6B-B156-0EDFB16FB083");
        var graph = OneNoteOnlineFactory.CreateSection("Heavy.one", fileId, ancestor);
        var store = OneNoteOnlineStore.Read(graph);
        var elements = graph.Elements.ToList();
        var index = elements.Single(e => e.DataElementExtendedGuid.Equals(graph.StorageIndex));
        var mappings = StorageIndexPatch.Read(index).ToList();
        var section = store.DataCell;
        var page = new CellId(section.LongId, OneId(112));

        ExGuid series = OneId(111), manifest = OneId(113), meta = OneId(114), pageNode = OneId(116),
            outline = OneId(117), outlineElement = OneId(118), text = OneId(119);

        var oldSection = graph.GetCurrentRevision(section);
        var sectionManifest = mappings.Single(m => section.Equals(m.Cell)).Target;
        elements.RemoveAll(e => e.DataElementExtendedGuid.Equals(sectionManifest));
        AddOneNoteCell(section, sectionManifest, OneId(201), oldSection, [],
            (store.ContentRoot, 1, OneProps([0xBB01], [], (0x24001C20, OneU32(1))), [series], [], null),
            (series, 4, OneU32(0x00060008), [], [], null),
            (series, 1, OneProps([], [0xC101], (0x2C001D63, OneU32(1))), [], [page], null));

        ExGuid pageRevision = OneId(202), pageCellManifest = OneId(204);
        var pageItems = new List<(ExGuid Id, ulong Part, byte[] Body, ExGuid[] Objs, CellId[] Cells, ExGuid? Blob)>
        {
            (manifest, 4, OneU32(0x00060037), [], [], null),
            (manifest, 1, OneProps([0xBB01], [], (0x24001C1F, OneU32(1))), [pageNode], [], null),
            (meta, 4, OneU32(0x00020030), [], [], null),
            (meta, 1, OneProps([], [], (0x1C001CF3, OneAtom("Heavy page"))), [], [], null),
            (pageNode, 4, OneU32(0x0006000B), [], [], null),
            (pageNode, 1, OneProps([0x111], [], (0x24001C20, OneU32(1))), [outline], [], null),
            (outline, 4, OneU32(0x0006000C), [], [], null),
            (outline, 1, OneProps([0x111], [], (0x24001C20, OneU32(1))), [outlineElement], [], null),
            (outlineElement, 4, OneU32(0x0006000D), [], [], null),
            (text, 4, OneU32(0x0006000E), [], [], null),
            (text, 1, OneProps([], [], (0x1C001C22, OneAtom("Initial text"))), [], [], null),
        };

        var children = new List<ExGuid> { text };
        var rng = new Random(999);
        int nextNode = 1;
        for (int i = 0; i < attachmentCount; i++)
        {
            var blobData = new byte[attachmentBytesEach];
            rng.NextBytes(blobData);
            var blobWire = new BinaryWriterEx();
            new BinaryItem(blobData).Serialize(blobWire);

            ExGuid container = new(1, new Guid(nextNode++, 1, 3, 0, 1, 2, 3, 4, 5, 6, 7));
            ExGuid blobId = new(1, new Guid(nextNode++, 1, 3, 0, 1, 2, 3, 4, 5, 6, 7));
            ExGuid owner = new(1, new Guid(nextNode++, 1, 3, 0, 1, 2, 3, 4, 5, 6, 7));
            var attachGuid = Guid.NewGuid();
            pageItems.Add((container, 4, OneU32(0x00080036), [], [], null));
            pageItems.Add((container, 1, OneProps([], [], (0x1C00343E, [.. OneU32(16), .. attachGuid.ToByteArray()]),
                (0x0800343D, []), (0x1C003424, OneAtom(".bin"))), [], [], null));
            pageItems.Add((container, 2, [], [], [], blobId));
            elements.Add(OneElement(DataElementType.ObjectDataBLOBDataElementData, blobId,
                w => OneRecord(w, StreamObjectTypeHeaderStart.ObjectDataBLOB, b => b.WriteBytes(blobWire.ToArray()))));
            children.Add(owner);
            pageItems.Add((owner, 4, OneU32(0x00060035), [], [], null));
            pageItems.Add((owner, 1, OneProps([0x111], [], (0x20001D9B, []), (0x1C001D9C, OneAtom($"file{i}.bin")),
                (0x1C001C22, OneAtom($"file{i}.bin"))), [container], [], null));
        }

        pageItems.Add((outlineElement, 1, OneProps(Enumerable.Range(1, children.Count).Select(i => ((uint)i << 8) | 1).ToArray(),
            [], (0x24001C1F, OneU32((uint)children.Count))), children.ToArray(), [], null));
        AddOneNoteCell(page, pageCellManifest, pageRevision, ExGuid.Null, [(1, manifest), (2, meta)], pageItems.ToArray());

        index.Data = StorageIndexPatch.Serialize(mappings);
        var built = OneNoteOnlineStore.Read(GenericPartitionGraphSnapshot.Create(elements, graph.StorageIndex),
            OneNoteOnlineReadProfile.OneDrive);
        return (built, page, text, pageRevision);

        void AddOneNoteCell(CellId cell, ExGuid cellElement, ExGuid revision, ExGuid dependency,
            (uint Role, ExGuid Id)[] roots, params (ExGuid Id, ulong Part, byte[] Body, ExGuid[] Objs, CellId[] Cells, ExGuid? Blob)[] items)
        {
            var groupId = OneId(revision.Value + 100);
            var revElement = OneId(revision.Value + 200);
            if (!mappings.Any(m => cell.Equals(m.Cell)))
                mappings.Add(new(StreamObjectTypeHeaderStart.StorageIndexCellMapping, null, cell, cellElement, new(cellElement.Guid, cellElement.Value + 1000UL)));
            mappings.Add(new(StreamObjectTypeHeaderStart.StorageIndexRevisionMapping, revision, null, revElement, new(revElement.Guid, revElement.Value + 1000UL)));
            elements.Add(OneElement(DataElementType.CellManifestDataElementData, cellElement,
                w => OneRecord(w, StreamObjectTypeHeaderStart.CellManifestCurrentRevision, revision.Serialize)));
            elements.Add(OneElement(DataElementType.RevisionManifestDataElementData, revElement, w =>
            {
                OneRecord(w, StreamObjectTypeHeaderStart.RevisionManifest, b => { revision.Serialize(b); dependency.Serialize(b); });
                foreach (var (role, id) in roots)
                    OneRecord(w, StreamObjectTypeHeaderStart.RevisionManifestRootDeclare, b => { new ExGuid(role, OneNoteRoles).Serialize(b); id.Serialize(b); });
                OneRecord(w, StreamObjectTypeHeaderStart.RevisionManifestObjectGroupReferences, groupId.Serialize);
            }));
            elements.Add(OneGroup(groupId, items));
        }
    }

    private static FsshttpbCellRequest BuildOneNoteQueryRequest(CellId? cell, byte[]? knowledge)
    {
        var req = new FsshttpbCellRequest();
        req.SubRequests.Add(new(RequestTypes.QueryChanges)
        {
            RequestId = 1,
            Data = new QueryChangesSubRequestData
            {
                CellId = cell,
                Knowledge = knowledge is null ? null : ClientKnowledge.Deserialize(new BinaryReaderEx(knowledge)),
                AllowFragments = false,
                IncludeStorageManifest = true,
                IncludeCellChanges = true,
            },
        });
        return req;
    }

    private static (FsshttpbCellRequest Request, ExGuid NextRevision) BuildOneNoteSmallPageEdit(
        OneNoteOnlineStore current, CellId pageCell, ExGuid textObj, ExGuid baseRevision, string newText)
    {
        var currentMappings = StorageIndexPatch.Read(current.Graph.Elements.Single(e => e.DataElementExtendedGuid.Equals(current.Graph.StorageIndex)));
        var oldCellMapping = currentMappings.Single(m => pageCell.Equals(m.Cell));
        var nextRev = new ExGuid(1, Guid.NewGuid());
        var groupId = new ExGuid(1, Guid.NewGuid());
        var revElId = new ExGuid(1, Guid.NewGuid());
        var cellElId = new ExGuid(1, Guid.NewGuid());
        var group = OneGroup(groupId, (textObj, 1, OneProps([], [], (0x1C001C22, OneAtom(newText))), [], [], null));
        var revEl = OneElement(DataElementType.RevisionManifestDataElementData, revElId, w =>
        {
            OneRecord(w, StreamObjectTypeHeaderStart.RevisionManifest, b => { nextRev.Serialize(b); baseRevision.Serialize(b); });
            OneRecord(w, StreamObjectTypeHeaderStart.RevisionManifestObjectGroupReferences, groupId.Serialize);
        });
        var cellEl = StorageManifestBuilder.BuildCellManifestDataElement(cellElId, SerialNumber.Null, nextRev);
        var proposedIndexId = new ExGuid(1, Guid.NewGuid());
        var expectedIndexId = new ExGuid(1, Guid.NewGuid());
        var proposed = new DataElement(DataElementType.StorageIndexDataElementData, proposedIndexId, SerialNumber.Null)
        {
            Data = StorageIndexPatch.Serialize([
                new StorageIndexMapping(StreamObjectTypeHeaderStart.StorageIndexCellMapping, null, pageCell, cellElId, SerialNumber.Null),
                new StorageIndexMapping(StreamObjectTypeHeaderStart.StorageIndexRevisionMapping, nextRev, null, revElId, SerialNumber.Null),
            ]),
        };
        var expected = new DataElement(DataElementType.StorageIndexDataElementData, expectedIndexId, SerialNumber.Null)
        {
            Data = StorageIndexPatch.Serialize([oldCellMapping]),
        };
        var req = new FsshttpbCellRequest
        {
            DataElementPackage = new() { DataElements = [proposed, expected, cellEl, revEl, group] },
        };
        req.SubRequests.Add(new(RequestTypes.PutChanges)
        {
            RequestId = 1,
            Data = new PutChangesSubRequestData
            {
                StorageIndex = proposedIndexId,
                ExpectedStorageIndex = expectedIndexId,
                Flags = 0x38,
                HasAdditionalFlags = true,
                AdditionalFlagsBits = 0x20,
            },
        });
        return (req, nextRev);
    }

    private static ExGuid OneId(uint v) => new(v, new("11111111-2222-3333-4444-555555555555"));
    private static byte[] OneU32(uint v) => BitConverter.GetBytes(v);
    private static byte[] OneAtom(string s) { var b = Encoding.Unicode.GetBytes(s); return [.. OneU32((uint)b.Length), .. b]; }
    private static byte[] OneProps(uint[] oids, uint[] osids, params (uint Id, byte[] Value)[] props)
    {
        var w = new BinaryWriterEx();
        w.WriteUInt32((uint)oids.Length | (osids.Length == 0 ? 0x80000000u : 0));
        foreach (var o in oids) w.WriteUInt32(o);
        if (osids.Length > 0) { w.WriteUInt32((uint)osids.Length); foreach (var s in osids) w.WriteUInt32(s); }
        w.WriteUInt16((ushort)props.Length);
        foreach (var p in props) w.WriteUInt32(p.Id);
        foreach (var p in props) w.WriteBytes(p.Value);
        return w.ToArray();
    }
    private static void OneRecord(BinaryWriterEx w, StreamObjectTypeHeaderStart type, Action<BinaryWriterEx> body)
    {
        var bw = new BinaryWriterEx(); body(bw); var d = bw.ToArray();
        if (type is StreamObjectTypeHeaderStart.StorageIndexManifestMapping or
            StreamObjectTypeHeaderStart.StorageIndexCellMapping or StreamObjectTypeHeaderStart.StorageIndexRevisionMapping or
            StreamObjectTypeHeaderStart.StorageManifestSchemaGUID or StreamObjectTypeHeaderStart.StorageManifestRootDeclare or
            StreamObjectTypeHeaderStart.CellManifestCurrentRevision or StreamObjectTypeHeaderStart.RevisionManifest or
            StreamObjectTypeHeaderStart.RevisionManifestRootDeclare or StreamObjectTypeHeaderStart.RevisionManifestObjectGroupReferences)
            new StreamObjectHeaderStart16Bit(type, d.Length).Serialize(w);
        else
            new StreamObjectHeaderStart32Bit(type, d.Length).Serialize(w);
        w.WriteBytes(d);
    }
    private static DataElement OneElement(DataElementType type, ExGuid id, Action<BinaryWriterEx> write)
    {
        var w = new BinaryWriterEx(); write(w);
        return new(type, id, new(id.Guid, id.Value)) { Data = w.ToArray() };
    }
    private static DataElement OneGroup(ExGuid id, params (ExGuid Id, ulong Part, byte[] Body, ExGuid[] Objs, CellId[] Cells, ExGuid? Blob)[] items) =>
        OneElement(DataElementType.ObjectGroupDataElementData, id, w =>
        {
            new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.ObjectGroupDeclarations, 0).Serialize(w);
            foreach (var item in items)
            {
                if (item.Blob is { } blob)
                    OneRecord(w, StreamObjectTypeHeaderStart.ObjectGroupObjectBLOBDataDeclaration, b =>
                    {
                        item.Id.Serialize(b); blob.Serialize(b);
                        new Compact64bitInt(item.Part).Serialize(b);
                        new Compact64bitInt((ulong)item.Objs.Length).Serialize(b);
                        new Compact64bitInt((ulong)item.Cells.Length).Serialize(b);
                    });
                else
                    OneRecord(w, StreamObjectTypeHeaderStart.ObjectGroupObjectDeclare, b =>
                    {
                        item.Id.Serialize(b);
                        new Compact64bitInt(item.Part).Serialize(b);
                        new Compact64bitInt((ulong)item.Body.Length).Serialize(b);
                        new Compact64bitInt((ulong)item.Objs.Length).Serialize(b);
                        new Compact64bitInt((ulong)item.Cells.Length).Serialize(b);
                    });
            }
            new StreamObjectHeaderEnd8Bit(StreamObjectTypeHeaderEnd.ObjectGroupDeclarations).Serialize(w);
            new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.ObjectGroupData, 0).Serialize(w);
            foreach (var item in items)
            {
                if (item.Blob is { } blob)
                    OneRecord(w, StreamObjectTypeHeaderStart.ObjectGroupObjectDataBLOBReference, b =>
                    {
                        new Compact64bitInt((ulong)item.Objs.Length).Serialize(b);
                        foreach (var o in item.Objs) o.Serialize(b);
                        new Compact64bitInt((ulong)item.Cells.Length).Serialize(b);
                        foreach (var c in item.Cells) c.Serialize(b);
                        blob.Serialize(b);
                    });
                else
                    OneRecord(w, StreamObjectTypeHeaderStart.ObjectGroupObjectData, b =>
                    {
                        new Compact64bitInt((ulong)item.Objs.Length).Serialize(b);
                        foreach (var o in item.Objs) o.Serialize(b);
                        new Compact64bitInt((ulong)item.Cells.Length).Serialize(b);
                        foreach (var c in item.Cells) c.Serialize(b);
                        new BinaryItem(item.Body).Serialize(b);
                    });
            }
            new StreamObjectHeaderEnd8Bit(StreamObjectTypeHeaderEnd.ObjectGroupData).Serialize(w);
        });

    private static async Task<PartitionGraphSnapshot> QueryGraphAsync(CellBridgeDocumentService service, DocumentHead head, CancellationToken ct)
    {
        var req = new FsshttpbCellRequest();
        req.SubRequests.Add(new(RequestTypes.QueryChanges)
        {
            RequestId = 1,
            Data = new QueryChangesSubRequestData { IncludeStorageManifest = true, IncludeCellChanges = true },
        });
        var exec = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, req, new Dictionary<string, string>(), DocOwner, ct);
        var resp = (QueryChangesSubResponseData)exec.Response.SubResponses[0].Data!;
        return PartitionGraphSnapshot.Create(exec.Response.DataElementPackage!.DataElements, resp.StorageIndexExtendedGuid);
    }

    private static async Task<byte[]> ReadPackageBytesAsync(StorageProvider provider, DocumentPackage pkg, CancellationToken ct)
    {
        await using var s = await provider.Packages.OpenReadAsync(pkg, ct);
        var bytes = GC.AllocateUninitializedArray<byte>(checked((int)pkg.Length));
        await s.ReadExactlyAsync(bytes, ct);
        return bytes;
    }

    private static byte[] ReplaceBytes(byte[] src, string oldVal, string newVal) =>
        Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(src).Replace(oldVal, newVal, StringComparison.Ordinal));

    private static NpgsqlDataSource CreateTracedNpgsqlDataSource(string cs)
    {
        var builder = new NpgsqlDataSourceBuilder(cs);
        builder.ConfigureTracing(t => t
            .ConfigureCommandEnrichmentCallback((a, _) => a.SetTag("bench.sql", true))
            .ConfigureBatchEnrichmentCallback((a, _) => a.SetTag("bench.sql", true)));
        return builder.Build();
    }

    private static void Check(bool cond, string msg)
    {
        if (!cond) throw new InvalidOperationException(msg);
    }

    private sealed class CountingContentStore(IContentStore inner) : IContentStore
    {
        private long _readOps, _bytesRead, _writeOps, _bytesWritten;
        public bool Durable => inner.Durable;
        public bool Shared => inner.Shared;
        public long ReadOps => Volatile.Read(ref _readOps);
        public long BytesRead => Volatile.Read(ref _bytesRead);
        public long WriteOps => Volatile.Read(ref _writeOps);
        public long BytesWritten => Volatile.Read(ref _bytesWritten);
        public void Reset() { _readOps = 0; _bytesRead = 0; _writeOps = 0; _bytesWritten = 0; }
        public async ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken ct = default)
        {
            var handle = await inner.WriteAsync(source, ct);
            Interlocked.Increment(ref _writeOps);
            Interlocked.Add(ref _bytesWritten, handle.Length);
            return handle;
        }
        public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken ct = default)
        {
            Interlocked.Increment(ref _readOps);
            Interlocked.Add(ref _bytesRead, handle.Length);
            return inner.OpenReadAsync(handle, ct);
        }
    }

    private sealed class NpgsqlCommandCounter : IDisposable
    {
        private int _count;
        private readonly ActivityListener _listener;
        public int Count => Volatile.Read(ref _count);
        public void Reset() => Interlocked.Exchange(ref _count, 0);
        public NpgsqlCommandCounter()
        {
            _listener = new ActivityListener
            {
                ShouldListenTo = s => s.Name == "Npgsql",
                Sample = (ref ActivityCreationOptions<ActivityContext> _) => ActivitySamplingResult.AllData,
                ActivityStopped = a => { if (a.GetTagItem("bench.sql") is true) Interlocked.Increment(ref _count); },
            };
            ActivitySource.AddActivityListener(_listener);
        }
        public void Dispose() => _listener.Dispose();
    }

    private sealed class SqlClientCommandCounter : IDisposable, IObserver<DiagnosticListener>, IObserver<KeyValuePair<string, object?>>
    {
        private int _count;
        private readonly IDisposable _allSub;
        private readonly List<IDisposable> _subs = [];
        public int Count => Volatile.Read(ref _count);
        public void Reset() => Interlocked.Exchange(ref _count, 0);
        public SqlClientCommandCounter() => _allSub = DiagnosticListener.AllListeners.Subscribe(this);
        public void OnNext(DiagnosticListener value)
        {
            if (value.Name == "SqlClientDiagnosticListener")
                _subs.Add(value.Subscribe(this));
        }
        public void OnNext(KeyValuePair<string, object?> value)
        {
            if (value.Key == "Microsoft.Data.SqlClient.WriteCommandBefore")
                Interlocked.Increment(ref _count);
        }
        public void OnError(Exception error) { }
        public void OnCompleted() { }
        public void Dispose()
        {
            _allSub.Dispose();
            foreach (var s in _subs) s.Dispose();
        }
    }

    private sealed class StubResourceLinkResolver : IListResourceLinkResolver
    {
        public ValueTask<IReadOnlyList<ListResourceLinkLabel>> ResolveAsync(ListResourceLinkScope scope,
            IReadOnlyList<ListResourceLinkTarget> targets, CancellationToken ct = default) =>
            ValueTask.FromResult<IReadOnlyList<ListResourceLinkLabel>>(
                targets.Select(t => new ListResourceLinkLabel(scope, t, $"Label-{t.ResourceId:N}")).ToArray());
    }

    private static async Task RunWebAndDiscussionBenchmarksAsync(CancellationToken ct)
    {
        Console.WriteLine("=== 4. Browser Notes Discovery & Discussions (PostgreSQL) ===");
        await using var env = await PostgreSqlEnvironment.StartAsync(ct, initializeListsRuntime: false);
        await using var dataSource = CreateTracedNpgsqlDataSource(env.ConnectionString);
        var provider = new StorageProvider(new PostgreSqlStateStore(dataSource), new PostgreSqlContentStore(dataSource));
        var service = new CellBridgeDocumentService(provider);

        using var counter = new NpgsqlCommandCounter();

        // 4A. NoteDiscovery.ReadWindowAsync (16 shared .md notes)
        var noteBody = Encoding.UTF8.GetBytes("#project #alpha\nShared note body for discovery benchmark.\n" + new string('x', 2048));
        var noteIds = new List<Guid>(NoteDiscovery.WindowSize);
        for (int i = 0; i < NoteDiscovery.WindowSize; i++)
        {
            var head = (await service.CreateAsync($"/shared/note-{i:D2}.md", noteBody, DocOwner, ct))!;
            Check(await service.SetRecipientGrantAsync(head.ResourceId, head.LifecycleGeneration, head.AuthorityGeneration,
                DocOwner, DocReader.Identity, DocumentAccess.Read, ct) == DocumentSharingUpdateStatus.Applied, "note grant failed");
            noteIds.Add(head.ResourceId);
        }
        var outsider = new CellBridgeActor(new("bench:outsider", "outsider", "Outsider"));

        // Readable window (16/16 notes readable)
        for (int w = 0; w < 2; w++)
        {
            var (notes, _) = await NoteDiscovery.ReadWindowAsync(service, DocReader, null, "discovery", null, null, ct);
            Check(notes.Count == NoteDiscovery.WindowSize, $"Expected {NoteDiscovery.WindowSize} notes, got {notes.Count}");
        }
        {
            const int iters = 10;
            var samples = new List<double>(iters);
            long totalAlloc = 0;
            int totalSql = 0;
            for (int i = 0; i < iters; i++)
            {
                counter.Reset();
                long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
                long t0 = Stopwatch.GetTimestamp();
                var (notes, _) = await NoteDiscovery.ReadWindowAsync(service, DocReader, null, "discovery", null, null, ct);
                double ms = Stopwatch.GetElapsedTime(t0).TotalMilliseconds;
                long alloc = GC.GetTotalAllocatedBytes(precise: true) - allocBefore;
                int sql = counter.Count;
                Check(notes.Select(n => n.Id).SequenceEqual(noteIds) && notes.All(n => n.BodyStatus is null),
                    "Readable note window mismatch");
                samples.Add(ms); totalAlloc += alloc; totalSql += sql;
            }
            Console.WriteLine($"  note-discovery (16 readable)     | p50={DiagnosticMeasurements.Median(samples),7:F2} ms | alloc={totalAlloc / iters / 1024.0,7:F1} KiB | sql={totalSql / (double)iters:F1} executions/op");
        }

        // Unauthorized window (0/16 notes readable)
        for (int w = 0; w < 2; w++)
        {
            var (notes, _) = await NoteDiscovery.ReadWindowAsync(service, outsider, null, "discovery", null, null, ct);
            Check(notes.Count == 0, "outsider should see 0 notes");
        }
        {
            const int iters = 10;
            var samples = new List<double>(iters);
            long totalAlloc = 0;
            int totalSql = 0;
            for (int i = 0; i < iters; i++)
            {
                counter.Reset();
                long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
                long t0 = Stopwatch.GetTimestamp();
                var (notes, _) = await NoteDiscovery.ReadWindowAsync(service, outsider, null, "discovery", null, null, ct);
                double ms = Stopwatch.GetElapsedTime(t0).TotalMilliseconds;
                long alloc = GC.GetTotalAllocatedBytes(precise: true) - allocBefore;
                int sql = counter.Count;
                Check(notes.Count == 0, "outsider notes mismatch");
                samples.Add(ms); totalAlloc += alloc; totalSql += sql;
            }
            Console.WriteLine($"  note-discovery (16 unauthorized) | p50={DiagnosticMeasurements.Median(samples),7:F2} ms | alloc={totalAlloc / iters / 1024.0,7:F1} KiB | sql={totalSql / (double)iters:F1} executions/op");
        }

        // 4B. BrowserDocumentDiscussions (POST /api/word/{id}/discussions action: "read")
        var docxHead = (await service.CreateAsync("/shared/discuss.docx", MinimalDocx.Create("Discussion target"), DocOwner, ct))!;
        var recipientSubjects = new List<SubjectIdentity>();
        for (int i = 0; i < 8; i++)
        {
            var sub = new SubjectIdentity($"bench:user{i}", $"user{i}", $"User {i}");
            recipientSubjects.Add(sub);
            var cur = await service.GetDocumentMetadataAsync(docxHead.ResourceId, DocOwner, ct);
            Check(await service.SetRecipientGrantAsync(docxHead.ResourceId, cur.LifecycleGeneration, cur.AuthorityGeneration,
                DocOwner, sub, DocumentAccess.Read, ct) == DocumentSharingUpdateStatus.Applied, "discussion grant failed");
        }

        foreach (var withDirectory in new[] { false, true })
        {
            var tempDir = Directory.CreateTempSubdirectory("cb-bench-disc-");
            try
            {
                var builder = WebApplication.CreateBuilder(new WebApplicationOptions { EnvironmentName = "Production" });
                builder.Logging.ClearProviders();
                builder.WebHost.UseUrls("http://127.0.0.1:0");
                builder.Services.AddSingleton(provider);
                builder.Services.AddCellBridge(provider);
                builder.Services.AddSingleton<IDataProtectionProvider>(new EphemeralDataProtectionProvider());
                builder.Services.AddAntiforgery();
                builder.Services.AddAuthentication("Test")
                    .AddScheme<Microsoft.AspNetCore.Authentication.AuthenticationSchemeOptions, BenchAuthHandler>("Test", _ => { });
                builder.Services.AddAuthorization();
                builder.Services.AddCellBridgeEditors();
                builder.Services.AddSingleton(new DiscussionStorageDirectory(
                    Path.Combine(tempDir.FullName, "private"), Path.Combine(tempDir.FullName, "wwwroot")));
                builder.Services.AddCellBridgeEditorDiscussions<FileEditorDiscussionStore>();
                if (withDirectory)
                    builder.Services.AddSingleton<IEditorDiscussionDirectory>(new BenchDiscussionDirectory(recipientSubjects));

                await using var app = builder.Build();
                app.UseAuthentication();
                app.UseAuthorization();
                app.MapCellBridgeEditors(o => { o.EnableWord = true; o.EnableWorkbook = false; o.EnableSlides = false; });
                await app.StartAsync(ct);

                var address = app.Services.GetRequiredService<IServer>().Features.Get<IServerAddressesFeature>()!.Addresses.First();
                using var http = new HttpClient { BaseAddress = new Uri(address) };
                using var viewResp = await http.GetAsync($"/api/word/{docxHead.ResourceId:D}", ct);
                viewResp.EnsureSuccessStatusCode();
                var cookie = viewResp.Headers.GetValues("Set-Cookie").First().Split(';', 2)[0];
                var viewJson = await viewResp.Content.ReadFromJsonAsync<JsonElement>(ct);
                var csrf = viewJson.GetProperty("csrfToken").GetString()!;
                var endpoint = $"/api/word/{docxHead.ResourceId:D}/discussions";

                async Task<JsonElement> PostReadAsync()
                {
                    using var req = new HttpRequestMessage(HttpMethod.Post, endpoint)
                    {
                        Content = JsonContent.Create(new { action = "read" }),
                    };
                    req.Headers.Add("Cookie", cookie);
                    req.Headers.Add("RequestVerificationToken", csrf);
                    using var resp = await http.SendAsync(req, ct);
                    resp.EnsureSuccessStatusCode();
                    return await resp.Content.ReadFromJsonAsync<JsonElement>(ct);
                }

                for (int w = 0; w < 3; w++)
                {
                    var j = await PostReadAsync();
                    Check(j.GetProperty("canPost").GetBoolean()
                        && j.GetProperty("recipients").GetArrayLength() == (withDirectory ? recipientSubjects.Count : 0),
                        "Discussion read permissions or recipients mismatch");
                }

                const int iters = 20;
                var samples = new List<double>(iters);
                long totalAlloc = 0;
                int totalSql = 0;
                for (int i = 0; i < iters; i++)
                {
                    counter.Reset();
                    long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
                    long t0 = Stopwatch.GetTimestamp();
                    var j = await PostReadAsync();
                    double ms = Stopwatch.GetElapsedTime(t0).TotalMilliseconds;
                    long alloc = GC.GetTotalAllocatedBytes(precise: true) - allocBefore;
                    int sql = counter.Count;
                    Check(j.GetProperty("canPost").GetBoolean()
                        && j.GetProperty("recipients").GetArrayLength() == (withDirectory ? recipientSubjects.Count : 0),
                        "Discussion read permissions or recipients mismatch");
                    samples.Add(ms); totalAlloc += alloc; totalSql += sql;
                }
                var label = withDirectory ? "discussions read (dir=8)" : "discussions read (no dir)";
                Console.WriteLine($"  {label,-32} | p50={DiagnosticMeasurements.Median(samples),7:F2} ms | alloc={totalAlloc / iters / 1024.0,7:F1} KiB | sql={totalSql / (double)iters:F1} executions/op");
            }
            finally
            {
                tempDir.Delete(recursive: true);
            }
        }
        Console.WriteLine();
    }

    private sealed class BenchDiscussionDirectory(IReadOnlyList<SubjectIdentity> candidates) : IEditorDiscussionDirectory
    {
        public ValueTask<IReadOnlyList<SubjectIdentity>> ListCandidatesAsync(DocumentHead head, CellBridgeActor actor,
            int limit, CancellationToken cancellationToken) =>
            ValueTask.FromResult<IReadOnlyList<SubjectIdentity>>(candidates.Take(limit).ToArray());
    }

    private sealed class BenchAuthHandler(
        Microsoft.Extensions.Options.IOptionsMonitor<Microsoft.AspNetCore.Authentication.AuthenticationSchemeOptions> options,
        Microsoft.Extensions.Logging.ILoggerFactory logger, System.Text.Encodings.Web.UrlEncoder encoder)
        : Microsoft.AspNetCore.Authentication.AuthenticationHandler<Microsoft.AspNetCore.Authentication.AuthenticationSchemeOptions>(options, logger, encoder)
    {
        protected override Task<Microsoft.AspNetCore.Authentication.AuthenticateResult> HandleAuthenticateAsync()
        {
            var identity = new System.Security.Claims.ClaimsIdentity([
                new(CellBridgeActor.SubjectClaim, DocOwner.Identity.Subject),
                new(System.Security.Claims.ClaimTypes.Name, DocOwner.Identity.Login),
                new(CellBridgeActor.DisplayNameClaim, DocOwner.Identity.DisplayName),
                new(CellBridgeActor.CreateClaim, "true"),
            ], "Test");
            return Task.FromResult(Microsoft.AspNetCore.Authentication.AuthenticateResult.Success(
                new Microsoft.AspNetCore.Authentication.AuthenticationTicket(new System.Security.Claims.ClaimsPrincipal(identity), "Test")));
        }
    }

    private sealed class BenchReaderAuthHandler(
        Microsoft.Extensions.Options.IOptionsMonitor<Microsoft.AspNetCore.Authentication.AuthenticationSchemeOptions> options,
        Microsoft.Extensions.Logging.ILoggerFactory logger, System.Text.Encodings.Web.UrlEncoder encoder)
        : Microsoft.AspNetCore.Authentication.AuthenticationHandler<Microsoft.AspNetCore.Authentication.AuthenticationSchemeOptions>(options, logger, encoder)
    {
        protected override Task<Microsoft.AspNetCore.Authentication.AuthenticateResult> HandleAuthenticateAsync()
        {
            var identity = new System.Security.Claims.ClaimsIdentity([
                new(CellBridgeActor.SubjectClaim, DocReader.Identity.Subject),
                new(System.Security.Claims.ClaimTypes.Name, DocReader.Identity.Login),
                new(CellBridgeActor.DisplayNameClaim, DocReader.Identity.DisplayName),
            ], "Test");
            return Task.FromResult(Microsoft.AspNetCore.Authentication.AuthenticateResult.Success(
                new Microsoft.AspNetCore.Authentication.AuthenticationTicket(new System.Security.Claims.ClaimsPrincipal(identity), "Test")));
        }
    }
}
