---
name: cellbridge-perf
description: Performance, concurrency, caching, SQL scaling, and operational-safety checklist for CellBridge. Load when adding or changing a document format, rewrite path, storage/SQL query, cache or memory budget, lock/concurrency path, protocol endpoint (FSSHTTP, OCS, RTC, MCP, browser editors), or when running a performance or architecture review.
---

# CellBridge Performance and Operational Safety

Use this checklist before implementing or reviewing changes to document pipelines, storage/Lists queries, protocol endpoints, caches, or concurrency primitives. See [Operation costs](../../../docs/office-operation-costs.md) for the workload cost model.

## 1. Stay `O(touched bytes)` and Single-Pass

- **Reuse existing streaming primitives**: Use `ChunkMapStream`, `CompositePackageStream`, raw local-record ZIP rewriting (as in `RawOfficeZip`), incremental `ValidatedZipIndex`, and `QueryResponseSpool`.
- **No whole-file `byte[]` buffering or recompression**: Never materialize an entire package into `byte[]` for delta edits, range reads, `HEAD` requests, or scoped queries. Never open a package with `ZipArchiveMode.Create` to rewrite a few entries — copy untouched local records verbatim and use `CompressionLevel.NoCompression` for already-compressed media (`.png`, `.jpg`, `.jpeg`).
- **Parse, inflate, and hash once**: Combine validation (CRC-32, expanded size, structure) and metadata extraction in one pass instead of decompressing or parsing the same XML/binary stream twice.
- **Avoid exception-driven control flow on hot paths**: Use non-throwing `TryParse*` helpers instead of catching `InvalidDataException` on normal binary/stream boundaries.

## 2. Lock Scope, Read Concurrency, and SQL Scaling

- **Keep exclusive locks off read-only paths**: Never hold a per-document `SemaphoreSlim` or workspace-wide lock across read-only polls (`GET_REVISION`, metadata reads), avoidable DB/network I/O, or post-commit authorization. Keep serialization where a mutation requires it (such as a repository commit and room update), and recheck version/state when work moves outside the gate.
- **Gate redundant re-reads**: Do not repeat `FindAsync` / `ReadControlAsync` post-authorization re-reads when no external authorization provider is configured.
- **Batch inside transactions**: Never run per-item SQL loops, per-item readback verification queries, or `ChangeTracker.Clear()` loops inside a transaction or workspace lock. Project key/digest columns instead of loading and deserializing full JSON rows for retained history.
- **Keep PostgreSQL and SQL Server in parity**: Match constraints (`CHECK`, singleton guards), binary collations (`Latin1_General_100_BIN2` / `"C"`), `FORCESEEK`/`OPENJSON` or equivalent plan-stable batching, least-privilege runtime `DELETE`/role grants, and avoid non-inlineable scalar UDFs on indexed predicates.

## 3. Fail-Closed on Security, Tolerant on Protocol Hints

- **Security vs. protocol rigidity**: Fail closed on authentication, authorization, size/expansion limits, and data corruption. Do **not** reject unknown optional protocol fields, optimization hints (such as `ExclusionFilter`), or benign client metadata variations with `400` or `501`.
- **Do not over-build server-side format parsers/compilers**: When desktop Office or the client already produces the authoritative package, avoid gating edits on a strict server-side XML/binary subset parser. Keep any experimental format compiler opt-in (off by default).
- **No security theater**: Do not encrypt non-secret content checksums or digests (such as SpookyHash V2, CRC-32, or SHA-256) with host-local `IDataProtectionProvider` — it adds multi-host/restart fragility with zero security gain.

## 4. Scoped Caches, Eviction, and Lockout Escape Hatches

- **DI-scoped and bounded**: Never use undisposed `static` caches. Scope caches to DI, size individual entries (avoid all-or-nothing whole-document entries that exceed the cache limit), and evict under LRU or memory pressure so one document cannot starve unrelated documents into `413` errors.
- **Cache negative discovery results**: When format/feature eligibility checks open or parse document XML, cache negative (`false`) results keyed by revision/digest so ineligible documents are not re-parsed on every poll.
- **Every pending lock needs an escape hatch**: Any pending state that blocks browser edits, FSSHTTP saves, restores, renames, or document deletion must have a bounded abandonment TTL or an explicit discard/recovery path so one crashed client cannot permanently lock a document.
- **Keep accounting symmetrical**: Whenever a write path inserts auxiliary rows (such as package indexes) and charges `StoredBytes`, ensure retention/pruning removes unreferenced rows and subtracts the exact same bytes.

## 5. Async, Concurrency, and Disposal Hygiene

- **No sync-over-async**: Never call `.GetAwaiter().GetResult()` or `.Wait()` on async I/O or async locks from ASP.NET Core request threads. Prefetch needed slices asynchronously instead.
- **No CPU hashing or I/O inside `lock`**: Check state under `lock`, release the lock before computing SHA-256 or doing I/O, then re-acquire to record the result.
- **Safe disposal**: Dispose a `CancellationTokenSource` only after its consuming task has finished (await with `ConfigureAwaitOptions.SuppressThrowing` if detaching). In `DisposeAsync`, suppress secondary drain/cleanup faults so disposal never masks the primary exception.
- **Isolate admission pools**: Do not share a low-concurrency upload admission pool with latency-sensitive real-time collaboration traffic.

## 6. Verification and Benchmarking

For any new file format, rewrite path, cache, lock, or batch/search endpoint:

1. **Test scaling, not just correctness**: Add regression assertions for **storage bytes read** (untouched media/attachments must stay unread for scoped reads and composite rewrite planning; for full-package output such as byte-returning `RawOfficeZip.Rewrite`, verify retained records are copied verbatim without inflation or recompression), **SQL query counts**, and **managed allocations**.
2. **Measure on real databases, not only `TestServer`**: Concurrency and lock contention look deceptively fast on in-process `TestServer`; verify multi-client/multi-host paths against PostgreSQL and SQL Server.
3. **Isolate test state**: Never assert global temp-directory file counts across parallel test processes.
4. **Run relevant benchmarks** before and after changes (report median latency, allocations, storage bytes read, and SQL query counts):
   - Document & change-feed benchmarks: `dotnet run -c Release --project benchmark/CellBridge.Benchmarks`
   - Storage benchmarks: `dotnet run -c Release --project benchmark/CellBridge.Storage.Benchmark`
   - Allocation benchmarks: `dotnet run -c Release --project benchmark/CellBridge.Allocations.Benchmark`
   - Lists benchmarks: `dotnet run -c Release --project benchmark/CellBridge.Lists.Benchmark`
