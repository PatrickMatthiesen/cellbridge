using System.Buffers.Binary;
using System.IO.Compression;
using System.Net;
using System.Security.Claims;
using System.Text;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Client.Excel;
using CellBridge.Client.Word;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.Tests;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Hosting.Server;
using Microsoft.AspNetCore.Hosting.Server.Features;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;

namespace CellBridge.Client.Tests;

public sealed class DocumentSessionScenarioTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task DiscoveryUsesTheCanonicalUrlWhenResourceIdIsOmitted(bool overHttp)
    {
        await using var host = await ScenarioHost.StartAsync(overHttp);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        var document = await host.CreateAsync(original);
        var initialUrl = new UriBuilder(host.DocumentUrl) { Query = "source=alias" }.Uri;
        var requests = new List<FssHttpRequest>();
        var transport = new InterceptRequests(host.Transport, async (request, send) =>
        {
            requests.Add(Assert.Single(CellStorageRequestParser.Parse(request.ToSoapEnvelope()).Requests));
            var execution = await send();
            if (requests.Count == 1)
            {
                var response = Assert.Single(execution.Response.Responses);
                Assert.Equal(document.ResourceId.ToString("N"), response.ResourceId);
                response.ResourceId = null;
            }
            return execution;
        });

        await using (var session = await CellBridgeDocumentSession.OpenAsync(transport, initialUrl,
            new() { Mode = CellBridgeDocumentSessionMode.EagerWriter, EnableRealTime = false }))
        {
            Assert.Equal(host.DocumentUrl, session.DocumentUri);
            Assert.Null(session.ResourceId);
            Assert.Equal(original, session.GetSnapshot().Package);
            var changed = AddEntry(original, "custom/url.txt", "saved by URL"u8);
            Assert.True((await session.TryCommitAsync(session.GetSnapshot().Revision, changed)).Succeeded);
        }

        Assert.Equal(initialUrl.AbsoluteUri, requests[0].Url);
        Assert.True(requests[0].UseResourceId);
        Assert.Equal(SubRequestType.WhoAmI, Assert.Single(requests[0].SubRequests).Type);
        Assert.Equal("CellBridge", requests[0].RequestAttributes["UserAgentClient"]);
        Assert.All(requests, request => Assert.Null(request.ResourceId));
        Assert.NotEmpty(requests.Skip(1));
        Assert.All(requests.Skip(1), request =>
        {
            Assert.Equal(host.DocumentUrl.AbsoluteUri, request.Url);
            Assert.False(request.UseResourceId);
        });
    }

    [Fact]
    public async Task DiscoveryPreservesOpaqueNonGuidResourceId()
    {
        const string opaqueId = "0123456789ABCDEF!s00112233445566778899aabbccddeeff";
        var requests = new List<FssHttpRequest>();
        await using var host = await ScenarioHost.StartAsync(overHttp: false);
        var document = await host.CreateAsync(OfficeDocumentTemplates.CreateExcelWorkbook());
        var transport = new InterceptRequests(host.Transport, async (request, send) =>
        {
            var parsed = Assert.Single(CellStorageRequestParser.Parse(request.ToSoapEnvelope()).Requests);
            requests.Add(parsed);
            if (parsed.ResourceId == opaqueId)
            {
                request.Requests[0].ResourceId = document.ResourceId.ToString("N");
            }
            var execution = await send();
            var response = Assert.Single(execution.Response.Responses);
            response.ResourceId = opaqueId;
            var roundTripped = CellStorageResponseParser.Parse(
                Encoding.UTF8.GetBytes(execution.Response.ToSoapEnvelope()),
                execution.Response.SoapContentType,
                request);
            return new(roundTripped, []);
        });

        await using (var session = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.Reader, EnableRealTime = false }))
        {
            Assert.Equal(opaqueId, session.ResourceId);
        }

        Assert.NotEmpty(requests.Skip(1));
        Assert.All(requests.Skip(1), request =>
        {
            Assert.True(request.UseResourceId);
            Assert.Equal(opaqueId, request.ResourceId);
        });
    }

    [Fact]
    public async Task DiscoveryHonorsUrlIsEncodedForHashAndPercent()
    {
        var requests = new List<FssHttpRequest>();
        await using var host = await ScenarioHost.StartAsync(overHttp: false);
        await host.CreateAsync(OfficeDocumentTemplates.CreateExcelWorkbook());
        var origin = new Uri(host.DocumentUrl.GetLeftPart(UriPartial.Authority));
        var unencodedCanonical = origin.AbsoluteUri + "Docs/Q#1 50%.docx";
        var expectedEncoded = new Uri(origin, "/Docs/Q%231%2050%25.docx");
        var transport = new InterceptRequests(host.Transport, async (request, send) =>
        {
            var parsed = Assert.Single(CellStorageRequestParser.Parse(request.ToSoapEnvelope()).Requests);
            requests.Add(parsed);
            if (parsed.Url == expectedEncoded.AbsoluteUri)
                request.Requests[0].Url = host.DocumentUrl.AbsoluteUri;
            var execution = await send();
            var response = Assert.Single(execution.Response.Responses);
            response.Url = unencodedCanonical;
            response.UrlIsEncoded = false;
            return execution;
        });

        await using var session = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.Reader, EnableRealTime = false });

        Assert.Equal(expectedEncoded, session.DocumentUri);
        Assert.Empty(session.DocumentUri.Fragment);
        Assert.NotEmpty(requests.Skip(1));
        Assert.All(requests.Skip(1), request => Assert.Equal(expectedEncoded.AbsoluteUri, request.Url));
    }

    [Fact]
    public async Task AnUnknownResourceIdDoesNotRetryDiscoveryOrUseTheUrl()
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: true);
        await host.CreateAsync(OfficeDocumentTemplates.CreateExcelWorkbook());
        var unknown = Guid.NewGuid();
        var requests = new List<FssHttpRequest>();
        var transport = new InterceptRequests(host.Transport, async (request, send) =>
        {
            requests.Add(Assert.Single(request.Requests));
            var execution = await send();
            if (requests.Count == 1)
                Assert.Single(execution.Response.Responses).ResourceId = unknown.ToString("D");
            return execution;
        });

        var error = await Assert.ThrowsAsync<CellBridgeProtocolException>(() => CellBridgeDocumentSession.OpenAsync(
            transport, host.DocumentUrl, new() { Mode = CellBridgeDocumentSessionMode.EagerWriter }));

        Assert.Equal("FileNotExistsOrCannotBeCreated", error.ErrorCode);
        Assert.Equal(2, requests.Count);
        Assert.Equal(unknown.ToString("D"), requests[1].ResourceId);
        Assert.True(requests[1].UseResourceId);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ReaderTracksSavesWithoutAcquiringASchemaLock(bool overHttp)
    {
        await using var host = await ScenarioHost.StartAsync(overHttp);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        var changed = AddEntry(original, "custom/change.txt", "saved by writer"u8);
        var document = await host.CreateAsync(original);

        await using (var reader = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl))
        {
            var initial = reader.GetSnapshot();
            Assert.Equal(original, initial.Package);
            var reading = await host.ReadControlAsync(document.ResourceId);
            Assert.Single(reading.Editors);
            Assert.Empty(reading.Coordination.SchemaOwners);

            await using (var writer = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl,
                new CellBridgeDocumentSessionOptions { Mode = CellBridgeDocumentSessionMode.EagerWriter }))
            {
                var writing = await host.ReadControlAsync(document.ResourceId);
                Assert.Equal(2, writing.Editors.Length);
                Assert.Single(writing.Coordination.SchemaOwners);

                Assert.True((await writer.TryCommitAsync(writer.GetSnapshot().Revision, changed)).Succeeded);
                Assert.Equal(changed, writer.GetSnapshot().Package);
                await reader.SyncAsync();
                Assert.NotEqual(initial.Revision, reader.GetSnapshot().Revision);
                Assert.Equal(changed, reader.GetSnapshot().Package);
            }

            var remaining = await host.ReadControlAsync(document.ResourceId);
            Assert.Single(remaining.Editors);
            Assert.Empty(remaining.Coordination.SchemaOwners);
        }
        Assert.Empty((await host.ReadControlAsync(document.ResourceId)).Editors);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task DistinctExcelCoauthorsMergeDisjointEditsDetectOverlapAndHonorRevocation(bool overHttp)
    {
        await using var host = await ScenarioHost.StartAsync(overHttp);
        var document = await host.CreateAsync(OfficeDocumentTemplates.CreateExcelWorkbook());
        await host.SetPeerAccessAsync(document.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        var options = new CellBridgeDocumentSessionOptions { Mode = CellBridgeDocumentSessionMode.EagerWriter };
        await using var first = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, options);
        await using var second = await CellBridgeDocumentSession.OpenAsync(host.PeerTransport, host.DocumentUrl, options);
        var firstWorkbook = new ExcelWorkbookSession(first);
        var secondWorkbook = new ExcelWorkbookSession(second);
        var sheet = Assert.Single(firstWorkbook.ListSheets()).SheetId;
        var firstRead = firstWorkbook.ReadRangeAtRevision(sheet, "A1:B1");
        var secondRead = secondWorkbook.ReadRangeAtRevision(sheet, "A1:B1");
        Assert.Equal(firstRead.Revision, secondRead.Revision);
        var control = await host.ReadControlAsync(document.ResourceId);
        Assert.Equal(new[] { "client-tests:owner", "client-tests:peer" },
            control.Coordination.SchemaOwners.Select(lease => lease.OwnerSubject).Order(StringComparer.Ordinal));

        var disjoint = await Task.WhenAll(
            firstWorkbook.SetCellsAsync(sheet, [new("A1", ExcelCellValue.Number(10))], firstRead.Revision),
            secondWorkbook.SetCellsAsync(sheet, [new("B1", ExcelCellValue.Number(20))], secondRead.Revision));
        Assert.All(disjoint, result => Assert.Equal(ExcelWriteStatus.Success, result.Status));
        var shared = await firstWorkbook.SyncAsync();
        Assert.Equal(shared, await secondWorkbook.SyncAsync());
        Assert.Equal(new[] { "10", "20" }, secondWorkbook.ReadRange(sheet, "A1:B1").Select(cell => cell.Value.RawValue));

        var overwrite = await firstWorkbook.SetCellsAsync(sheet, [new("A1", ExcelCellValue.Number(30))], shared);
        Assert.Equal(ExcelWriteStatus.Success, overwrite.Status);
        var overlap = await secondWorkbook.SetCellsAsync(sheet, [new("A1", ExcelCellValue.Number(40))], shared);
        Assert.Equal(ExcelWriteStatus.CellConflict, overlap.Status);
        Assert.Equal(new ExcelCellConflict("A1", ExcelCellValue.Number(10), ExcelCellValue.Number(30), ExcelCellValue.Number(40)),
            Assert.Single(overlap.Conflicts));

        await host.SetPeerAccessAsync(document.ResourceId, DocumentAccess.Read);
        var newest = await secondWorkbook.SyncAsync();
        Assert.Equal(overwrite.Revision, newest);
        var denied = await Assert.ThrowsAsync<CellBridgeProtocolException>(() =>
            secondWorkbook.SetCellsAsync(sheet, [new("B1", ExcelCellValue.Number(40))], newest));
        Assert.Equal($"HResult {CellBridgeAuthorization.AccessDeniedHResult}", denied.ErrorCode);
        Assert.Equal(overwrite.Revision, await firstWorkbook.SyncAsync());
        Assert.Equal(new[] { "30", "20" }, firstWorkbook.ReadRange(sheet, "A1:B1").Select(cell => cell.Value.RawValue));
    }

    [Fact]
    public async Task HostCommitQueriesOnlyTheFilePartitionAndSavesAMultiChunkPackage()
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: false);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        var first = await host.CreateAsync(original);
        var current = AddEntry(original, "custom/large.bin", new byte[FsshttpdChunker.DefaultChunkSize]);
        var requests = new List<FssHttpSubRequest>();
        var transport = new InterceptRequests(host.Transport, (request, send) =>
        {
            requests.Add(Assert.Single(Assert.Single(request.Requests).SubRequests));
            return send();
        });
        await using (var writer = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.EagerWriter, EnableRealTime = false }))
        {
            Assert.Equal(new[] { Guid.Empty, StoredDocument.MetadataPartitionId, StoredDocument.EditorsTablePartitionId },
                requests.Where(request => request.Type == SubRequestType.Cell)
                    .Select(request => Guid.Parse(request.SubRequestDataAttributes["PartitionID"])));
            Assert.True((await writer.TryCommitAsync(writer.GetSnapshot().Revision, current)).Succeeded);
        }

        requests.Clear();
        var expected = (await host.ReadControlAsync(first.ResourceId)).Head.Package;
        await using var session = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, new()
        {
            Mode = CellBridgeDocumentSessionMode.EagerWriter,
            EnableRealTime = false,
            AutomaticallyRenewParticipation = false,
            HostManagedCommit = (Guid.NewGuid(), expected),
        });
        Assert.Equal(new[] { SubRequestType.WhoAmI, SubRequestType.SchemaLock, SubRequestType.Cell },
            requests.Select(request => request.Type));
        Assert.Equal("GetLock", requests[1].SubRequestDataAttributes["SchemaLockRequestType"]);
        Assert.Equal(Guid.Empty, Guid.Parse(requests[2].SubRequestDataAttributes["PartitionID"]));

        var revision = new ExGuid(expected.Root.StorageIndex.Value, expected.Root.StorageIndex.Guid).ToString();
        var changed = AddEntry(current, "custom/new.txt", "saved"u8);
        Assert.True((await session.TryCommitAsync(revision, changed)).Succeeded);
        Assert.Equal(changed, session.GetSnapshot().Package);
        Assert.All(requests.Where(request => request.Type == SubRequestType.Cell), request =>
            Assert.Equal(Guid.Empty, Guid.Parse(request.SubRequestDataAttributes["PartitionID"])));
    }

    [Fact]
    public async Task HostCommitCanOpenTheCurrentFileWhenPastPayloadsExceedTheSessionLimit()
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: false);
        var current = OfficeDocumentTemplates.CreateExcelWorkbook();
        var head = await host.CreateAsync(AddEntry(current, "custom/old.bin", new byte[1024 * 1024]));
        await using (var writer = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.EagerWriter }))
        {
            Assert.True((await writer.TryCommitAsync(writer.GetSnapshot().Revision, current)).Succeeded);
        }

        var expected = (await host.ReadControlAsync(head.ResourceId)).Head.Package;
        await using var session = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl,
            new()
            {
                Mode = CellBridgeDocumentSessionMode.EagerWriter,
                MaxGraphBytes = 256 * 1024,
                HostManagedCommit = (Guid.NewGuid(), expected),
            });
        Assert.Equal(current, session.GetSnapshot().Package);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task HostCommitCanSaveAnInheritedFileFromAMultiCellGraph(bool blob)
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: false);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        var first = await host.CreateAsync(original);
        var fixture = new GraphFixture(AddEntry(original, "custom/fixture.txt", "fixture"u8), blob);
        var current = await host.PublishFileGraphAsync(first, fixture);
        var scopes = new List<CellId?>();
        var transport = new InterceptRequests(host.Transport, (request, send) =>
        {
            if (ReadFileOperation(request) is QueryChangesSubRequestData query)
                scopes.Add(query.CellId);
            return send();
        });
        await using var session = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.EagerWriter, HostManagedCommit = (Guid.NewGuid(), current.Package) });

        Assert.Equal(new CellId?[] { fixture.Cell, new(ExGuid.Null, ExGuid.Null) }, scopes);
        var snapshot = session.GetSnapshot();
        Assert.Equal(fixture.Bytes, snapshot.Package);
        snapshot.Package[0] ^= 1;
        Assert.Equal(fixture.Bytes, session.GetSnapshot().Package);
        var edit = AddEntry(fixture.Bytes, "custom/edited.txt", "edited"u8);
        Assert.True((await session.TryCommitAsync(snapshot.Revision, edit)).Succeeded);
        Assert.Equal(edit, session.GetSnapshot().Package);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task HostCommitDetectsPublicationChangingTheFileRoot(bool whilePaging, bool removeOldCell)
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: false);
        var original = AddEntry(OfficeDocumentTemplates.CreateExcelWorkbook(), "custom/large.bin", new byte[4096]);
        var first = await host.CreateAsync(original);
        await using var writer = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.EagerWriter, EnableRealTime = false });
        var fixture = new GraphFixture(AddEntry(original, "custom/changed.txt", "changed"u8));
        DocumentHead? published = null;
        var fileQueries = 0;
        var transport = new InterceptRequests(host.Transport, async (request, send) =>
        {
            var operation = ReadFileOperation(request);
            Assert.IsNotType<PutChangesSubRequestData>(operation);
            if (operation is not QueryChangesSubRequestData || ++fileQueries != 1)
                return await send();

            if (!whilePaging)
            {
                published = await host.PublishFileGraphAsync(first, fixture, writer.ClientId, removeOldCell);
                return await send();
            }

            var page = await send();
            var outer = Assert.Single(Assert.Single(page.Response.Responses).SubResponses);
            var binary = outer.BinaryResponse ?? FsshttpbResponse.FromBytes(Assert.IsType<byte[]>(outer.SubResponseDataBase64));
            Assert.True(Assert.IsType<QueryChangesSubResponseData>(Assert.Single(binary.SubResponses).Data).PartialResult);
            published = await host.PublishFileGraphAsync(first, fixture, writer.ClientId, removeOldCell);
            return page;
        });

        var error = await Assert.ThrowsAsync<CellBridgeProtocolException>(() =>
            CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, new()
            {
                Mode = CellBridgeDocumentSessionMode.EagerWriter,
                // A stale page may omit its index. The server must reject it before
                // the client runs out of pages, even if the old cell still exists.
                QueryPageBytes = 1024,
                MaxQueryPages = whilePaging ? 2 : 1,
                HostManagedCommit = (Guid.NewGuid(), first.Package),
            }));
        Assert.NotNull(published);
        Assert.NotEqual(first.Package.Root.Cell, published.Package.Root.Cell);
        Assert.NotEqual(first.Package.Root.StorageIndex, published.Package.Root.StorageIndex);
        Assert.Equal("CoherencyFailure", error.ErrorCode);
        Assert.Equal(whilePaging ? 2 : 1, fileQueries);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task HostCommitPreservesScopedQueryFailures(bool accessDenied)
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: false);
        var head = await host.CreateAsync(OfficeDocumentTemplates.CreateExcelWorkbook());
        var fileQueries = 0;
        var transport = new InterceptRequests(host.Transport, async (request, send) =>
        {
            var execution = await send();
            if (ReadFileOperation(request) is not QueryChangesSubRequestData)
                return execution;

            fileQueries++;
            var outer = Assert.Single(Assert.Single(execution.Response.Responses).SubResponses);
            var binary = outer.BinaryResponse ?? FsshttpbResponse.FromBytes(Assert.IsType<byte[]>(outer.SubResponseDataBase64));
            if (accessDenied)
            {
                var operation = Assert.Single(binary.SubResponses);
                operation.Status = true;
                operation.Error = CellBridgeAuthorization.AccessError();
            }
            else
            {
                binary.DataElementPackage!.DataElements.RemoveAll(element =>
                    element.DataElementType == DataElementType.CellManifestDataElementData);
            }
            outer.SubResponseDataBase64 = binary.ToByteArray();
            return execution with { Response = CellStorageResponseParser.Parse(execution.Response.ToSoapEnvelope(), request) };
        });
        var options = new CellBridgeDocumentSessionOptions
        {
            Mode = CellBridgeDocumentSessionMode.EagerWriter,
            HostManagedCommit = (Guid.NewGuid(), head.Package),
        };

        if (accessDenied)
        {
            var error = await Assert.ThrowsAsync<CellBridgeProtocolException>(() =>
                CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, options));
            Assert.Equal($"HResult {CellBridgeAuthorization.AccessDeniedHResult}", error.ErrorCode);
        }
        else
        {
            var error = await Assert.ThrowsAsync<InvalidDataException>(() =>
                CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, options));
            Assert.Contains("cell manifest", error.Message);
        }
        Assert.Equal(1, fileQueries);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task HostCommitRejectsMismatchedGraphEvenWhenThePackageBytesMatch(bool wrongRevision)
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: false);
        var head = await host.CreateAsync(OfficeDocumentTemplates.CreateExcelWorkbook());
        var root = head.Package.Root;
        var missing = new ExtendedId(1, Guid.NewGuid());
        var corrupt = wrongRevision ? root with { Revision = missing } : root with { RootObject = missing };
        var error = await Assert.ThrowsAsync<InvalidDataException>(() =>
            CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, new()
            {
                Mode = CellBridgeDocumentSessionMode.EagerWriter,
                HostManagedCommit = (Guid.NewGuid(), head.Package with { Root = corrupt }),
            }));
        Assert.Contains("package root", error.Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task HostCommitRejectsMismatchedPackageBeforeUpload(bool wrongLength)
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: false);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        var head = await host.CreateAsync(original);
        var expected = wrongLength
            ? head.Package with { Length = head.Package.Length + 1 }
            : head.Package with { PackageDigest = new string('0', 64) };
        var requests = 0;
        var transport = new InterceptRequests(host.Transport, (_, send) =>
        {
            requests++;
            return send();
        });
        await using var session = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl,
            new()
            {
                Mode = CellBridgeDocumentSessionMode.EagerWriter,
                AutomaticallyRenewParticipation = false,
                EnableRealTime = false,
                HostManagedCommit = (Guid.NewGuid(), expected),
            });

        var before = requests;
        var revision = new ExGuid(expected.Root.StorageIndex.Value, expected.Root.StorageIndex.Guid).ToString();
        var result = await session.TryCommitAsync(revision, original);
        Assert.Equal(CellBridgeCommitStatus.Conflict, result.Status);
        Assert.Equal(before, requests);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ConcurrentWritersRejectAStalePackageAndCanCommitAfterSync(bool overHttp)
    {
        await using var host = await ScenarioHost.StartAsync(overHttp);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        var document = await host.CreateAsync(original);
        var firstEdit = AddEntry(original, "custom/first.txt", "first"u8);
        var staleEdit = AddEntry(original, "custom/second.txt", "second"u8);
        var merged = AddEntry(firstEdit, "custom/second.txt", "second"u8);
        var options = new CellBridgeDocumentSessionOptions { Mode = CellBridgeDocumentSessionMode.EagerWriter };
        await using var first = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, options);
        await using var second = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, options);

        var joined = await host.ReadControlAsync(document.ResourceId);
        Assert.Equal(2, joined.Coordination.SchemaOwners.Length);
        Assert.Equal(2, joined.Editors.Select(editor => editor.ClientId).Distinct().Count());

        var initial = second.GetSnapshot().Revision;
        Assert.Equal(initial, first.GetSnapshot().Revision);
        var submitted = firstEdit.ToArray();
        Assert.True((await first.TryCommitAsync(initial, submitted)).Succeeded);
        submitted[0] ^= 1;
        Assert.Equal(firstEdit, first.GetSnapshot().Package);
        Assert.Equal(CellBridgeCommitStatus.Conflict, (await second.TryCommitAsync(initial, staleEdit)).Status);

        await second.SyncAsync();
        Assert.Equal(firstEdit, second.GetSnapshot().Package);
        Assert.True((await second.TryCommitAsync(second.GetSnapshot().Revision, merged)).Succeeded);
        await first.SyncAsync();
        Assert.Equal(merged, first.GetSnapshot().Package);
        Assert.Equal(document.ContentVersion + 2, (await host.ReadControlAsync(document.ResourceId)).Head.ContentVersion);
    }

    [Fact]
    public async Task HttpUploadsFollowWriterMembershipAndReplayTheOriginalProposal()
    {
        var capture = new CaptureHttpCellRequests();
        await using var host = await ScenarioHost.StartAsync(overHttp: true, ownerHttpHandler: capture);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        var document = await host.CreateAsync(original);
        await host.SetPeerAccessAsync(document.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        CellBridgeDocumentSession? peer = null;
        var transport = new InterceptSaveResponses(host.Transport, async (attempt, send) =>
        {
            var response = await send();
            if (attempt == 2)
                await peer!.DisposeAsync();
            if (attempt is 2 or 3)
                throw new HttpRequestException("The save response was lost.");
            return response;
        });
        await using var first = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.LazyWriter });
        var firstEdit = AddEntry(original, "custom/first.txt", "first"u8);
        await using (var reader = await CellBridgeDocumentSession.OpenAsync(host.PeerTransport, host.DocumentUrl))
        {
            Assert.True((await first.TryCommitAsync(first.GetSnapshot().Revision, firstEdit)).Succeeded);
        }

        var secondEdit = AddEntry(firstEdit, "custom/second.txt", "second"u8);
        var revision = first.GetSnapshot().Revision;
        await using (peer = await CellBridgeDocumentSession.OpenAsync(host.PeerTransport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.EagerWriter }))
        {
            await Assert.ThrowsAsync<IOException>(() => first.TryCommitAsync(revision, secondEdit));
            Assert.Single((await host.ReadControlAsync(document.ResourceId)).Coordination.SchemaOwners);
            Assert.True((await first.TryCommitAsync(revision, secondEdit)).Succeeded);
        }

        var finalEdit = AddEntry(secondEdit, "custom/final.txt", "final"u8);
        Assert.True((await first.TryCommitAsync(first.GetSnapshot().Revision, finalEdit)).Succeeded);
        Assert.Equal(document.ContentVersion + 3, (await host.ReadControlAsync(document.ResourceId)).Head.ContentVersion);

        var uploads = capture.Cells.Where(cell => cell.Operation == RequestTypes.PutChanges).ToArray();
        var attributes = uploads.Select(upload => ReadAttributes(upload.Envelope)).ToArray();
        Assert.Equal(new[] { "false", "true", "true", "true", "false" },
            attributes.Select(upload => upload.GetValueOrDefault("CoauthVersioning")));
        Assert.All(attributes, upload =>
        {
            Assert.Equal(CellBridgeDocumentSession.ExcelSchemaLockId, upload["SchemaLockID"]);
            Assert.Equal(upload["SchemaLockID"], upload["BypassLockID"]);
            Assert.Equal("true", upload["Coalesce"]);
        });
        Assert.All(uploads, upload => Assert.Null(Assert.IsType<PutChangesSubRequestData>(Assert.Single(
            FsshttpbCellRequest.Deserialize(new BinaryReaderEx(upload.Payload)).SubRequests).Data).LockId));
        Assert.All(uploads[2..4], replay =>
        {
            Assert.Equal(uploads[1].Envelope, replay.Envelope);
            Assert.Equal(uploads[1].Payload, replay.Payload);
        });
        Assert.All(capture.Cells.Where(cell => cell.Operation == RequestTypes.QueryChanges), cell =>
        {
            var query = ReadAttributes(cell.Envelope);
            Assert.DoesNotContain("CoauthVersioning", query.Keys);
            Assert.DoesNotContain("Coalesce", query.Keys);
            Assert.DoesNotContain("BypassLockID", query.Keys);
        });

        static Dictionary<string, string> ReadAttributes(string envelope)
        {
            var file = Assert.Single(CellStorageRequestParser.Parse(envelope).Requests);
            return Assert.Single(file.SubRequests).SubRequestDataAttributes;
        }
    }

    [Fact]
    public async Task RejectedLazyWriterAdmissionSendsNoUpload()
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: true);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        var document = await host.CreateAsync(original);
        await host.SetPeerAccessAsync(document.ResourceId, DocumentAccess.Read);
        var transport = new InterceptSaveResponses(host.PeerTransport, (_, send) => send());
        await using var reader = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.LazyWriter });

        var changed = AddEntry(original, "custom/rejected.txt", "rejected"u8);
        var error = await Assert.ThrowsAsync<CellBridgeProtocolException>(() =>
            reader.TryCommitAsync(reader.GetSnapshot().Revision, changed));
        Assert.Equal("FileUnauthorizedAccess", error.ErrorCode);
        Assert.Empty(transport.Payloads);
        Assert.Equal(document.ContentVersion, (await host.ReadControlAsync(document.ResourceId)).Head.ContentVersion);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task InvalidSaveResponseReplaysTheProposalAndNextSaveUsesAppliedIndex(bool overHttp)
    {
        await using var host = await ScenarioHost.StartAsync(overHttp);
        var unchanged = new byte[2 * 1024 * 1024];
        new Random(37).NextBytes(unchanged);
        var original = AddEntry(OfficeDocumentTemplates.CreateExcelWorkbook(), "custom/unchanged.bin", unchanged);
        var firstEdit = AddEntry(original, "custom/first.txt", "first"u8);
        var sheet = Assert.Single(ExcelWorkbook.ListSheets(firstEdit)).SheetId;
        var secondEdit = Assert.IsType<byte[]>(ExcelWorkbook.MergeCells(firstEdit, firstEdit, sheet,
            [new("A1", ExcelCellValue.String(new string('x', 2000)))]).Package);
        var originalOffset = firstEdit.AsSpan().IndexOf(unchanged.AsSpan(0, 32));
        var shiftedOffset = secondEdit.AsSpan().IndexOf(unchanged.AsSpan(0, 32));
        Assert.True(originalOffset >= 0 && shiftedOffset > originalOffset);
        var document = await host.CreateAsync(original);
        var transport = new InvalidateFirstSaveResponse(host.Transport);
        await using var session = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl,
            new CellBridgeDocumentSessionOptions { Mode = CellBridgeDocumentSessionMode.EagerWriter });

        Assert.True((await session.TryCommitAsync(session.GetSnapshot().Revision, firstEdit)).Succeeded);
        Assert.Equal(firstEdit, session.GetSnapshot().Package);
        Assert.Equal(2, transport.Saves.Count);
        Assert.Equal(transport.Saves[0].Bytes, transport.Saves[1].Bytes);
        Assert.Equal(transport.Saves[0].AppliedIndex, transport.Saves[1].AppliedIndex);
        var afterRetry = await host.ReadControlAsync(document.ResourceId);
        Assert.Equal(document.ContentVersion + 1, afterRetry.Head.ContentVersion);
        Assert.Equal(document.Counters.SaveReceipts + 1, afterRetry.Head.Counters.SaveReceipts);

        Assert.True((await session.TryCommitAsync(session.GetSnapshot().Revision, secondEdit)).Succeeded);
        Assert.Equal(secondEdit, session.GetSnapshot().Package);
        Assert.Equal(3, transport.Saves.Count);
        var next = transport.Saves[2];
        Assert.Equal(transport.Saves[1].AppliedIndex, next.Proposal.ExpectedStorageIndex);
        Assert.NotEqual(next.Proposal.StorageIndex, next.AppliedIndex);
        Assert.True(next.Bytes.Length < FsshttpdChunker.DefaultChunkSize,
            "The save should omit both shifted, unchanged 1 MiB chunks.");
        var latest = await host.ReadControlAsync(document.ResourceId);
        Assert.Equal(document.ContentVersion + 2, latest.Head.ContentVersion);

        transport.FileQueryPayloadSizes.Clear();
        Assert.Equal(secondEdit, (await session.SyncAsync()).Package);
        Assert.True(Assert.Single(transport.FileQueryPayloadSizes) < FsshttpdChunker.DefaultChunkSize,
            "Sync should use knowledge of both saved and retained data elements.");

        await using var reopened = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl,
            new CellBridgeDocumentSessionOptions { QueryPageBytes = 256 * 1024 });
        Assert.Equal(secondEdit, reopened.GetSnapshot().Package);
    }

    [Theory]
    [InlineData(false, 3, null)]
    [InlineData(true, 3, "A partial query cannot advance its data element knowledge.")]
    [InlineData(false, 2, "Query exceeded the configured page limit.")]
    public async Task QueryPagesEchoOpaqueKnowledgeWithinThePageLimit(bool repeatKnowledge, int maxPages, string? error)
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: false);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        await host.CreateAsync(original);
        const ulong pageBytes = 64 * 1024;
        var serialGuid = Guid.NewGuid();
        var firstKnowledge = BinaryKnowledgeBuilder.FromRanges([(serialGuid, 1, 3)], ExGuid.Null, 0,
            versionToken: [1, 2]);
        var secondKnowledge = repeatKnowledge ? firstKnowledge :
            BinaryKnowledgeBuilder.FromRanges([(serialGuid, 1, 3)], ExGuid.Null, 0, versionToken: [1, 3]);
        int filePages = 0;
        var transport = new InterceptRequests(host.Transport, async (request, send) =>
        {
            var execution = await send();
            if (ReadFileOperation(request) is not QueryChangesSubRequestData query)
                return execution;

            Assert.Equal(pageBytes, query.MaxDataElements);
            int page = ++filePages;
            if (page == 1)
            {
                Assert.Null(query.Knowledge);
            }
            else
            {
                var knowledge = Assert.IsType<ClientKnowledge>(query.Knowledge);
                Assert.True(knowledge.RequiresFullResponse);
                var wire = new BinaryWriterEx();
                knowledge.Serialize(wire);
                Assert.Equal(page == 2 ? firstKnowledge : secondKnowledge, wire.ToArray());
            }

            var outer = Assert.Single(Assert.Single(execution.Response.Responses).SubResponses);
            var binary = outer.BinaryResponse ?? FsshttpbResponse.FromBytes(Assert.IsType<byte[]>(outer.SubResponseDataBase64));
            var data = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(binary.SubResponses).Data);
            var elements = binary.DataElementPackage!.DataElements;
            var index = Assert.Single(elements, element => element.DataElementExtendedGuid.Equals(data.StorageIndexExtendedGuid));
            if (page < 3)
            {
                data.PartialResult = true;
                data.StorageIndexExtendedGuid = ExGuid.Null;
                data.KnowledgeBytes = page == 1 ? firstKnowledge : secondKnowledge;
                elements.Clear();
                if (page == 1)
                    elements.Add(index);
            }
            else
            {
                elements.Remove(index);
            }
            outer.SubResponseDataBase64 = binary.ToByteArray();
            return execution with { Response = CellStorageResponseParser.Parse(execution.Response.ToSoapEnvelope(), request) };
        });
        var options = new CellBridgeDocumentSessionOptions
        {
            EnableRealTime = false,
            QueryPageBytes = pageBytes,
            MaxQueryPages = maxPages,
        };

        if (error is null)
        {
            await using var session = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, options);
            Assert.Equal(original, session.GetSnapshot().Package);
            Assert.Equal(3, filePages);
        }
        else
        {
            var failure = await Assert.ThrowsAsync<InvalidDataException>(() =>
                CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, options));
            Assert.Equal(error, failure.Message);
            Assert.Equal(2, filePages);
        }
    }

    [Fact]
    public async Task SaveRefreshesTheFileWhenIncrementalQueryReturnsAnEmptyStorageIndex()
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: true);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        await host.CreateAsync(original);
        var fileQueries = new List<bool>();
        int uploads = 0;
        bool injected = false;
        var transport = new InterceptRequests(host.Transport, async (request, send) =>
        {
            var execution = await send();
            var operation = ReadFileOperation(request);
            if (operation is PutChangesSubRequestData)
                uploads++;
            if (operation is not QueryChangesSubRequestData query)
                return execution;

            fileQueries.Add(query.Knowledge is not null);
            if (query.Knowledge is null || injected)
                return execution;

            injected = true;
            var outer = Assert.Single(Assert.Single(execution.Response.Responses).SubResponses);
            var binary = Assert.IsType<FsshttpbResponse>(outer.BinaryResponse);
            var data = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(binary.SubResponses).Data);
            var emptyIndex = new ExGuid(1, Guid.NewGuid());
            data.StorageIndexExtendedGuid = emptyIndex;
            data.PartialResult = false;
            binary.DataElementPackage = new DataElementPackage
            {
                DataElements = { new(DataElementType.StorageIndexDataElementData, emptyIndex, SerialNumber.Null) },
            };
            outer.SubResponseDataBase64 = binary.ToByteArray();
            return execution with { Response = CellStorageResponseParser.Parse(execution.Response.ToSoapEnvelope(), request) };
        });

        await using (var session = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.EagerWriter, EnableRealTime = false }))
        {
            var workbook = new ExcelWorkbookSession(session);
            var sheet = Assert.Single(workbook.ListSheets()).SheetId;
            var result = await workbook.SetCellsAsync(sheet, [new("B2", ExcelCellValue.Number(42))],
                session.GetSnapshot().Revision);
            Assert.Equal(ExcelWriteStatus.Success, result.Status);
        }

        Assert.True(injected);
        Assert.Equal(new[] { false, true, false }, fileQueries);
        Assert.Equal(1, uploads);
        await using var reopened = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl,
            new() { EnableRealTime = false });
        var reopenedWorkbook = new ExcelWorkbookSession(reopened);
        Assert.Equal("42", Assert.Single(reopenedWorkbook.ReadRange(Assert.Single(reopenedWorkbook.ListSheets()).SheetId, "B2")).Value.RawValue);
    }

    [Theory]
    [InlineData("missing index response")]
    [InlineData("missing index element")]
    [InlineData("shared serial assignment")]
    [InlineData("duplicate index element")]
    [InlineData("cached receipt")]
    [InlineData("complete receipt")]
    public async Task AcknowledgedSaveUsesAFullFileQueryWhenTheReceiptIsInsufficient(string receipt)
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: true);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        var firstEdit = AddEntry(original, "custom/first.txt", "first"u8);
        var secondEdit = AddEntry(firstEdit, "custom/second.txt", "second"u8);
        var document = await host.CreateAsync(original);
        var fileQueries = new List<QueryChangesSubRequestData>();
        int uploads = 0;
        var transport = new InterceptRequests(host.Transport, async (request, send) =>
        {
            var execution = await send();
            var operation = ReadFileOperation(request);
            if (operation is QueryChangesSubRequestData query)
            {
                fileQueries.Add(query);
                if (receipt == "cached receipt" && uploads == 1)
                    Assert.Single(Assert.Single(execution.Response.Responses).SubResponses)
                        .SubResponseDataAttributes["ContainsHotboxData"] = "False";
            }
            if (operation is not PutChangesSubRequestData || ++uploads != 1)
                return execution;

            var outer = Assert.Single(Assert.Single(execution.Response.Responses).SubResponses);
            var binary = Assert.IsType<FsshttpbResponse>(outer.BinaryResponse);
            var put = Assert.IsType<PutChangesSubResponseData>(Assert.Single(binary.SubResponses).Data);
            switch (receipt)
            {
                case "missing index response":
                    put.PutChangesResponse = null;
                    put.SerialNumberReassignAllBytes = null;
                    binary.DataElementPackage = null;
                    break;
                case "missing index element":
                    binary.DataElementPackage = null;
                    break;
                case "shared serial assignment":
                    var serial = new BinaryWriterEx();
                    new SerialNumber(Guid.NewGuid(), 7).Serialize(serial);
                    var assignments = new BinaryWriterEx();
                    new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.PutChangesResponseSerialNumberReassignAll,
                        serial.Length).Serialize(assignments);
                    assignments.WriteBytes(serial.ToArray());
                    put.SerialNumberReassignAllBytes = assignments.ToArray();
                    break;
                case "duplicate index element":
                    var elements = binary.DataElementPackage!.DataElements;
                    elements.Add(Assert.Single(elements, element =>
                        element.DataElementExtendedGuid.Equals(put.PutChangesResponse!.AppliedStorageIndexID)));
                    break;
                case "cached receipt":
                    outer.SubResponseDataAttributes["ContainsHotboxData"] = "True";
                    break;
                case "complete receipt":
                    outer.SubResponseDataAttributes["ContainsHotboxData"] = "False";
                    break;
            }
            outer.SubResponseDataBase64 = binary.ToByteArray();
            return execution with { Response = CellStorageResponseParser.Parse(execution.Response.ToSoapEnvelope(), request) };
        });
        await using var session = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.EagerWriter, EnableRealTime = false });
        fileQueries.Clear();
        var initial = session.GetSnapshot();

        var result = await session.TryCommitAsync(initial.Revision, firstEdit);

        Assert.True(result.Succeeded);
        Assert.NotEqual(initial.Revision, result.Revision);
        Assert.Equal(result.Revision, session.GetSnapshot().Revision);
        Assert.Equal(firstEdit, session.GetSnapshot().Package);
        Assert.Equal(1, uploads);
        if (receipt == "complete receipt")
            Assert.Empty(fileQueries);
        else
            Assert.Null(Assert.Single(fileQueries).Knowledge);

        Assert.True((await session.TryCommitAsync(result.Revision, secondEdit)).Succeeded);
        Assert.Equal(secondEdit, session.GetSnapshot().Package);
        Assert.Equal(2, uploads);
        Assert.Equal(document.ContentVersion + 2, (await host.ReadControlAsync(document.ResourceId)).Head.ContentVersion);
    }

    [Theory]
    [InlineData(0, null, 2, null)]
    [InlineData(1, null, 2, "Page 1 may contain cached changes")]
    [InlineData(2, null, 2, "Page 2 may contain cached changes")]
    [InlineData(2, null, 2, "Page 2 omitted ContainsHotboxData", true)]
    [InlineData(0, "-2147467259", 2, "CoalesceHResult -2147467259")]
    [InlineData(0, null, 1, "configured page limit")]
    public async Task CachedSaveRequiresPersistedVerificationOnEveryPage(int cachedPage, string? hresult, int maxPages,
        string? failure, bool omitFlag = false)
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: true);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        var changed = AddEntry(original, "custom/changed.txt", "first"u8);
        await host.CreateAsync(original);
        int uploads = 0;
        int verificationPages = 0;
        var transport = new InterceptRequests(host.Transport, async (request, send) =>
        {
            var execution = await send();
            var operation = ReadFileOperation(request);
            var outer = Assert.Single(Assert.Single(execution.Response.Responses).SubResponses);
            if (operation is PutChangesSubRequestData)
            {
                uploads++;
                outer.SubResponseDataAttributes["ContainsHotboxData"] = "True";
            }
            else if (operation is QueryChangesSubRequestData query && uploads != 0)
            {
                var binary = Assert.IsType<FsshttpbResponse>(outer.BinaryResponse);
                var data = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(binary.SubResponses).Data);
                int page = ++verificationPages;
                if (page == 1)
                {
                    Assert.Null(query.Knowledge);
                    data.PartialResult = true;
                    data.StorageIndexExtendedGuid = ExGuid.Null;
                    data.KnowledgeBytes = BinaryKnowledgeBuilder.FromRanges([(Guid.NewGuid(), 1, 1)], ExGuid.Null, 0);
                    binary.DataElementPackage = null;
                }
                else
                {
                    Assert.NotNull(query.Knowledge);
                    if (hresult is not null)
                        outer.SubResponseDataAttributes["CoalesceHResult"] = hresult;
                }
                outer.SubResponseDataBase64 = binary.ToByteArray();
                if (!omitFlag || page != cachedPage)
                    outer.SubResponseDataAttributes["ContainsHotboxData"] = page == cachedPage ? "true" : "false";
            }
            return execution with { Response = CellStorageResponseParser.Parse(execution.Response.ToSoapEnvelope(), request) };
        });
        await using var session = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.EagerWriter, EnableRealTime = false, MaxQueryPages = maxPages });
        var initial = session.GetSnapshot();

        var result = await session.TryCommitAsync(initial.Revision, changed);

        Assert.Equal(1, uploads);
        Assert.Equal(cachedPage == 1 ? 1 : maxPages, verificationPages);
        if (failure is null)
        {
            Assert.Equal(CellBridgeCommitStatus.Committed, result.Status);
            Assert.Equal(changed, session.GetSnapshot().Package);
        }
        else
        {
            Assert.Equal(CellBridgeCommitStatus.AcknowledgedButUnverified, result.Status);
            Assert.Contains("acknowledged the upload without confirming persistence", result.Detail);
            Assert.Contains("Full readback could not verify the save", result.Detail);
            Assert.Contains(failure, result.Detail);
            Assert.Contains("No proposal is pending. Sync and inspect", result.Detail);
            Assert.Equal(initial.Revision, result.Revision);
            Assert.Equal(original, session.GetSnapshot().Package);
            await Assert.ThrowsAsync<InvalidOperationException>(() => session.TryCommitAsync(initial.Revision, changed));
            Assert.Equal(1, uploads);
        }
    }

    [Theory]
    [InlineData("-2147467259", null, "CoalesceHResult -2147467259")]
    [InlineData("-2147467259", "invalid base64!", "CoalesceHResult -2147467259")]
    [InlineData("-2147467259", "AAA=", "CoalesceHResult -2147467259")]
    [InlineData("-2147467259", "AAA=", "CoalesceHResult -2147467259", "CellRequestFail")]
    [InlineData("private malformed value", "invalid base64!", "a malformed CoalesceHResult")]
    public async Task FailedUploadCoalescingIsReportedEvenWithAnUnreadableHttpReceipt(string hresult, string? payload,
        string expectedDetail, string? errorCode = null)
    {
        const string message = "The underlying store rejected the upload.";
        var capture = new CaptureHttpCellRequests(data =>
        {
            if (errorCode is not null)
                data.Parent!.SetAttributeValue("ErrorCode", errorCode);
            data.SetAttributeValue("CoalesceHResult", hresult);
            data.SetAttributeValue("CoalesceErrorMessage", message);
            data.Value = payload ?? string.Empty;
        });
        await using var host = await ScenarioHost.StartAsync(overHttp: true, ownerHttpHandler: capture);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        var changed = AddEntry(original, "custom/changed.txt", "first"u8);
        await host.CreateAsync(original);
        await using var session = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.EagerWriter, EnableRealTime = false });
        var initial = session.GetSnapshot();
        capture.Cells.Clear();

        var result = await session.TryCommitAsync(initial.Revision, changed);

        Assert.Equal(CellBridgeCommitStatus.AcknowledgedButUnverified, result.Status);
        Assert.Contains(expectedDetail, result.Detail);
        Assert.DoesNotContain(message, result.Detail);
        Assert.DoesNotContain("private malformed value", result.Detail);
        Assert.Contains("No proposal is pending. Sync and inspect", result.Detail);
        Assert.Equal(initial.Revision, result.Revision);
        Assert.Equal(original, session.GetSnapshot().Package);
        await Assert.ThrowsAsync<InvalidOperationException>(() => session.TryCommitAsync(initial.Revision, changed));
        Assert.Equal(RequestTypes.PutChanges, Assert.Single(capture.Cells).Operation);
    }

    [Fact]
    public void FailedCoalescingDoesNotSuppressInvalidBinaryForARead()
    {
        var request = new CellStorageRequest
        {
            Requests = { new() { RequestToken = 1, SubRequests = { new() { SubRequestToken = 1, Type = SubRequestType.Cell } } } },
        };
        var response = new CellStorageResponse
        {
            Responses =
            {
                new()
                {
                    RequestToken = 1,
                    SubResponses =
                    {
                        new()
                        {
                            SubRequestToken = 1,
                            SubResponseDataAttributes = { ["CoalesceHResult"] = "-2147467259" },
                            SubResponseDataXml = "invalid base64!",
                        },
                    },
                },
            },
        };

        var error = Assert.Throws<InvalidDataException>(() => CellStorageResponseParser.Parse(response.ToSoapEnvelope(), request));
        Assert.Equal("Invalid Cell response base64.", error.Message);
    }

    [Theory]
    [InlineData("writer version only", OfficeWriteStatus.Success)]
    [InlineData("different text", OfficeWriteStatus.ContentMismatch)]
    [InlineData("different host OS", OfficeWriteStatus.ContentMismatch)]
    public async Task WordSaveVerifiesTheStoredPackageAfterAnAcknowledgedUpload(string change, OfficeWriteStatus expectedStatus)
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: true, documentPath: "/shared/client-scenario.docx");
        var original = OfficeDocumentTemplates.CreateWordDocument();
        var document = await host.CreateAsync(original);
        var proposed = EditWordParagraph(original, "Word save A");
        var stored = ChangeWordDocumentZipVersionMadeBy(change == "different text"
            ? EditWordParagraph(original, "Word save B")
            : proposed, change == "different host OS");
        Assert.False(proposed.AsSpan().SequenceEqual(stored));

        int uploads = 0;
        int verificationQueries = 0;
        var transport = new InterceptRequests(host.Transport, async (request, send) =>
        {
            var operation = ReadFileOperation(request);
            if (operation is PutChangesSubRequestData put)
            {
                uploads++;
                var upload = Assert.Single(Assert.Single(request.Requests).SubRequests);
                var submitted = Assert.IsType<byte[]>(upload.SubRequestDataBinary);
                var binary = FsshttpbCellRequest.Deserialize(new BinaryReaderEx(submitted));
                var expectedIndex = Assert.Single(binary.DataElementPackage!.DataElements,
                    element => element.DataElementExtendedGuid.Equals(put.ExpectedStorageIndex));
                var pages = new DocumentSessionGraph.QueryPages(null, long.MaxValue);
                pages.Stage([expectedIndex]);
                var graph = pages.Complete(put.ExpectedStorageIndex, ClientKnowledge.FromElements([expectedIndex]));
                var cell = IndexedDocumentGraph.Restore(document.Package.Root.Cell);
                // Send the server's version of the package through the real store in a single upload.
                var (rewritten, _) = graph.CreateSave(cell, stored, long.MaxValue);
                CellStorageExecution execution;
                try
                {
                    upload.SubRequestDataBinary = rewritten.ToByteArray();
                    execution = await send();
                }
                finally
                {
                    upload.SubRequestDataBinary = submitted;
                }

                var receipt = Assert.Single(Assert.Single(execution.Response.Responses).SubResponses);
                Assert.Equal("Success", receipt.ErrorCode);
                var response = Assert.IsType<FsshttpbResponse>(receipt.BinaryResponse);
                var acknowledgement = Assert.Single(response.SubResponses);
                Assert.False(acknowledgement.Status);
                Assert.NotNull(Assert.IsType<PutChangesSubResponseData>(acknowledgement.Data).PutChangesResponse);
                receipt.SubResponseDataAttributes["ContainsHotboxData"] = "True";
                return execution;
            }

            var result = await send();
            if (operation is QueryChangesSubRequestData query && uploads != 0)
            {
                verificationQueries++;
                Assert.Null(query.Knowledge);
                var receipt = Assert.Single(Assert.Single(result.Response.Responses).SubResponses);
                receipt.SubResponseDataAttributes["ContainsHotboxData"] = "False";
            }
            return result;
        });
        await using var session = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.LazyWriter, EnableRealTime = false });
        var initial = session.GetSnapshot();
        var word = new OfficeRevisionSession<WordDocument>(session, OfficePackageLimits.DefaultSessionBytes,
            WordDocument.OpenSnapshot, static (document, available) => document.TryCache(available));

        var result = await word.ApplyAsync(initial.Revision, (_, _) => new(new OfficePackageUpdate(proposed), []), default);

        Assert.Equal(1, uploads);
        Assert.Equal(1, verificationQueries);
        Assert.Equal(document.ContentVersion + 1, (await host.ReadControlAsync(document.ResourceId)).Head.ContentVersion);
        await using var reopened = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.Reader, EnableRealTime = false });
        var persisted = reopened.GetSnapshot();
        Assert.Equal(stored, persisted.Package);
        Assert.Equal(expectedStatus, result.Status);
        Assert.False(word.HasPendingCommit);
        if (expectedStatus == OfficeWriteStatus.ContentMismatch)
        {
            Assert.Contains(proposed.Length == stored.Length
                ? $"first differ at byte offset {proposed.AsSpan().CommonPrefixLength(stored)}."
                : $"returned {stored.Length} bytes for a {proposed.Length}-byte proposal.", result.Detail);
            Assert.Contains("Sync and inspect", result.Detail);
            Assert.Equal(initial.Revision, result.Revision);
            Assert.Equal(original, session.GetSnapshot().Package);
            await Assert.ThrowsAsync<InvalidOperationException>(() => session.TryCommitAsync(initial.Revision, proposed));
            Assert.Equal(1, uploads);
        }
        else
        {
            Assert.NotEqual(initial.Revision, result.Revision);
            Assert.Equal(persisted.Revision, result.Revision);
            Assert.Equal(persisted.Revision, session.GetSnapshot().Revision);
            Assert.Equal(stored, session.GetSnapshot().Package);
            Assert.Equal(stored, word.Read(model => model.ToArray()));
            Assert.Equal("Word save A", Assert.Single(new WordDocumentSession(reopened).ReadParagraphs()).Text);
        }
    }

    [Theory]
    [InlineData("file query failed")]
    [InlineData("file changed again")]
    [InlineData("coalesce failed")]
    public async Task AnUnverifiedAcknowledgementRequiresSyncAndDoesNotReplay(string failure)
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: true);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        var changed = AddEntry(original, "custom/changed.txt", "first"u8);
        var document = await host.CreateAsync(original);
        await host.SetPeerAccessAsync(document.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        var options = new CellBridgeDocumentSessionOptions
        {
            Mode = CellBridgeDocumentSessionMode.EagerWriter,
            EnableRealTime = false,
        };
        await using var peer = await CellBridgeDocumentSession.OpenAsync(host.PeerTransport, host.DocumentUrl, options);
        int fileQueries = 0;
        int uploads = 0;
        var transport = new InterceptRequests(host.Transport, async (request, send) =>
        {
            var operation = ReadFileOperation(request);
            if (operation is QueryChangesSubRequestData && uploads != 0 && ++fileQueries == 1 &&
                failure == "file query failed")
                throw new HttpRequestException("The file query was interrupted.");
            var execution = await send();
            if (operation is not PutChangesSubRequestData)
                return execution;

            uploads++;
            var outer = Assert.Single(Assert.Single(execution.Response.Responses).SubResponses);
            var binary = Assert.IsType<FsshttpbResponse>(outer.BinaryResponse);
            if (failure == "coalesce failed")
            {
                outer.SubResponseDataAttributes["CoalesceHResult"] = "-2147467259";
                outer.SubResponseDataAttributes["CoalesceErrorMessage"] = "The underlying store rejected the save.";
            }
            else
            {
                Assert.IsType<PutChangesSubResponseData>(Assert.Single(binary.SubResponses).Data).PutChangesResponse = null;
            }
            if (failure == "file changed again")
            {
                var accepted = await peer.SyncAsync();
                Assert.Equal(changed, accepted.Package);
                Assert.True((await peer.TryCommitAsync(accepted.Revision, original)).Succeeded);
            }
            return execution;
        });
        await using var session = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, options);
        var initial = session.GetSnapshot();

        var result = await session.TryCommitAsync(initial.Revision, changed);

        Assert.Equal(failure == "file changed again"
            ? CellBridgeCommitStatus.ContentMismatch
            : CellBridgeCommitStatus.AcknowledgedButUnverified, result.Status);
        Assert.Equal(initial.Revision, result.Revision);
        Assert.Equal(1, uploads);
        Assert.Equal(original, session.GetSnapshot().Package);
        if (failure == "coalesce failed")
        {
            Assert.Equal(0, fileQueries);
            Assert.Contains("CoalesceHResult -2147467259", result.Detail);
            Assert.DoesNotContain("The underlying store rejected the save.", result.Detail);
        }
        else
        {
            Assert.Equal(1, fileQueries);
            Assert.Contains("acknowledged the upload with an incomplete or inconsistent receipt", result.Detail);
            Assert.Contains("Full readback could not verify the save", result.Detail);
            Assert.Contains(failure == "file query failed" ? "The HTTP request failed."
                : $"returned {original.Length} bytes for a {changed.Length}-byte proposal.", result.Detail);
            Assert.DoesNotContain("The file query was interrupted.", result.Detail);
        }

        Assert.Contains("No proposal is pending. Sync and inspect", result.Detail);
        Assert.Contains("before resubmitting to avoid duplicate edits", result.Detail);
        await Assert.ThrowsAsync<InvalidOperationException>(() => session.TryCommitAsync(initial.Revision, changed));
        var synced = await session.SyncAsync();
        Assert.NotEqual(initial.Revision, synced.Revision);
        Assert.Equal(failure == "file changed again" ? original : changed, synced.Package);
        Assert.Equal(CellBridgeCommitStatus.Conflict, (await session.TryCommitAsync(initial.Revision, changed)).Status);
        Assert.Equal(1, uploads);
    }

    [Theory]
    [InlineData(false, 1, "lost")]
    [InlineData(true, 2, "lost")]
    [InlineData(true, 1, "duplicate reply")]
    [InlineData(true, 1, "overflow")]
    [InlineData(true, 1, "SOAP fault")]
    public async Task SupersededSaveWithAnAmbiguousResponseDoesNotRebase(bool overHttp, int lostReplies,
        string failure)
    {
        await using var host = await ScenarioHost.StartAsync(overHttp);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        var document = await host.CreateAsync(original);
        await host.SetPeerAccessAsync(document.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        var options = new CellBridgeDocumentSessionOptions { Mode = CellBridgeDocumentSessionMode.EagerWriter };
        await using var peer = await CellBridgeDocumentSession.OpenAsync(host.PeerTransport, host.DocumentUrl, options);
        var transport = new InterceptSaveResponses(host.Transport, async (attempt, send) =>
        {
            var response = await send();
            if (attempt > lostReplies)
                return response;
            if (attempt == lostReplies)
            {
                var accepted = await peer.SyncAsync();
                Assert.NotEqual(original, accepted.Package);
                Assert.True((await peer.TryCommitAsync(accepted.Revision, original)).Succeeded);
            }
            if (failure == "duplicate reply")
            {
                var subresponses = Assert.Single(response.Response.Responses).SubResponses;
                subresponses.Add(Assert.Single(subresponses));
                return response;
            }
            if (failure == "overflow")
                throw new OverflowException("The save response had an invalid payload size.");
            if (failure == "SOAP fault")
            {
                response.Response.Fault = new("Server", "The server could not return the save response.", "<Fault />");
                return response;
            }
            throw new HttpRequestException("The save response was lost.");
        });
        await using var session = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, options);
        var workbook = new ExcelWorkbookSession(session);
        var sheet = Assert.Single(workbook.ListSheets()).SheetId;
        var originalRead = workbook.ReadRangeAtRevision(sheet, "A1");
        Task<ExcelWriteResult> EditAsync() =>
            workbook.SetCellsAsync(sheet, [new("A1", ExcelCellValue.Number(42))], originalRead.Revision);

        ExcelWriteResult result;
        if (lostReplies == 2)
        {
            Assert.Equal(ExcelWriteStatus.OutcomeUnknown, (await EditAsync()).Status);
            Assert.True(workbook.HasPendingCommit);
            result = await workbook.RetryPendingCommitAsync();
        }
        else
        {
            result = await EditAsync();
        }
        Assert.Equal(ExcelWriteStatus.OutcomeUnknown, result.Status);
        Assert.False(workbook.HasPendingCommit);
        Assert.Equal(lostReplies + 1, transport.Payloads.Count);
        Assert.All(transport.Payloads, payload => Assert.Equal(transport.Payloads[0], payload));
        Assert.Equal(document.ContentVersion + 2, (await host.ReadControlAsync(document.ResourceId)).Head.ContentVersion);

        Assert.Equal(peer.GetSnapshot().Revision, await workbook.SyncAsync());
        Assert.Equal(original, session.GetSnapshot().Package);
        Assert.Equal(Assert.Single(originalRead.Cells).Value, Assert.Single(workbook.ReadRange(sheet, "A1")).Value);
    }

    [Fact]
    public async Task FirstHttp413ClearsRejectedProposal()
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: true, maxRequestBytes: 128 * 1024);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        var document = await host.CreateAsync(original);
        await using var session = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.EagerWriter });
        var initial = session.GetSnapshot();
        var oversized = AddEntry(original, "custom/large.bin", new byte[256 * 1024]);
        var error = await Assert.ThrowsAsync<HttpRequestException>(() => session.TryCommitAsync(initial.Revision, oversized));
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, error.StatusCode);
        Assert.Equal(document.ContentVersion, (await host.ReadControlAsync(document.ResourceId)).Head.ContentVersion);
        Assert.Equal(initial.Revision, (await session.SyncAsync()).Revision);
        var smaller = AddEntry(original, "custom/small.txt", "small"u8);
        Assert.True((await session.TryCommitAsync(initial.Revision, smaller)).Succeeded);
    }

    [Fact]
    public async Task Http413AfterAnAmbiguousResponsePreservesThePendingProposal()
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: false);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        var changed = AddEntry(original, "custom/saved.txt", "saved"u8);
        var document = await host.CreateAsync(original);
        var transport = new InterceptSaveResponses(host.Transport, async (attempt, send) =>
        {
            if (attempt == 2)
                throw new HttpRequestException("Request rejected before execution.", null, HttpStatusCode.RequestEntityTooLarge);
            var response = await send();
            if (attempt == 1)
                throw new HttpRequestException("The response timed out.", null, HttpStatusCode.RequestTimeout);
            return response;
        });
        await using var session = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.EagerWriter });
        var revision = session.GetSnapshot().Revision;
        var error = await Assert.ThrowsAsync<IOException>(() => session.TryCommitAsync(revision, changed));
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, Assert.IsType<HttpRequestException>(error.InnerException).StatusCode);
        Assert.Contains("The original upload may have been applied. The Office service returned HTTP 413.", error.Message);
        Assert.Contains("Retry on this session with the original revision and package.", error.Message);
        Assert.Contains("Submitting a new edit could duplicate the change.", error.Message);
        Assert.DoesNotContain("Request rejected before execution.", error.Message);
        await Assert.ThrowsAsync<InvalidOperationException>(() => session.SyncAsync());
        Assert.True((await session.TryCommitAsync(revision, changed)).Succeeded);
        Assert.Equal(3, transport.Payloads.Count);
        Assert.All(transport.Payloads, payload => Assert.Equal(transport.Payloads[0], payload));
        Assert.Equal(document.ContentVersion + 1, (await host.ReadControlAsync(document.ResourceId)).Head.ContentVersion);
    }

    [Fact]
    public async Task WriterRejoinsAfterTheServerRejectsItsReleasedSession()
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: false);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        var document = await host.CreateAsync(original);
        await using var session = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.EagerWriter });
        var released = await host.Transport.ExecuteAsync(new()
        {
            Requests =
            {
                new()
                {
                    RequestToken = 1,
                    Url = host.DocumentUrl.AbsoluteUri,
                    ResourceId = document.ResourceId.ToString("D"),
                    UseResourceId = true,
                    SubRequests =
                    [
                        new()
                        {
                            SubRequestToken = 1,
                            Type = SubRequestType.Coauth,
                            SubRequestDataAttributes =
                            {
                                ["CoauthRequestType"] = "ExitCoauthoring",
                                ["ClientID"] = session.ClientId.ToString("B"),
                                ["SchemaLockID"] = CellBridgeDocumentSession.ExcelSchemaLockId,
                            },
                        },
                    ],
                },
            },
        });
        Assert.Equal("Success", Assert.Single(Assert.Single(released.Response.Responses).SubResponses).ErrorCode);
        var revision = session.GetSnapshot().Revision;
        var changed = AddEntry(original, "custom/saved.txt", "saved"u8);
        var error = await Assert.ThrowsAsync<CellBridgeProtocolException>(() => session.TryCommitAsync(revision, changed));
        Assert.Equal("InvalidCoauthSession", error.ErrorCode);
        Assert.True((await session.TryCommitAsync(revision, changed)).Succeeded);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task RealTimeDiscoveryTimeoutAllowsOpenUnlessCallerCancelled(bool cancel)
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: false);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        var document = await host.CreateAsync(original);
        using var cancellation = new CancellationTokenSource();
        var transport = new RememberRealTimeConnection(host.Transport, () =>
        {
            if (cancel)
            {
                cancellation.Cancel();
                cancellation.Token.ThrowIfCancellationRequested();
            }
            throw new TimeoutException("RTC discovery timed out.");
        });

        if (cancel)
        {
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => CellBridgeDocumentSession.OpenAsync(
                transport, host.DocumentUrl, cancellationToken: cancellation.Token));
            Assert.Empty((await host.ReadControlAsync(document.ResourceId)).Editors);
        }
        else
        {
            await using var reader = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl);
            Assert.Equal(original, reader.GetSnapshot().Package);
            Assert.Null(transport.Target);
            Assert.Single((await host.ReadControlAsync(document.ResourceId)).Editors);
        }
    }

    [Fact]
    public async Task JoinSoapFaultReleasesAnAcceptedWriterRegistration()
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: true);
        var document = await host.CreateAsync(OfficeDocumentTemplates.CreateExcelWorkbook());
        var transport = new FaultAfterWriterJoin(host.Transport);

        var error = await Assert.ThrowsAsync<CellBridgeProtocolException>(() => CellBridgeDocumentSession.OpenAsync(
            transport, host.DocumentUrl, new() { Mode = CellBridgeDocumentSessionMode.EagerWriter }));

        Assert.Equal("Server", error.ErrorCode);
        var state = await host.ReadControlAsync(document.ResourceId);
        Assert.Empty(state.Editors);
        Assert.Empty(state.Coordination.SchemaOwners);
    }

    [Fact]
    public async Task DuplicateRealTimePropertyAllowsDocumentSyncWithoutRealTime()
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: true, enableRealTime: true);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        await host.CreateAsync(original);
        var transport = new RememberRealTimeConnection(host.Transport, rewriteProperties: _ => """
            <PropertyValues>
              <PropertyValue id="RealtimeTypingEndpointUrl" value="https://example.test/rtc"/>
              <PropertyValue id="DocumentAccessToken" value="first"/>
              <PropertyValue id="DocumentAccessToken" value="second"/>
            </PropertyValues>
            """);

        await using var reader = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl);

        Assert.Equal(original, reader.GetSnapshot().Package);
        Assert.Null(transport.Target);
    }

    [Fact]
    public async Task ReaderConnectsToRtcWithItsEditorClientIdAndCanUpdateTheTicket()
    {
        await using var host = await ScenarioHost.StartAsync(overHttp: true, enableRealTime: true);
        var document = await host.CreateAsync(OfficeDocumentTemplates.CreateExcelWorkbook());
        var transport = new RememberRealTimeConnection(host.Transport);
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        await using var reader = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl,
            cancellationToken: timeout.Token);

        var target = Assert.IsType<RealTimeConnectionTarget>(transport.Target);
        var channel = Assert.IsAssignableFrom<ICellBridgeRealTimeChannel>(transport.Channel);
        var control = await host.ReadControlAsync(document.ResourceId);
        var editor = Assert.Single(control.Editors);
        Assert.Equal(editor.ClientId, Guid.Parse(target.ClientId));
        await channel.UpdateClientInfoAsync(target, timeout.Token);
    }

    private static byte[] AddEntry(byte[] package, string name, ReadOnlySpan<byte> content)
    {
        using var stream = new MemoryStream();
        stream.Write(package);
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        using (var entry = zip.CreateEntry(name, CompressionLevel.NoCompression).Open())
            entry.Write(content);
        return stream.ToArray();
    }

    private static byte[] EditWordParagraph(byte[] package, string text)
    {
        var document = WordDocument.Open(package);
        document.ApplyEdits([new WordReplaceParagraph(Assert.Single(document.ReadParagraphs()).Reference, text)]);
        return document.ToArray();
    }

    private static byte[] ChangeWordDocumentZipVersionMadeBy(byte[] package, bool changeHost)
    {
        // The small fixture has an ordinary ZIP end record and no archive comment.
        const int endRecordLength = 22;
        const int centralHeaderLength = 46;
        var endRecord = package.AsSpan(package.Length - endRecordLength);
        Assert.Equal(0x06054b50u, BinaryPrimitives.ReadUInt32LittleEndian(endRecord));
        int directoryOffset = BinaryPrimitives.ReadInt32LittleEndian(endRecord[16..]);
        var header = package.AsSpan(directoryOffset);
        int entryCount = BinaryPrimitives.ReadUInt16LittleEndian(endRecord[10..]);
        for (int i = 0; i < entryCount; i++)
        {
            Assert.Equal(0x02014b50u, BinaryPrimitives.ReadUInt32LittleEndian(header));
            int nameLength = BinaryPrimitives.ReadUInt16LittleEndian(header[28..]);
            if (header.Slice(centralHeaderLength, nameLength).SequenceEqual("word/document.xml"u8))
            {
                Assert.Equal(20, header[4]);
                byte[] rewritten = package.ToArray();
                rewritten[directoryOffset + 4] = 45;
                if (changeHost) rewritten[directoryOffset + 5] ^= 1;
                return rewritten;
            }
            int extraLength = BinaryPrimitives.ReadUInt16LittleEndian(header[30..]);
            int commentLength = BinaryPrimitives.ReadUInt16LittleEndian(header[32..]);
            int entryLength = centralHeaderLength + nameLength + extraLength + commentLength;
            directoryOffset += entryLength;
            header = header[entryLength..];
        }
        throw new InvalidDataException("The ZIP fixture is missing the word/document.xml central directory header.");
    }

    private static ISubRequestData? ReadFileOperation(CellStorageRequest request)
    {
        var sub = Assert.Single(request.Requests).SubRequests.SingleOrDefault(sub => sub.Type == SubRequestType.Cell);
        if (sub is null || Guid.Parse(sub.SubRequestDataAttributes["PartitionID"]) != Guid.Empty)
            return null;
        var binary = FsshttpbCellRequest.Deserialize(new BinaryReaderEx(Assert.IsType<byte[]>(sub.SubRequestDataBinary)));
        return Assert.Single(binary.SubRequests).Data;
    }

    private sealed class InterceptRequests(ICellBridgeClientTransport inner,
        Func<CellStorageRequest, Func<Task<CellStorageExecution>>, Task<CellStorageExecution>> intercept) : ICellBridgeClientTransport
    {
        public Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request, CancellationToken cancellationToken = default) =>
            intercept(request, () => inner.ExecuteAsync(request, cancellationToken));

        public Task<ICellBridgeRealTimeChannel?> TryConnectRealTimeAsync(RealTimeConnectionTarget target,
            CancellationToken cancellationToken = default) => inner.TryConnectRealTimeAsync(target, cancellationToken);
    }

    private sealed class InvalidateFirstSaveResponse(ICellBridgeClientTransport inner) : ICellBridgeClientTransport
    {
        public List<SaveExchange> Saves { get; } = [];
        public List<long> FileQueryPayloadSizes { get; } = [];

        public async Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request, CancellationToken cancellationToken = default)
        {
            var result = await inner.ExecuteAsync(request, cancellationToken);
            foreach (var file in request.Requests)
            foreach (var sub in file.SubRequests.Where(item => item.Type == SubRequestType.Cell))
            {
                var bytes = sub.SubRequestDataBinary
                    ?? Convert.FromBase64String(Assert.IsType<string>(sub.SubRequestDataXml));
                var binary = FsshttpbCellRequest.Deserialize(new BinaryReaderEx(bytes));
                var response = result.Response.Responses.Single(item => item.RequestToken == file.RequestToken);
                var subResponse = response.SubResponses.Single(item => item.SubRequestToken == sub.SubRequestToken);
                var decoded = subResponse.BinaryResponse ?? FsshttpbResponse.FromBytes(subResponse.SubResponseDataBase64!);
                var put = binary.SubRequests.Select(item => item.Data).OfType<PutChangesSubRequestData>().SingleOrDefault();
                if (put is null)
                {
                    if (Guid.Parse(sub.SubRequestDataAttributes["PartitionID"]) == Guid.Empty)
                        FileQueryPayloadSizes.Add(decoded.DataElementPackage?.DataElements.Sum(element =>
                            (long)element.GetSerializedLength()) ?? 0);
                    continue;
                }

                Assert.True(file.UseResourceId);
                Assert.True(Guid.TryParse(file.ResourceId, out _));
                Assert.True(Guid.TryParse(sub.SubRequestDataAttributes["ClientID"], out _));
                Assert.Equal(Guid.Parse("29358EC1-E813-4793-8E70-ED0344E7B73C"),
                    Guid.Parse(sub.SubRequestDataAttributes["SchemaLockID"]));
                Assert.False(put.ExpectedStorageIndex.IsNull);
                Assert.Contains(binary.DataElementPackage!.DataElements, element =>
                    element.DataElementType == DataElementType.StorageIndexDataElementData &&
                    element.DataElementExtendedGuid.Equals(put.ExpectedStorageIndex));

                var putResponse = Assert.IsType<PutChangesSubResponseData>(Assert.Single(decoded.SubResponses).Data);
                var appliedIndex = putResponse.PutChangesResponse!.AppliedStorageIndexID;
                Assert.False(appliedIndex.IsNull);
                Assert.NotEmpty(putResponse.SerialNumberReassignAllBytes!);
                Saves.Add(new(bytes, put, appliedIndex));
                if (Saves.Count == 1)
                    subResponse.SubResponseStreamInvalid = true;
            }
            return result;
        }

        public Task<ICellBridgeRealTimeChannel?> TryConnectRealTimeAsync(RealTimeConnectionTarget target,
            CancellationToken cancellationToken = default) => inner.TryConnectRealTimeAsync(target, cancellationToken);
    }

    private sealed record SaveExchange(byte[] Bytes, PutChangesSubRequestData Proposal, ExGuid AppliedIndex);

    private sealed class CaptureHttpCellRequests(Action<XElement>? rewriteUploadReceipt = null)
        : DelegatingHandler(new HttpClientHandler())
    {
        public List<(RequestTypes Operation, string Envelope, byte[] Payload)> Cells { get; } = [];

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request,
            CancellationToken cancellationToken)
        {
            RequestTypes? operation = null;
            if (request.Content is { Headers.ContentType.MediaType: "multipart/related" } content)
            {
                var bytes = await content.ReadAsByteArrayAsync(cancellationToken);
                var parts = MtomMessageParser.ParseViews(bytes, content.Headers.ContentType!.ToString());
                Assert.Equal(2, parts.Count);
                var payload = parts[1].Content;
                operation = Assert.Single(FsshttpbCellRequest.Deserialize(new BinaryReaderEx(payload)).SubRequests).RequestType;
                Cells.Add((operation.Value, Encoding.UTF8.GetString(parts[0].ContentMemory.Span), payload));
            }

            var response = await base.SendAsync(request, cancellationToken);
            if (operation == RequestTypes.PutChanges && rewriteUploadReceipt is not null)
            {
                using var original = response.Content;
                var contentType = original.Headers.ContentType!;
                var bytes = await original.ReadAsByteArrayAsync(cancellationToken);
                var xml = contentType.MediaType == "multipart/related"
                    ? MtomMessageParser.ParseViews(bytes, contentType.ToString())[0].ContentMemory
                    : bytes.AsMemory();
                var envelope = XDocument.Parse(Encoding.UTF8.GetString(xml.Span));
                XNamespace protocol = CellStorageRequest.Namespace;
                rewriteUploadReceipt(Assert.Single(envelope.Descendants(protocol + "SubResponseData")));
                response.Content = new StringContent(envelope.ToString(SaveOptions.DisableFormatting), Encoding.UTF8, "text/xml");
            }
            return response;
        }
    }

    private sealed class InterceptSaveResponses(ICellBridgeClientTransport inner,
        Func<int, Func<Task<CellStorageExecution>>, Task<CellStorageExecution>> intercept) : ICellBridgeClientTransport
    {
        public List<byte[]> Payloads { get; } = [];

        public Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request, CancellationToken cancellationToken = default)
        {
            foreach (var sub in request.Requests.SelectMany(file => file.SubRequests).Where(item => item.Type == SubRequestType.Cell))
            {
                var bytes = Assert.IsType<byte[]>(sub.SubRequestDataBinary);
                var binary = FsshttpbCellRequest.Deserialize(new BinaryReaderEx(bytes));
                if (!binary.SubRequests.Any(item => item.Data is PutChangesSubRequestData))
                    continue;
                Payloads.Add(bytes);
                return intercept(Payloads.Count, () => inner.ExecuteAsync(request, cancellationToken));
            }
            return inner.ExecuteAsync(request, cancellationToken);
        }

        public Task<ICellBridgeRealTimeChannel?> TryConnectRealTimeAsync(RealTimeConnectionTarget target,
            CancellationToken cancellationToken = default) => inner.TryConnectRealTimeAsync(target, cancellationToken);
    }

    private sealed class FaultAfterWriterJoin(ICellBridgeClientTransport inner) : ICellBridgeClientTransport
    {
        public async Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request, CancellationToken cancellationToken = default)
        {
            var execution = await inner.ExecuteAsync(request, cancellationToken);
            if (request.Requests.SelectMany(file => file.SubRequests).Any(operation =>
                operation.Type == SubRequestType.Coauth &&
                operation.SubRequestDataAttributes.GetValueOrDefault("CoauthRequestType") == "JoinCoauthoring"))
            {
                Assert.Equal("Success", Assert.Single(Assert.Single(execution.Response.Responses).SubResponses).ErrorCode);
                execution.Response.Fault = new("Server", "The join response was lost.", "<Fault />");
            }
            return execution;
        }

        public Task<ICellBridgeRealTimeChannel?> TryConnectRealTimeAsync(RealTimeConnectionTarget target,
            CancellationToken cancellationToken = default) => inner.TryConnectRealTimeAsync(target, cancellationToken);
    }

    private sealed class RememberRealTimeConnection(ICellBridgeClientTransport inner, Action? discover = null,
        Func<string?, string>? rewriteProperties = null)
        : ICellBridgeClientTransport
    {
        public RealTimeConnectionTarget? Target { get; private set; }
        public ICellBridgeRealTimeChannel? Channel { get; private set; }

        public async Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request, CancellationToken cancellationToken = default)
        {
            var isDiscovery = request.Requests.Any(file => file.SubRequests.Any(sub => sub.Type == SubRequestType.Properties));
            if (isDiscovery)
                discover?.Invoke();
            var execution = await inner.ExecuteAsync(request, cancellationToken);
            if (isDiscovery && rewriteProperties is not null)
            {
                var response = Assert.Single(Assert.Single(execution.Response.Responses).SubResponses);
                response.SubResponseDataXml = rewriteProperties(response.SubResponseDataXml);
            }
            return execution;
        }

        public async Task<ICellBridgeRealTimeChannel?> TryConnectRealTimeAsync(RealTimeConnectionTarget target,
            CancellationToken cancellationToken = default)
        {
            Target = target;
            Channel = await inner.TryConnectRealTimeAsync(target, cancellationToken);
            return Channel;
        }
    }

    internal sealed class ScenarioHost : IAsyncDisposable
    {
        private const string PeerHeader = "X-CellBridge-Test-Peer";
        private static readonly CellBridgeActor Actor = new(new("client-tests:owner", "scenario-owner", "Scenario owner"),
            CanCreate: true);
        private static readonly CellBridgeActor Peer = new(new("client-tests:peer", "scenario-peer", "Scenario peer"));
        private readonly WebApplication app;
        private readonly StorageProvider storage;
        private readonly HttpClient? http;
        private readonly HttpClient? peerHttp;

        private ScenarioHost(WebApplication app, StorageProvider storage, Uri origin, HttpClient? http, string documentPath)
        {
            this.app = app;
            this.storage = storage;
            this.http = http;
            DocumentUrl = new Uri(origin, documentPath);
            if (http is null)
            {
                var processor = app.Services.GetRequiredService<CellBridgeRequestProcessor>();
                var authority = origin.GetLeftPart(UriPartial.Authority);
                Transport = new InProcessCellBridgeTransport(processor, authority, Actor);
                PeerTransport = new InProcessCellBridgeTransport(processor, authority, Peer);
            }
            else
            {
                peerHttp = new HttpClient { BaseAddress = origin, Timeout = http.Timeout };
                peerHttp.DefaultRequestHeaders.Add(PeerHeader, "true");
                Transport = new HttpCellBridgeTransport(http, origin);
                PeerTransport = new HttpCellBridgeTransport(peerHttp, origin);
            }
        }

        public Uri DocumentUrl { get; }
        public ICellBridgeClientTransport Transport { get; }
        public ICellBridgeClientTransport PeerTransport { get; }

        public static async Task<ScenarioHost> StartAsync(bool overHttp, bool enableRealTime = false,
            long? maxRequestBytes = null, string documentPath = "/shared/client-scenario.xlsx",
            HttpMessageHandler? ownerHttpHandler = null)
        {
            var content = new InMemoryContentStore();
            var storage = new StorageProvider(new InMemoryDocumentRepository(content), content);
            var builder = WebApplication.CreateSlimBuilder();
            builder.Logging.ClearProviders();
            builder.WebHost.ConfigureKestrel(options => options.Listen(IPAddress.Loopback, 0));
            builder.Services.AddAuthentication();
            builder.Services.AddCellBridge(storage, requireDurability: false,
                configure: options =>
                {
                    options.EnableOfficeRealTime = enableRealTime;
                    if (maxRequestBytes is { } limit)
                        options.MaxRequestBytes = limit;
                });
            var app = builder.Build();
            try
            {
                if (!overHttp)
                    return new ScenarioHost(app, storage, new Uri("http://localhost"), http: null, documentPath);

                app.Use((context, next) =>
                {
                    var actor = context.Request.Headers.ContainsKey(PeerHeader) ? Peer : Actor;
                    context.User = new ClaimsPrincipal(new ClaimsIdentity(
                    [
                        new Claim(CellBridgeActor.SubjectClaim, actor.Identity.Subject),
                        new Claim(ClaimTypes.Name, actor.Identity.Login),
                        new Claim(CellBridgeActor.DisplayNameClaim, actor.Identity.DisplayName),
                    ], "client-test"));
                    return next(context);
                });
                app.UseAuthorization();
                app.MapCellBridge();
                await app.StartAsync();
                var server = app.Services.GetRequiredService<IServer>();
                var origin = new Uri(server.Features.Get<IServerAddressesFeature>()!.Addresses.Single());
                return new ScenarioHost(app, storage, origin,
                    new HttpClient(ownerHttpHandler ?? new HttpClientHandler())
                    { BaseAddress = origin, Timeout = TimeSpan.FromSeconds(10) }, documentPath);
            }
            catch
            {
                await app.DisposeAsync();
                throw;
            }
        }

        public async Task<DocumentHead> CreateAsync(byte[] bytes) =>
            Assert.IsType<DocumentHead>(await app.Services.GetRequiredService<CellBridgeDocumentService>()
                .CreateAsync(DocumentUrl.AbsolutePath, bytes, Actor));

        public async Task<DocumentHead> PublishFileGraphAsync(DocumentHead current, GraphFixture fixture,
            Guid? clientId = null, bool removeOldCell = false)
        {
            var service = app.Services.GetRequiredService<CellBridgeDocumentService>();
            var query = await service.ExecuteAsync(current.ResourceId, DocumentPartitionKind.FileContents, new()
            {
                SubRequests = { new(RequestTypes.QueryChanges) { RequestId = 1, Data = new QueryChangesSubRequestData() } },
            }, new Dictionary<string, string>(), Actor);
            Assert.False(Assert.Single(query.Response.SubResponses).Status);
            var selected = new ExGuid(current.Package.Root.StorageIndex.Value, current.Package.Root.StorageIndex.Guid);
            var expected = Assert.Single(query.Response.DataElementPackage!.DataElements,
                element => element.DataElementExtendedGuid.Equals(selected));
            var package = new DataElementPackage();
            package.DataElements.AddRange(fixture.Elements);
            if (removeOldCell)
            {
                var existing = Assert.Single(StorageIndexPatch.Read(expected), mapping => mapping.Cell is not null);
                var proposed = Assert.Single(package.DataElements, element => element.DataElementExtendedGuid.Equals(fixture.Index));
                proposed.Data = StorageIndexPatch.Serialize(StorageIndexPatch.Read(proposed).Append(existing with
                {
                    Target = ExGuid.Null,
                    Serial = SerialNumber.Null,
                }));
            }
            package.DataElements.Add(expected);
            var attributes = new Dictionary<string, string>();
            if (clientId is { } writer)
            {
                attributes["ClientID"] = writer.ToString("B");
                attributes["SchemaLockID"] = CellBridgeDocumentSession.ExcelSchemaLockId;
            }
            var saved = await service.ExecuteAsync(current.ResourceId, DocumentPartitionKind.FileContents, new()
            {
                DataElementPackage = package,
                SubRequests = { new(RequestTypes.PutChanges) { RequestId = 1, Data = new PutChangesSubRequestData
                {
                    StorageIndex = fixture.Index,
                    ExpectedStorageIndex = selected,
                    Flags = 1,
                } } },
            }, attributes, Actor);
            Assert.Null(saved.LockError);
            var result = Assert.Single(saved.Response.SubResponses);
            Assert.False(result.Status, result.Error?.ErrorMessage);
            return saved.State;
        }

        public async Task<DocumentControlRead> ReadControlAsync(Guid resourceId) =>
            Assert.IsType<DocumentControlRead>(await storage.Documents.ReadControlAsync(resourceId));

        public async Task SetPeerAccessAsync(Guid resourceId, DocumentAccess access)
        {
            var head = (await ReadControlAsync(resourceId)).Head;
            var service = app.Services.GetRequiredService<CellBridgeDocumentService>();
            var status = await service.SetRecipientGrantAsync(resourceId, head.LifecycleGeneration,
                head.AuthorityGeneration, Actor, Peer.Identity, access);
            Assert.Equal(DocumentSharingUpdateStatus.Applied, status);
        }

        public async ValueTask DisposeAsync()
        {
            http?.Dispose();
            peerHttp?.Dispose();
            await app.DisposeAsync();
        }
    }
}
