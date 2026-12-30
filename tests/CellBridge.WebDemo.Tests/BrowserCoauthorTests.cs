using System.Globalization;
using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Client;
using CellBridge.Client.Excel;
using CellBridge.Client.Word;
using CellBridge.Editors.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserCoauthorTests
{
    private const string DocumentName = "Coauthor.docx";
    private const string Owner = "owner";
    private const string Browser = "browser-writer";
    private const string Office = "office-writer";
    private const string Origin = "https://localhost";
    private const DocumentAccess ReadWrite = DocumentAccess.Read | DocumentAccess.Write;

    [Fact]
    public async Task BrowserCommitAdmissionSeparatesDocumentsThatSharedAHashStripe()
    {
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        var host = new BrowserCoauthor.HostParticipants();
        var collision = Enumerable.Range(1, 33).Select(CommitDocumentId)
            .GroupBy(id => (uint)id.GetHashCode() % 32)
            .First(stripe => stripe.Count() > 1).Take(2).ToArray();

        Task<IDisposable> sameDocument;
        using (await host.EnterCommitAsync(collision[0], timeout.Token))
        {
            sameDocument = host.EnterCommitAsync(collision[0], timeout.Token).AsTask();
            Assert.False(sameDocument.IsCompleted);

            using (await host.EnterCommitAsync(collision[1], timeout.Token))
            {
                Assert.Equal(2, host.TrackedDocumentCount);
                Assert.False(sameDocument.IsCompleted);
            }
            Assert.Equal(1, host.TrackedDocumentCount);
        }

        using (await sameDocument)
            Assert.Equal(1, host.TrackedDocumentCount);
        Assert.Equal(0, host.TrackedDocumentCount);
    }

    [Fact]
    public async Task BrowserCommitAdmissionCapsInFlightCommitsAndCleansUpCanceledWaiters()
    {
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        using var cancelDocumentWait = CancellationTokenSource.CreateLinkedTokenSource(timeout.Token);
        using var cancelHostWait = CancellationTokenSource.CreateLinkedTokenSource(timeout.Token);
        var host = new BrowserCoauthor.HostParticipants();
        var active = new Stack<IDisposable>();
        var overflow = CommitDocumentId(33);

        active.Push(await host.EnterCommitAsync(CommitDocumentId(1), timeout.Token));
        try
        {
            var sameDocument = host.EnterCommitAsync(CommitDocumentId(1), cancelDocumentWait.Token).AsTask();
            Assert.False(sameDocument.IsCompleted);

            for (var index = 2; index <= 32; index++)
                active.Push(await host.EnterCommitAsync(CommitDocumentId(index), timeout.Token));

            var waitingForHost = host.EnterCommitAsync(overflow, cancelHostWait.Token).AsTask();
            Assert.False(waitingForHost.IsCompleted);
            Assert.Equal(33, host.TrackedDocumentCount);

            await cancelHostWait.CancelAsync();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => waitingForHost);
            Assert.Equal(32, host.TrackedDocumentCount);

            await cancelDocumentWait.CancelAsync();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => sameDocument);
            Assert.Equal(32, host.TrackedDocumentCount);

            var retry = host.EnterCommitAsync(overflow, timeout.Token).AsTask();
            Assert.False(retry.IsCompleted);
            active.Pop().Dispose();
            using (await retry)
                Assert.Equal(32, host.TrackedDocumentCount);
        }
        finally
        {
            while (active.TryPop(out var admission)) admission.Dispose();
        }
        Assert.Equal(0, host.TrackedDocumentCount);
    }

    private static Guid CommitDocumentId(int index) => new(index, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0);

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task RepeatedBrowserSavesPreserveTheOfficeWriterWithoutStartingATransition(bool enableOfficeRealTime)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync(enableOfficeRealTime: enableOfficeRealTime);
        using var owner = await fixture.SignInAsync(Owner);
        using var browser = await fixture.SignInAsync(Browser, canCreate: false);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, DocumentName, "docx");
        await SetAccessAsync(fixture, id, Browser, ReadWrite);
        await SetAccessAsync(fixture, id, Office, ReadWrite);
        var initial = await ReadControlAsync(fixture, id);
        var saveCount = CoordinationState.MaxCoauthorExitReceipts + 2;
        const string officeText = "Paragraph from Office";

        await using (var session = await OpenOfficeAsync(fixture, download, enableRealTime: true))
        {
            await AssertOnlyOfficeWriterAsync(fixture, id, session.ClientId);
            var word = new WordDocumentSession(session);
            var view = await ReadWordAsync(browser, id);

            for (var save = 1; save <= saveCount; save++)
            {
                using var response = await SaveAsync(browser, id, view, $"Browser save {save}");
                var accepted = await ReadWordAsync(response);
                Assert.NotEqual(view.Version, accepted.Version);
                Assert.Equal($"Browser save {save}", ParagraphText(accepted.Paragraphs[0]));
                view = accepted;
                await AssertOnlyOfficeWriterAsync(fixture, id, session.ClientId);
                if (enableOfficeRealTime)
                    await AssertPersistedContentHintAsync(session, (await ReadControlAsync(fixture, id)).Head);

                if (save == saveCount / 2)
                {
                    await word.SyncAsync();
                    Assert.Equal($"Browser save {save}", Assert.Single(word.ReadParagraphs()).Text);
                    var officeSave = await word.ApplyAsync(new WordAppendParagraph(officeText), word.Revision);
                    Assert.Equal(OfficeWriteStatus.Success, officeSave.Status);

                    using var stale = await SaveAsync(browser, id, view, "Stale after Office save");
                    Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
                    view = await ReadWordAsync(browser, id);
                    Assert.Equal(officeText, ParagraphText(view.Paragraphs[1]));
                }
            }

            var finalText = $"Browser save {saveCount}";
            Assert.Equal(new[] { finalText, officeText }, view.Paragraphs.Select(ParagraphText));
            var synced = await session.SyncAsync();
            var downloaded = await DownloadAsync(owner, download);
            Assert.Equal(downloaded, synced.Package);
            Assert.Equal(new[] { finalText, officeText }, ReadParagraphs(downloaded));
            await AssertOnlyOfficeWriterAsync(fixture, id, session.ClientId);
            Assert.Equal(initial.Head.ContentVersion + (uint)saveCount + 1,
                (await ReadControlAsync(fixture, id)).Head.ContentVersion);
        }

        var closed = await ReadControlAsync(fixture, id);
        Assert.Empty(closed.Editors);
        Assert.Empty(closed.Coordination.SchemaOwners);
        Assert.Empty(closed.Coordination.CoauthorClients);
    }

    [Theory]
    [InlineData("xlsx", "workbooks")]
    [InlineData("pptx", "slides")]
    public async Task BrowserSavesOtherOfficeFormatsWithExistingVersionAndAntiforgeryChecks(string type, string route)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, $"Coauthor.{type}", type);
        await SetAccessAsync(fixture, id, Office, ReadWrite);
        await using var session = await OpenOfficeAsync(fixture, download, enableRealTime: true);
        var path = $"/api/{route}/{id:D}";
        var view = Assert.IsType<EditView>(await owner.GetFromJsonAsync<EditView>(path));
        const string text = "Browser edit with Office open";
        object changes = type == "xlsx"
            ? new[] { new { sheet = "Sheet1", address = "A1", value = text } }
            : new[] { new { slide = 0, shape = -1, paragraph = 0, text } };
        var edit = new { version = view.Version, changes };

        using var missingToken = await PostAsync(owner, path, edit, null);
        Assert.Equal(HttpStatusCode.BadRequest, missingToken.StatusCode);

        using var saved = await PostAsync(owner, path, edit, view.CsrfToken);
        Assert.Equal(HttpStatusCode.OK, saved.StatusCode);
        var accepted = Assert.IsType<EditView>(await saved.Content.ReadFromJsonAsync<EditView>());
        Assert.NotEqual(view.Version, accepted.Version);
        await AssertPersistedContentHintAsync(session, (await ReadControlAsync(fixture, id)).Head);

        using var stale = await PostAsync(owner, path, edit, view.CsrfToken);
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
        Assert.Equal(accepted.Version, (await owner.GetFromJsonAsync<EditView>(path))?.Version);
        var downloaded = await DownloadAsync(owner, download);
        Assert.Equal(downloaded, (await session.SyncAsync()).Package);
        await AssertOnlyOfficeWriterAsync(fixture, id, session.ClientId);

        if (type == "xlsx")
        {
            var sheet = Assert.Single(ExcelWorkbook.ListSheets(downloaded));
            Assert.Equal(text, Assert.Single(ExcelWorkbook.ReadRange(downloaded, sheet.SheetId, "A1")).Value.RawValue);
        }
        else
        {
            using var file = PresentationDocument.Open(new MemoryStream(downloaded), isEditable: false);
            Assert.Contains(text, SlidesTestDeck.TextOf(Assert.Single(SlidesTestDeck.OrderedSlides(file))));
        }
    }

    [Fact]
    public async Task BrowserRefreshHintWaitsForStatusFromTheSameOfficeLease()
    {
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        var gate = new CellResponseGate(LogLevel.Debug, ":PutChanges status=ok", timeout.Token);
        await using var fixture = await BrowserEditorFixture.StartAsync(
            services => services.AddSingleton<ILogger<CellBridgeRequestProcessor>>(gate));
        using var owner = await fixture.SignInAsync(Owner);
        using var browser = await fixture.SignInAsync(Browser, canCreate: false);
        using var office = await fixture.SignInAsync(Office, canCreate: false);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, DocumentName, "docx");
        await SetAccessAsync(fixture, id, Browser, ReadWrite);
        await SetAccessAsync(fixture, id, Office, ReadWrite);
        await using var session = await OpenOfficeAsync(fixture, download, enableRealTime: true);
        var transport = OfficeTransport(fixture);
        var view = await ReadWordAsync(browser, id);
        var schema = CellBridgeDocumentSession.ExcelSchemaLockId;

        Assert.True(await IsOnlyClientAsync(office, id));
        var saveRequest = Task.Run(() => SaveAsync(browser, id, view, "Browser update"));
        try
        {
            if (await Task.WhenAny(gate.ResponseReady.Task, saveRequest).WaitAsync(timeout.Token) == saveRequest)
            {
                using var earlyResponse = await saveRequest;
                await ReadWordAsync(earlyResponse);
                Assert.Fail("The save finished before its PutChanges response reached the test gate.");
            }

            var published = await ReadControlAsync(fixture, id);
            Assert.Contains(published.Coordination.SchemaOwners, lease => lease.OwnerSubject == Browser);
            Assert.Contains(published.Coordination.SchemaOwners, lease => lease.OwnerSubject == Office && lease.BrowserRefreshPending);
            Assert.False(await IsOnlyClientAsync(office, id));
            // The browser has not received its PutChanges response, so only the server can send this hint.
            await AssertPersistedContentHintAsync(session, published.Head);
        }
        finally { gate.Resume.TrySetResult(); }
        using var save = await saveRequest;
        await ReadWordAsync(save);
        await AssertOnlyOfficeWriterAsync(fixture, id, session.ClientId);
        Assert.False(await IsOnlyClientAsync(office, id));
        Assert.True(await IsOnlyClientAsync(browser, id));

        Assert.Equal("Success", (await SendCoauthAsync(transport, download, id, session.ClientId, schema,
            "RefreshCoauthoring")).ErrorCode);
        Assert.Equal("Success", (await SendCoauthAsync(transport, download, id, Guid.NewGuid(), schema)).ErrorCode);
        Assert.Equal("Success", (await SendCoauthAsync(transport, download, id, session.ClientId,
            Guid.NewGuid().ToString("B"))).ErrorCode);
        var browserTransport = fixture.CreateTransport(Actor(Browser));
        Assert.Equal("FileUnauthorizedAccess", (await SendCoauthAsync(browserTransport, download, id,
            session.ClientId, schema)).ErrorCode);
        Assert.False(await IsOnlyClientAsync(office, id));

        var before = await ReadControlAsync(fixture, id);
        var pendingLease = Assert.Single(before.Coordination.SchemaOwners);
        var persistedLease = JsonSerializer.Deserialize<LeaseState>(JsonSerializer.Serialize(pendingLease));
        Assert.Equal(pendingLease, persistedLease);
        Assert.True(pendingLease.BrowserRefreshPending);
        var status = await SendCoauthAsync(transport, download, id, session.ClientId, schema);
        Assert.Equal("Success", status.ErrorCode);
        Assert.Equal("Alone", status.SubResponseDataAttributes["CoauthStatus"]);
        Assert.True(await IsOnlyClientAsync(office, id));
        var after = await ReadControlAsync(fixture, id);
        Assert.False(Assert.Single(after.Coordination.SchemaOwners).BrowserRefreshPending);
        Assert.Equal(before.Coordination.Generation, after.Coordination.Generation);
        Assert.Equal(before.Head.LatestRevisionNumber, after.Head.LatestRevisionNumber);

        using var stale = await SaveAsync(browser, id, view, "Rejected stale update");
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
        Assert.True(await IsOnlyClientAsync(office, id));
    }

    [Fact]
    public async Task StatusFromAnOlderQueryDoesNotClearANewerBrowserSave()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync(enableOfficeRealTime: false);
        using var owner = await fixture.SignInAsync(Owner);
        using var office = await fixture.SignInAsync(Office, canCreate: false);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, DocumentName, "docx");
        await SetAccessAsync(fixture, id, Office, ReadWrite);
        await using var session = await OpenOfficeAsync(fixture, download);
        var view = await ReadWordAsync(owner, id);
        using var firstSave = await SaveAsync(owner, id, view, "First browser update");
        view = await ReadWordAsync(firstSave);

        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        var gate = new CellResponseGate(LogLevel.Information, "Cell response token=", timeout.Token);
        var transport = new InProcessCellBridgeTransport(new CellBridgeRequestProcessor(fixture.Service, gate),
            Origin, Actor(Office));
        var query = new FsshttpbCellRequest
        {
            SubRequests =
            {
                new(RequestTypes.QueryChanges)
                {
                    RequestId = 1,
                    Data = new QueryChangesSubRequestData { IncludeStorageManifest = true, IncludeCellChanges = true },
                },
            },
        };
        var binary = query.ToByteArray();
        var schema = CellBridgeDocumentSession.ExcelSchemaLockId;
        var batch = Task.Run(() => SendCoauthAsync(transport, download, id, session.ClientId, schema,
            precedingQuery: new()
            {
                Type = SubRequestType.Cell,
                SubRequestToken = 2,
                SubRequestDataBinary = binary,
                SubRequestDataAttributes =
                {
                    ["PartitionID"] = Guid.Empty.ToString("B"),
                    ["BinaryDataSize"] = binary.Length.ToString(CultureInfo.InvariantCulture),
                },
            }));
        try
        {
            if (await Task.WhenAny(gate.ResponseReady.Task, batch).WaitAsync(timeout.Token) == batch)
            {
                await batch;
                Assert.Fail("The status batch finished before its file query reached the test gate.");
            }
            using var secondSave = await SaveAsync(owner, id, view, "Second browser update");
            await ReadWordAsync(secondSave);
        }
        finally
        {
            gate.Resume.TrySetResult();
        }

        Assert.Equal("Success", (await batch).ErrorCode);
        Assert.False(await IsOnlyClientAsync(office, id));
        Assert.Equal("Success", (await SendCoauthAsync(OfficeTransport(fixture), download, id, session.ClientId, schema)).ErrorCode);
        Assert.True(await IsOnlyClientAsync(office, id));
    }

    [Fact]
    public async Task BrowserSaveDuringAPendingNativeTransitionLeavesNativeAcknowledgmentInCharge()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync(enableOfficeRealTime: false);
        using var owner = await fixture.SignInAsync(Owner);
        using var office = await fixture.SignInAsync(Office, canCreate: false);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, DocumentName, "docx");
        await SetAccessAsync(fixture, id, Office, ReadWrite);
        await using var writer = await OpenOfficeAsync(fixture, download);
        await using (await OpenOfficeAsync(fixture, download))
            Assert.False(await IsOnlyClientAsync(office, id));

        var view = await ReadWordAsync(owner, id);
        using var save = await SaveAsync(owner, id, view, "Browser update during native transition");
        await ReadWordAsync(save);
        var control = await ReadControlAsync(fixture, id);
        Assert.True(control.Coordination.CoauthorTransitionPending);
        Assert.False(Assert.Single(control.Coordination.SchemaOwners).BrowserRefreshPending);

        var schema = CellBridgeDocumentSession.ExcelSchemaLockId;
        var transport = OfficeTransport(fixture);
        var status = await SendCoauthAsync(transport, download, id, writer.ClientId, schema);
        Assert.Equal("Alone", status.SubResponseDataAttributes["CoauthStatus"]);
        Assert.False(await IsOnlyClientAsync(office, id));
        Assert.Equal("Success", (await SendCoauthAsync(transport, download, id, writer.ClientId, schema,
            "MarkTransitionComplete")).ErrorCode);
        Assert.True(await IsOnlyClientAsync(office, id));
    }

    [Fact]
    public async Task ConcurrentBrowserSavesFromTheSameVersionPublishExactlyOneEdit()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        using var browser = await fixture.SignInAsync(Browser, canCreate: false);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, DocumentName, "docx");
        await SetAccessAsync(fixture, id, Browser, ReadWrite);
        await SetAccessAsync(fixture, id, Office, ReadWrite);
        await using var session = await OpenOfficeAsync(fixture, download);

        var initial = await ReadControlAsync(fixture, id);
        var ownerView = await ReadWordAsync(owner, id);
        var browserView = await ReadWordAsync(browser, id);
        Assert.Equal(ownerView.Version, browserView.Version);

        const string ownerText = "Owner edit";
        const string browserText = "Browser edit";
        var start = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var first = SaveAfterStartAsync(owner, ownerView, ownerText);
        var second = SaveAfterStartAsync(browser, browserView, browserText);
        start.SetResult();
        await Task.WhenAll(first, second);
        using var ownerSave = await first;
        using var browserSave = await second;
        var saves = new[] { (Response: ownerSave, Text: ownerText), (Response: browserSave, Text: browserText) };
        var winner = Assert.Single(saves, save => save.Response.StatusCode == HttpStatusCode.OK);
        Assert.Single(saves, save => save.Response.StatusCode == HttpStatusCode.Conflict);

        var accepted = await ReadWordAsync(winner.Response);
        Assert.NotEqual(ownerView.Version, accepted.Version);
        Assert.Equal(winner.Text, ParagraphText(Assert.Single(accepted.Paragraphs)));
        Assert.Equal(accepted.Version, (await ReadWordAsync(owner, id)).Version);
        Assert.Equal(initial.Head.ContentVersion + 1, (await ReadControlAsync(fixture, id)).Head.ContentVersion);
        var downloaded = await DownloadAsync(owner, download);
        Assert.Equal(winner.Text, Assert.Single(ReadParagraphs(downloaded)));
        Assert.Equal(downloaded, (await session.SyncAsync()).Package);
        await AssertOnlyOfficeWriterAsync(fixture, id, session.ClientId);

        async Task<HttpResponseMessage> SaveAfterStartAsync(HttpClient client, WordView view, string text)
        {
            await start.Task;
            return await SaveAsync(client, id, view, text);
        }
    }

    [Fact]
    public async Task BrowserSaveRejectsAnOfficeExclusiveLockAndCanRetryAfterRelease()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, DocumentName, "docx");
        await SetAccessAsync(fixture, id, Office, ReadWrite);
        var initial = await DownloadAsync(owner, download);
        var view = await ReadWordAsync(owner, id);
        var transport = OfficeTransport(fixture);
        var lockId = Guid.NewGuid().ToString("D");
        var clientId = Guid.NewGuid().ToString("D");
        const string text = "Save after exclusive lock release";

        await SetLockAsync("GetLock");
        try
        {
            using var locked = await SaveAsync(owner, id, view, text);
            Assert.Equal(HttpStatusCode.Locked, locked.StatusCode);
            Assert.Equal(view.Version, (await ReadWordAsync(owner, id)).Version);
            Assert.Equal(initial, await DownloadAsync(owner, download));
        }
        finally
        {
            await SetLockAsync("ReleaseLock");
        }

        using var saved = await SaveAsync(owner, id, view, text);
        var accepted = await ReadWordAsync(saved);
        Assert.NotEqual(view.Version, accepted.Version);
        Assert.Equal(text, Assert.Single(ReadParagraphs(await DownloadAsync(owner, download))));

        async Task SetLockAsync(string operation)
        {
            var result = await transport.ExecuteAsync(new()
            {
                Requests =
                {
                    new FssHttpRequest
                    {
                        Url = DocumentUri(download).AbsoluteUri,
                        UseResourceId = true,
                        ResourceId = id.ToString("D"),
                        RequestToken = 1,
                        SubRequests =
                        {
                            new FssHttpSubRequest
                            {
                                Type = SubRequestType.ExclusiveLock,
                                SubRequestToken = 1,
                                SubRequestDataAttributes =
                                {
                                    ["ExclusiveLockRequestType"] = operation,
                                    ["ExclusiveLockID"] = lockId,
                                    ["ClientID"] = clientId,
                                    ["Timeout"] = "3600",
                                },
                            },
                        },
                    },
                },
            });
            Assert.Equal("Success", Assert.Single(Assert.Single(result.Response.Responses).SubResponses).ErrorCode);
        }
    }

    [Fact]
    public async Task RevokedBrowserWriterCannotSaveAnAlreadyOpenedVersion()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        using var browser = await fixture.SignInAsync(Browser, canCreate: false);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, DocumentName, "docx");
        await SetAccessAsync(fixture, id, Browser, ReadWrite);
        await SetAccessAsync(fixture, id, Office, ReadWrite);
        await using var session = await OpenOfficeAsync(fixture, download);

        var initial = await ReadWordAsync(browser, id);
        using var saved = await SaveAsync(browser, id, initial, "Allowed edit");
        var view = await ReadWordAsync(saved);
        var before = await DownloadAsync(owner, download);
        Assert.True(view.CanEdit);
        await SetAccessAsync(fixture, id, Browser, DocumentAccess.Read);

        using var denied = await SaveAsync(browser, id, view, "Denied edit");
        Assert.Equal(HttpStatusCode.Forbidden, denied.StatusCode);
        var readOnly = await ReadWordAsync(browser, id);
        Assert.False(readOnly.CanEdit);
        Assert.Equal(view.Version, readOnly.Version);
        Assert.Equal(before, await DownloadAsync(owner, download));
        Assert.Equal(before, (await session.SyncAsync()).Package);
        await AssertOnlyOfficeWriterAsync(fixture, id, session.ClientId);
    }

    private static Uri DocumentUri(string download) => new(Origin + download.Split('?')[0]);

    private static InProcessCellBridgeTransport OfficeTransport(BrowserEditorFixture fixture) =>
        new(new CellBridgeRequestProcessor(fixture.Service), Origin, Actor(Office));

    private static Task<CellBridgeDocumentSession> OpenOfficeAsync(BrowserEditorFixture fixture, string download,
        bool enableRealTime = false) =>
        CellBridgeDocumentSession.OpenAsync(fixture.CreateTransport(Actor(Office)), DocumentUri(download), new()
        {
            Mode = CellBridgeDocumentSessionMode.EagerWriter,
            EnableRealTime = enableRealTime,
            AutomaticallyRenewParticipation = false,
        });

    private static CellBridgeActor Actor(string subject) => new(new(subject, subject, subject));

    private static async Task SetAccessAsync(BrowserEditorFixture fixture, Guid id, string subject, DocumentAccess access)
    {
        var head = (await ReadControlAsync(fixture, id)).Head;
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await fixture.Service.SetRecipientGrantAsync(id,
            head.LifecycleGeneration, head.AuthorityGeneration, Actor(Owner), Actor(subject).Identity, access));
    }

    private static async Task<DocumentControlRead> ReadControlAsync(BrowserEditorFixture fixture, Guid id) =>
        Assert.IsType<DocumentControlRead>(await fixture.Service.Provider.Documents.ReadControlAsync(id));

    private static async Task<bool> IsOnlyClientAsync(HttpClient client, Guid id)
    {
        const string sharePoint = "http://schemas.microsoft.com/sharepoint/soap/";
        using var request = new HttpRequestMessage(HttpMethod.Post, "/_vti_bin/sharedaccess.asmx")
        {
            Content = new StringContent($"""
                <s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/">
                  <s:Body><IsOnlyClient xmlns="{sharePoint}"><id>{id:D}</id></IsOnlyClient></s:Body>
                </s:Envelope>
                """, System.Text.Encoding.UTF8, "text/xml"),
        };
        request.Headers.Add("SOAPAction", $"\"{sharePoint}IsOnlyClient\"");
        using var response = await client.SendAsync(request);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        var xml = XDocument.Parse(await response.Content.ReadAsStringAsync());
        return bool.Parse(Assert.Single(xml.Descendants(XName.Get("IsOnlyClientResult", sharePoint))).Value);
    }

    private static async Task<FssHttpSubResponse> SendCoauthAsync(ICellBridgeClientTransport transport, string download,
        Guid resourceId, Guid clientId, string schemaId, string operation = "GetCoauthoringStatus",
        FssHttpSubRequest? precedingQuery = null)
    {
        var request = new CellStorageRequest
        {
            Requests =
            {
                new FssHttpRequest
                {
                    RequestToken = 1,
                    Url = DocumentUri(download).AbsoluteUri,
                    UseResourceId = true,
                    ResourceId = resourceId.ToString("D"),
                    SubRequests =
                    {
                        new FssHttpSubRequest
                        {
                            Type = SubRequestType.Coauth,
                            SubRequestToken = 1,
                            SubRequestDataAttributes =
                            {
                                ["CoauthRequestType"] = operation,
                                ["ClientID"] = clientId.ToString("B"),
                                ["SchemaLockID"] = schemaId,
                                ["Timeout"] = "3600",
                            },
                        },
                    },
                },
            },
        };
        if (precedingQuery is not null)
            request.Requests[0].SubRequests.Insert(0, precedingQuery);
        var execution = await transport.ExecuteAsync(request);
        var responses = Assert.Single(execution.Response.Responses).SubResponses;
        if (precedingQuery is not null)
            Assert.Equal("Success", Assert.Single(responses, response => response.Type == SubRequestType.Cell).ErrorCode);
        return Assert.Single(responses, response => response.Type == SubRequestType.Coauth);
    }

    private static async Task AssertOnlyOfficeWriterAsync(BrowserEditorFixture fixture, Guid id, Guid clientId)
    {
        var control = await ReadControlAsync(fixture, id);
        var editor = Assert.Single(control.Editors);
        Assert.Equal(Office, editor.Owner?.Subject);
        Assert.Equal(clientId, editor.ClientId);
        Assert.True(editor.AsEditor);
        var schemaOwner = Assert.Single(control.Coordination.SchemaOwners);
        Assert.Equal(Office, schemaOwner.OwnerSubject);
        Assert.Equal(clientId, Guid.Parse(schemaOwner.Client!));
        Assert.Equal(clientId, Guid.Parse(Assert.Single(control.Coordination.CoauthorClients)));
        Assert.False(control.Coordination.CoauthorTransitionPending);
        Assert.Null(control.Coordination.HostLock);
    }

    private static async Task AssertPersistedContentHintAsync(CellBridgeDocumentSession session, DocumentHead head)
    {
        using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(5));
        await foreach (var notification in session.ReadNotificationsAsync(deadline.Token))
        {
            using var message = JsonDocument.Parse(notification);
            if (message.RootElement.GetProperty("M").GetString() != "updateNotification") continue;
            var arguments = message.RootElement.GetProperty("A");
            if (arguments[0].GetInt32() != 4) continue;
            using var payload = JsonDocument.Parse(arguments[1].GetString()!);
            // A preceding save by this Office session can also be queued.
            if (payload.RootElement.GetProperty("SyncToken").GetString() !=
                head.LatestRevisionNumber.ToString(CultureInfo.InvariantCulture)) continue;
            Assert.Equal(head.ContentVersion.ToString(CultureInfo.InvariantCulture),
                payload.RootElement.GetProperty("ChangeToken").GetString());
            return;
        }

        Assert.Fail("RTC closed before the persisted content hint arrived.");
    }

    private static async Task<WordView> ReadWordAsync(HttpClient client, Guid id)
    {
        using var response = await client.GetAsync($"/api/word/{id:D}");
        return await ReadWordAsync(response);
    }

    private static async Task<WordView> ReadWordAsync(HttpResponseMessage response)
    {
        Assert.True(response.StatusCode == HttpStatusCode.OK,
            $"Expected a successful Word response. Received {(int)response.StatusCode}: {await response.Content.ReadAsStringAsync()}");
        return Assert.IsType<WordView>(await response.Content.ReadFromJsonAsync<WordView>());
    }

    private static Task<HttpResponseMessage> SaveAsync(HttpClient client, Guid id, WordView view, string text)
    {
        var paragraphs = view.Paragraphs.ToArray();
        paragraphs[0] = paragraphs[0] with { Runs = [new WordRun(text)] };
        return PostAsync(client, $"/api/word/{id:D}", new { version = view.Version, paragraphs }, view.CsrfToken);
    }

    private static async Task<HttpResponseMessage> PostAsync(HttpClient client, string path, object edit, string? csrfToken)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path)
        {
            Content = JsonContent.Create(edit),
        };
        if (csrfToken is not null)
            request.Headers.Add(AuthenticationServices.AntiforgeryHeader, csrfToken);
        return await client.SendAsync(request);
    }

    private static async Task<byte[]> DownloadAsync(HttpClient client, string path)
    {
        using var response = await client.GetAsync(path);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.Equal("attachment", response.Content.Headers.ContentDisposition?.DispositionType);
        return await response.Content.ReadAsByteArrayAsync();
    }

    private static string[] ReadParagraphs(byte[] package)
    {
        using var document = WordprocessingDocument.Open(new MemoryStream(package), isEditable: false);
        var body = Assert.IsType<Body>(document.MainDocumentPart?.Document?.Body);
        return body.Elements<Paragraph>().Select(paragraph => paragraph.InnerText).ToArray();
    }

    private static string ParagraphText(WordParagraph paragraph) => string.Concat(paragraph.Runs.Select(run => run.Text));

    private sealed class CellResponseGate(LogLevel level, string marker, CancellationToken cancellationToken)
        : ILogger<CellBridgeRequestProcessor>
    {
        internal TaskCompletionSource ResponseReady { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        internal TaskCompletionSource Resume { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);

        public IDisposable? BeginScope<TState>(TState state) where TState : notnull => null;
        public bool IsEnabled(LogLevel logLevel) => logLevel == level;

        public void Log<TState>(LogLevel logLevel, EventId eventId, TState state, Exception? exception,
            Func<TState, Exception?, string> formatter)
        {
            if (logLevel == level && formatter(state, exception).Contains(marker, StringComparison.Ordinal))
            {
                ResponseReady.TrySetResult();
                Resume.Task.WaitAsync(cancellationToken).GetAwaiter().GetResult();
            }
        }
    }

    private sealed record EditView(string Version, string CsrfToken);
    private sealed record WordView(string Version, bool CanEdit, string CsrfToken, WordParagraph[] Paragraphs);
    private sealed record WordParagraph(int? Source, string Style, string Align, WordRun[] Runs, bool ReadOnly);
    private sealed record WordRun(string Text, bool Bold = false, bool Italic = false, bool Underline = false, bool Strike = false);
}
