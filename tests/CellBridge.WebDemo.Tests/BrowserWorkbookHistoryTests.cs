using System.Collections.Concurrent;
using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.Storage.Tests;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserWorkbookHistoryTests
{
    private const string Owner = "history-owner";
    private static readonly CellBridgeActor OwnerActor = new(new(Owner, Owner, Owner), CanCreate: true);

    [Fact]
    public async Task UndoAndRedoOpenOnlyTheSelectedHistoricalPackage()
    {
        var content = new InMemoryContentStore();
        var repository = new PackageReadRepository(new InMemoryDocumentRepository(content));
        await using var fixture = await BrowserEditorFixture.StartAsync(services =>
            services.AddSingleton(new StorageProvider(repository, content)), enableOfficeRealTime: false);
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, "History.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var initialHead = await fixture.Service.GetDocumentMetadataAsync(id, OwnerActor);
        var initialBytes = await owner.GetByteArrayAsync(download);

        var edited = await SaveAsync(owner, path, initial, new
        {
            version = Field(initial, "version"),
            edit = new { kind = "addSheet", sheet = "Sheet1", range = "A1", name = "Notes" },
        });
        var editedHead = await fixture.Service.GetDocumentMetadataAsync(id, OwnerActor);
        var editedBytes = await owner.GetByteArrayAsync(download);

        repository.PackageReads.Clear();
        var undone = await SaveAsync(owner, path, edited, Restore(edited, History(edited)));
        Assert.Equal(initialHead.Package.Root.StorageIndex, Assert.Single(repository.PackageReads));
        Assert.Equal(initialBytes, await owner.GetByteArrayAsync(download));

        repository.PackageReads.Clear();
        var redone = await SaveAsync(owner, path, undone, Restore(undone, History(undone)));
        Assert.Equal(editedHead.Package.Root.StorageIndex, Assert.Single(repository.PackageReads));
        Assert.Equal(editedBytes, await owner.GetByteArrayAsync(download));
        Assert.NotEqual(Field(edited, "version"), Field(redone, "version"));
    }

    [Fact]
    public async Task RestoresExactWorkbookRevisionsAcrossStructureAndCellUndoAndRedo()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, "History.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.False(initial.TryGetProperty("history", out _));
        var seeded = await SaveCellAsync(owner, path, initial, "A1", "original");
        Assert.False(seeded.TryGetProperty("history", out _));
        Assert.False(seeded.TryGetProperty("historyReset", out _));
        var seededBytes = await owner.GetByteArrayAsync(download);

        var row = await EditAsync(owner, path, seeded, "insertRow");
        Assert.Contains(row.GetProperty("sheets")[0].GetProperty("cells").EnumerateArray(),
            cell => Field(cell, "address") == "A2" && Field(cell, "value") == "original");
        var cellSave = await SaveCellAsync(owner, path, row, "B2", "interleaved", History(row));
        Assert.NotEqual(History(row), History(cellSave));
        Assert.False(cellSave.TryGetProperty("historyReset", out _));
        await AssertRejectedAsync(owner, path, cellSave, Restore(cellSave, History(cellSave)),
            HttpStatusCode.UnprocessableEntity, "proof");
        var interleavedBytes = await owner.GetByteArrayAsync(download);

        var column = await EditAsync(owner, path, cellSave, "insertColumn", History(cellSave));
        var columnBytes = await owner.GetByteArrayAsync(download);
        var undoColumn = await SaveAsync(owner, path, column, Restore(column, History(column)));
        Assert.Equal(interleavedBytes, await owner.GetByteArrayAsync(download));
        Assert.Equal(Field(cellSave, "mergeScope"), Field(undoColumn, "mergeScope"));

        var undoCell = await SaveCellAsync(owner, path, undoColumn, "B2", "", History(undoColumn));
        var undoCellBytes = await owner.GetByteArrayAsync(download);
        var undoRow = await SaveAsync(owner, path, undoCell, Restore(undoCell, History(row)));
        Assert.Equal(seededBytes, await owner.GetByteArrayAsync(download));

        var redoRow = await SaveAsync(owner, path, undoRow, Restore(undoRow, History(undoRow)));
        Assert.Equal(undoCellBytes, await owner.GetByteArrayAsync(download));
        var redoCell = await SaveCellAsync(owner, path, redoRow, "B2", "interleaved", History(redoRow));
        var redoColumn = await SaveAsync(owner, path, redoCell, Restore(redoCell, History(undoColumn)));
        Assert.Equal(columnBytes, await owner.GetByteArrayAsync(download));
        Assert.NotEqual(Field(column, "version"), Field(redoColumn, "version"));
        Assert.Equal(Field(column, "mergeScope"), Field(redoColumn, "mergeScope"));
        Assert.False(redoColumn.TryGetProperty("historyReset", out _));
        var reopened = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.False(reopened.TryGetProperty("history", out _));
        Assert.Equal(Field(redoColumn, "version"), Field(reopened, "version"));
    }

    [Fact]
    public async Task RestoresExactWorkbookRevisionsAcrossWorksheetMovesAndCopies()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Tab history.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        await AssertRejectedAsync(owner, path, initial, new
        {
            version = Field(initial, "version"),
            edit = new { kind = "duplicateSheet", sheet = "Sheet1", range = "A1", name = "Sheet1" },
        }, HttpStatusCode.UnprocessableEntity, "name is invalid or already in use");
        var added = await SaveAsync(owner, path, initial, new
        {
            version = Field(initial, "version"),
            edit = new { kind = "addSheet", sheet = "Sheet1", range = "A1", name = "Notes" },
        });
        var addedBytes = await owner.GetByteArrayAsync(download);
        var moved = await SaveAsync(owner, path, added, new
        {
            version = Field(added, "version"), history = History(added),
            edit = new { kind = "moveSheet", sheet = "Sheet1", range = "A1", type = "right" },
        });
        Assert.Equal(["Notes", "Sheet1"], moved.GetProperty("sheets").EnumerateArray().Select(sheet => Field(sheet, "name")));
        var movedBytes = await owner.GetByteArrayAsync(download);
        var copied = await SaveAsync(owner, path, moved, new
        {
            version = Field(moved, "version"), history = History(moved),
            edit = new { kind = "duplicateSheet", sheet = "Notes", range = "A1", name = "Copy" },
        });
        Assert.Equal(["Notes", "Copy", "Sheet1"],
            copied.GetProperty("sheets").EnumerateArray().Select(sheet => Field(sheet, "name")));
        var copiedBytes = await owner.GetByteArrayAsync(download);

        var undoCopy = await SaveAsync(owner, path, copied, Restore(copied, History(copied)));
        Assert.Equal(movedBytes, await owner.GetByteArrayAsync(download));
        var undoMove = await SaveAsync(owner, path, undoCopy, Restore(undoCopy, History(moved)));
        Assert.Equal(addedBytes, await owner.GetByteArrayAsync(download));
        var redoMove = await SaveAsync(owner, path, undoMove, Restore(undoMove, History(undoMove)));
        Assert.Equal(movedBytes, await owner.GetByteArrayAsync(download));
        await SaveAsync(owner, path, redoMove, Restore(redoMove, History(undoCopy)));
        Assert.Equal(copiedBytes, await owner.GetByteArrayAsync(download));
    }

    [Fact]
    public async Task SameAccountPeerSaveBreaksContinuityAndStaleProofDoesNotBlockNormalSaves()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        using var peer = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "History.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var row = await EditAsync(owner, path, initial, "insertRow");
        var peerView = await peer.GetFromJsonAsync<JsonElement>(path);
        var peerSave = await EditAsync(peer, path, peerView, "insertColumn");

        await AssertRejectedAsync(owner, path, row, Restore(row, History(row)), HttpStatusCode.Conflict, "changed");
        var ownerView = await owner.GetFromJsonAsync<JsonElement>(path);
        await AssertRejectedAsync(owner, path, ownerView, new
        {
            version = Field(ownerView, "version"), history = History(row), restore = History(row),
        }, HttpStatusCode.Conflict, "history");
        await AssertRejectedAsync(peer, path, peerSave, Restore(peerSave, History(row)), HttpStatusCode.Conflict, "history");

        var recovered = await SaveCellAsync(owner, path, ownerView, "C3", "saved after a conflict", History(row));
        Assert.True(recovered.GetProperty("historyReset").GetBoolean());
        Assert.False(recovered.TryGetProperty("history", out _));
        Assert.Contains("saved after a conflict", recovered.GetRawText());

        var restarted = await EditAsync(owner, path, recovered, "insertRow", "invalid proof");
        Assert.True(restarted.GetProperty("historyReset").GetBoolean());
        var undo = await SaveAsync(owner, path, restarted, Restore(restarted, History(restarted)));
        Assert.Contains("saved after a conflict", undo.GetRawText());
    }

    [Fact]
    public async Task RejectsTamperedProofsAndProofsForAnotherWorkbookOrSubject()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        const string guestSubject = "history-guest";
        using var guest = await fixture.SignInAsync(guestSubject);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, "History.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var row = await EditAsync(owner, path, initial, "insertRow");
        var savedBytes = await owner.GetByteArrayAsync(download);

        var proof = History(row);
        var tampered = (proof[0] == 'A' ? "B" : "A") + proof[1..];
        await AssertRejectedAsync(owner, path, row, Restore(row, tampered), HttpStatusCode.UnprocessableEntity, "proof");

        var head = await fixture.Service.GetDocumentMetadataAsync(id, OwnerActor);
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await fixture.Service.SetRecipientGrantAsync(id,
            head.LifecycleGeneration, head.AuthorityGeneration, OwnerActor, new(guestSubject, guestSubject, guestSubject),
            DocumentAccess.Read | DocumentAccess.Write));
        var guestView = await guest.GetFromJsonAsync<JsonElement>(path);
        await AssertRejectedAsync(guest, path, guestView, new
        {
            version = Field(guestView, "version"), history = proof, restore = proof,
        }, HttpStatusCode.UnprocessableEntity, "proof");
        Assert.Equal(savedBytes, await owner.GetByteArrayAsync(download));

        var other = Assert.IsType<DocumentHead>(await fixture.Service.CreateAsync("/shared/Other.xlsx",
            OfficeDocumentTemplates.CreateExcelWorkbook(), OwnerActor));
        var otherPath = $"/api/workbooks/{other.ResourceId:D}";
        var otherView = await owner.GetFromJsonAsync<JsonElement>(otherPath);
        var otherRow = await EditAsync(owner, otherPath, otherView, "insertRow");
        await AssertRejectedAsync(owner, otherPath, otherRow, Restore(otherRow, proof),
            HttpStatusCode.UnprocessableEntity, "proof");
    }

    [Fact]
    public async Task ReturnsGoneWhenRetentionHasRemovedTheRestoreSource()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync(services =>
        {
            var limits = new StorageLimits { MaxHistoryRevisions = 2, RetainLatestRevisions = 2 };
            var content = new InMemoryContentStore();
            services.AddSingleton(new StorageProvider(new InMemoryDocumentRepository(content, limits), content, limits));
        }, enableOfficeRealTime: false);
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, "History.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var row = await EditAsync(owner, path, initial, "insertRow");
        var changed = await SaveCellAsync(owner, path, row, "A2", "retained", History(row));
        var savedBytes = await owner.GetByteArrayAsync(download);

        await AssertRejectedAsync(owner, path, changed, Restore(changed, History(row)), HttpStatusCode.Gone, "no longer available");
        Assert.Equal(savedBytes, await owner.GetByteArrayAsync(download));
    }

    [Fact]
    public async Task RejectsAmbiguousRestoreRequestsAndProofsInPreview()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "History.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var row = await EditAsync(owner, path, initial, "insertRow");
        var version = Field(row, "version");
        var history = History(row);
        var changes = new[] { new { sheet = "Sheet1", address = "A1", value = "changed" } };
        var edit = new { kind = "insertRow", sheet = "Sheet1", range = "A1" };
        await AssertRejectedAsync(owner, path, row, new { version, history, restore = history, changes },
            HttpStatusCode.BadRequest, "restore");
        await AssertRejectedAsync(owner, path, row, new { version, history, restore = history, edit },
            HttpStatusCode.BadRequest, "restore");
        await AssertRejectedAsync(owner, path, row, new { version, history, restore = 1 },
            HttpStatusCode.UnprocessableEntity, "proof");
        await AssertRejectedAsync(owner, path + "/preview", row, new { version, history, changes },
            HttpStatusCode.BadRequest, "valid cell changes");
        await AssertRejectedAsync(owner, path + "/preview", row, new { version, restore = (string?)null, changes },
            HttpStatusCode.BadRequest, "valid cell changes");
        Assert.Equal(version, Field(await owner.GetFromJsonAsync<JsonElement>(path), "version"));
    }

    [Fact]
    public async Task SavesCellsAndDimensionsInOneRevisionAndResetsSizesWithEmptyChanges()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Dimensions.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var row = await EditAsync(owner, path, initial, "insertRow");
        var before = await fixture.Service.GetDocumentMetadataAsync(id, OwnerActor);
        var changes = new[] { new { sheet = "Sheet1", address = "B2", value = "saved with sizes" } };
        var dimensions = new[]
        {
            new { sheet = "Sheet1", axis = "row", index = 2, size = 27.5 },
            new { sheet = "Sheet1", axis = "column", index = 2, size = 30.25 },
        };
        var command = new { version = Field(row, "version"), history = History(row), changes, dimensions };
        var saved = await SaveAsync(owner, path, row, command);
        var after = await fixture.Service.GetDocumentMetadataAsync(id, OwnerActor);
        Assert.Equal(before.Package.RevisionNumber + 1, after.Package.RevisionNumber);
        Assert.NotEqual(History(row), History(saved));
        Assert.False(saved.TryGetProperty("historyReset", out _));
        Assert.Equal(Field(row, "mergeScope"), Field(saved, "mergeScope"));
        Assert.Contains("saved with sizes", saved.GetRawText());
        var layout = saved.GetProperty("sheets")[0].GetProperty("layout");
        Assert.Equal(27.5, layout.GetProperty("rowHeights").GetProperty("2").GetDouble());
        Assert.Equal(30.25, layout.GetProperty("columnWidths").GetProperty("2").GetDouble());
        await AssertRejectedAsync(owner, path, row, command, HttpStatusCode.Conflict, "changed");
        await AssertRejectedAsync(owner, path, saved, Restore(saved, History(saved)),
            HttpStatusCode.UnprocessableEntity, "proof");

        using var resized = new MemoryStream(await owner.GetByteArrayAsync(download));
        Assert.Equal(27.5, BrowserWorkbook.Read(resized)[0].Layout.RowHeights[2]);
        var reset = await SaveAsync(owner, path, saved, new
        {
            version = Field(saved, "version"), history = History(saved),
            changes = Array.Empty<object>(),
            dimensions = dimensions.Select(item => new { item.sheet, item.axis, item.index, size = (double?)null }),
        });
        Assert.Contains("saved with sizes", reset.GetRawText());
        var resetLayout = reset.GetProperty("sheets")[0].GetProperty("layout");
        Assert.False(resetLayout.GetProperty("rowHeights").TryGetProperty("2", out _));
        Assert.False(resetLayout.GetProperty("columnWidths").TryGetProperty("2", out _));
    }

    [Fact]
    public async Task RejectsInvalidDimensionBatchesWithoutSavingCellsOrDimensions()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Dimensions.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var version = Field(initial, "version");
        var original = await owner.GetByteArrayAsync(download);
        var changes = new[] { new { sheet = "Sheet1", address = "A1", value = "must not save" } };
        var valid = new { sheet = "Sheet1", axis = "row", index = 1, size = 20 };

        foreach (var invalid in new[]
        {
            """{"sheet":"Sheet1","axis":"row","index":2}""",
            """{"sheet":"Sheet1","axis":"row","index":2,"size":20,"hidden":true}""",
            """{"Sheet":"Sheet1","axis":"row","index":2,"size":20}""",
            """{"sheet":"Sheet1","axis":"row","index":"2","size":20}""",
            """{"sheet":"Sheet1","axis":"row","index":2.5,"size":20}""",
            """{"sheet":"Sheet1","axis":"row","index":10001,"size":20}""",
            """{"sheet":"Sheet1","axis":"column","index":0,"size":20}""",
            """{"sheet":"Sheet1","axis":"column","index":2,"size":0}""",
            """{"sheet":"Sheet1","axis":"column","index":2,"size":256}""",
            """{"sheet":"Sheet1","axis":"row","index":2,"size":409.5}""",
            """{"sheet":"Sheet1","axis":"row","index":2,"size":1e999}""",
            """{"sheet":"Sheet1","axis":"row","index":2,"size":"20"}""",
            """{"sheet":"Sheet1","axis":"rows","index":2,"size":20}""",
            "null",
        })
        {
            using var invalidItem = JsonDocument.Parse(invalid);
            await AssertRejectedAsync(owner, path, initial, new { version, changes, dimensions = new object[] { valid, invalidItem.RootElement } },
                HttpStatusCode.BadRequest, "invalid JSON");
        }
        await AssertRejectedAsync(owner, path, initial, new { version, dimensions = new[] { valid, valid } },
            HttpStatusCode.BadRequest, "invalid JSON");
        await AssertRejectedAsync(owner, path, initial, new
        {
            version,
            dimensions = Enumerable.Range(1, 1001).Select(index => new { valid.sheet, valid.axis, index, valid.size }),
        }, HttpStatusCode.BadRequest, "invalid JSON");
        await AssertRejectedAsync(owner, path, initial, new { version, changes, dimensions = (object?)null },
            HttpStatusCode.BadRequest, "invalid JSON");
        await AssertRejectedAsync(owner, path, initial, new { version, dimensions = Array.Empty<object>() },
            HttpStatusCode.BadRequest, "workbook version");
        await AssertRejectedAsync(owner, path, initial, new
        {
            version, dimensions = new[] { valid }, edit = new { kind = "insertRow", sheet = "Sheet1", range = "A1" },
        }, HttpStatusCode.BadRequest, "workbook version");
        await AssertRejectedAsync(owner, path, initial, new { version, dimensions = new[] { valid }, restore = "proof" },
            HttpStatusCode.BadRequest, "workbook version");
        await AssertRejectedAsync(owner, path + "/preview", initial, new { version, changes, dimensions = new[] { valid } },
            HttpStatusCode.BadRequest, "valid cell changes");
        var missingSheet = new { sheet = "Missing", valid.axis, valid.index, valid.size };
        await AssertRejectedAsync(owner, path, initial, new { version, changes, dimensions = new[] { valid, missingSheet } },
            HttpStatusCode.UnprocessableEntity, "visible worksheet");
        Assert.Equal(version, Field(await owner.GetFromJsonAsync<JsonElement>(path), "version"));
        Assert.Equal(original, await owner.GetByteArrayAsync(download));
    }

    [Fact]
    public async Task DimensionOnlySaveUsesWorkbookWritePermission()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        const string readerSubject = "dimension-reader";
        using var reader = await fixture.SignInAsync(readerSubject);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Dimensions.xlsx", "xlsx");
        var path = $"/api/workbooks/{id:D}";
        var head = await fixture.Service.GetDocumentMetadataAsync(id, OwnerActor);
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await fixture.Service.SetRecipientGrantAsync(id,
            head.LifecycleGeneration, head.AuthorityGeneration, OwnerActor,
            new(readerSubject, readerSubject, readerSubject), DocumentAccess.Read));
        var view = await reader.GetFromJsonAsync<JsonElement>(path);
        var dimensions = new[] { new { sheet = "Sheet1", axis = "column", index = 1, size = 255 } };
        var command = new { version = Field(view, "version"), dimensions };
        await AssertRejectedAsync(reader, path, view, command, HttpStatusCode.Forbidden, "permission");
        var ownerView = await owner.GetFromJsonAsync<JsonElement>(path);
        var saved = await SaveAsync(owner, path, ownerView, command);
        var layout = saved.GetProperty("sheets")[0].GetProperty("layout");
        Assert.Equal(255, layout.GetProperty("columnWidths").GetProperty("1").GetDouble());
        Assert.False(saved.TryGetProperty("history", out _));
    }

    private static Task<JsonElement> EditAsync(HttpClient client, string path, JsonElement view, string kind,
        string? history = null)
    {
        var version = Field(view, "version");
        var edit = new { kind, sheet = "Sheet1", range = "A1" };
        return SaveAsync(client, path, view, history is null ? new { version, edit } : new { version, edit, history });
    }

    private static Task<JsonElement> SaveCellAsync(HttpClient client, string path, JsonElement view, string address,
        string value, string? history = null)
    {
        var version = Field(view, "version");
        var changes = new[] { new { sheet = "Sheet1", address, value } };
        return SaveAsync(client, path, view, history is null ? new { version, changes } : new { version, changes, history });
    }

    private static object Restore(JsonElement current, string target) =>
        new { version = Field(current, "version"), history = History(current), restore = target };

    private static async Task<JsonElement> SaveAsync(HttpClient client, string path, JsonElement view, object command)
    {
        using var response = await PostAsync(client, path, view, command);
        var body = await response.Content.ReadFromJsonAsync<JsonElement>();
        Assert.True(response.StatusCode == HttpStatusCode.OK, body.GetRawText());
        return body;
    }

    private static async Task AssertRejectedAsync(HttpClient client, string path, JsonElement view, object command,
        HttpStatusCode status, string message)
    {
        using var response = await PostAsync(client, path, view, command);
        Assert.Equal(status, response.StatusCode);
        Assert.Contains(message, Field(await response.Content.ReadFromJsonAsync<JsonElement>(), "error"));
    }

    private static async Task<HttpResponseMessage> PostAsync(HttpClient client, string path, JsonElement view, object command)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(command) };
        request.Headers.Add(AuthenticationServices.AntiforgeryHeader, Field(view, "csrfToken"));
        return await client.SendAsync(request);
    }

    private static string History(JsonElement view) => Field(view, "history");

    private static string Field(JsonElement view, string property) => Assert.IsType<string>(view.GetProperty(property).GetString());

    private sealed class PackageReadRepository(IDocumentRepository inner) : RepositoryTestProxy(inner)
    {
        public ConcurrentQueue<ExtendedId> PackageReads { get; } = new();

        public override ValueTask<PartitionRead?> ReadPartitionAsync(Guid id, PartitionReadRequest request,
            CancellationToken ct = default)
        {
            // The package reader selects bindings by immutable storage index. The coauthor query selects by cell.
            if (request is { PartitionKind: 0, IncludeBindings: true, StorageIndex: { } index })
                PackageReads.Enqueue(index);
            return base.ReadPartitionAsync(id, request, ct);
        }
    }
}
