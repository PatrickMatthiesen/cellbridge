using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using System.Text.Json.Nodes;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserDocumentHistoryTests
{
    private const string Owner = "document-history-owner";
    private const string Png = "iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAAAAADRSSBWAAAAC0lEQVR42mOsZwAAAQQAgZPs07IAAAAASUVORK5CYII=";
    private static readonly CellBridgeActor OwnerActor = new(new(Owner, Owner, Owner), CanCreate: true);

    [Fact]
    public async Task SlidesRestoresNotesAndObjectsAcrossInterleavedTextSaves()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var head = Assert.IsType<DocumentHead>(await fixture.Service.CreateAsync("/shared/History.pptx",
            SlidesTestDeck.CreateWithContent(), OwnerActor));
        var path = $"/api/slides/{head.ResourceId:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.False(initial.TryGetProperty("history", out _));
        var original = await DownloadAsync(owner, path, initial);

        var slideId = initial.GetProperty("deck").GetProperty("slides")[0].GetProperty("slideId").GetUInt32();
        var notes = await SaveAsync(owner, path, initial, new
        {
            version = Version(initial), edit = new { kind = "slideNotes", slide = 0, slideId, text = "Speaker notes" },
        });
        Assert.Equal("Speaker notes", Field(notes.GetProperty("deck").GetProperty("slides")[0].GetProperty("notes"), "text"));
        var text = await SaveTextAsync(notes, "Interleaved title");
        Assert.NotEqual(History(notes), History(text));
        await RejectAsync(owner, path, text, Restore(text, History(text)), HttpStatusCode.UnprocessableEntity, "proof");
        var withText = await DownloadAsync(owner, path, text);

        var shape = await SaveAsync(owner, path, text, new
        {
            version = Version(text), history = History(text),
            edit = new { kind = "insertShape", slide = 0, type = "rect", text = "New shape" },
        });
        Assert.Contains("New shape", shape.GetRawText());
        var withShape = await DownloadAsync(owner, path, shape);

        var undoShape = await SaveAsync(owner, path, shape, Restore(shape, History(shape)), Field(shape, "imageDigest"));
        Assert.Equal(withText, await DownloadAsync(owner, path, undoShape));
        Assert.Equal(Field(text, "mergeScope"), Field(undoShape, "mergeScope"));
        Assert.Equal(Field(shape, "imageDigest"), Field(undoShape, "imageDigest"));
        Assert.True(undoShape.GetProperty("imagesReused").GetBoolean());
        Assert.False(undoShape.GetProperty("deck").TryGetProperty("images", out _));

        var undoText = await SaveTextAsync(undoShape, "Original title");
        var beforeUndoNotes = await DownloadAsync(owner, path, undoText);
        var undoNotes = await SaveAsync(owner, path, undoText, Restore(undoText, History(notes)));
        Assert.Equal(original, await DownloadAsync(owner, path, undoNotes));

        var redoNotes = await SaveAsync(owner, path, undoNotes, Restore(undoNotes, History(undoNotes)));
        Assert.Equal(beforeUndoNotes, await DownloadAsync(owner, path, redoNotes));
        var redoText = await SaveTextAsync(redoNotes, "Interleaved title");
        var redoShape = await SaveAsync(owner, path, redoText, Restore(redoText, History(undoShape)));
        Assert.Equal(withShape, await DownloadAsync(owner, path, redoShape));
        Assert.Equal(Field(shape, "mergeScope"), Field(redoShape, "mergeScope"));
        Assert.NotEqual(Version(shape), Version(redoShape));
        Assert.False(redoShape.TryGetProperty("historyReset", out _));

        Task<JsonElement> SaveTextAsync(JsonElement view, string value) =>
            SaveAsync(owner, path, view, new
            {
                version = Version(view), history = History(view),
                changes = new[] { new { slide = 0, shape = SlidesTestDeck.TextShapeId, paragraph = 0, text = value } },
            });
    }

    [Fact]
    public async Task WordRestoresTableEditsAndPictureInsertsAcrossParagraphSaves()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "History.docx", "docx");
        var path = $"/api/word/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var inserted = await InsertAsync(owner, path, initial, word: true);
        var blocks = inserted.GetProperty("layout").GetProperty("blocks").EnumerateArray().ToArray();
        var source = Array.FindIndex(blocks, block => block.GetProperty("table").ValueKind == JsonValueKind.Object);
        Assert.True(source >= 0);
        var tableBlock = blocks[source];
        var tableParagraph = tableBlock.GetProperty("table").GetProperty("rows")[0].GetProperty("cells")[0]
            .GetProperty("paragraphs")[0].GetProperty("tableParagraph").GetInt32();
        var withTable = await DownloadAsync(owner, path, inserted);

        var edited = await SaveAsync(owner, path, inserted, new
        {
            version = Version(inserted), history = History(inserted),
            objectEdit = new { source, tableParagraph, text = "Table text" },
        });
        Assert.Contains("Table text", edited.GetRawText());
        var text = await SaveWordTextAsync(owner, path, edited, "Interleaved text");
        await RejectAsync(owner, path, text, Restore(text, History(text)), HttpStatusCode.UnprocessableEntity, "proof");
        var withText = await DownloadAsync(owner, path, text);

        var picture = await SaveAsync(owner, path, text, new
        {
            version = Version(text), history = History(text),
            pictureInsert = new { source = -1, data = Png, alt = "Site plan", width = 120, height = 60 },
        });
        var withPicture = await DownloadAsync(owner, path, picture);
        var undoPicture = await SaveAsync(owner, path, picture, Restore(picture, History(picture)), Field(picture, "imageDigest"));
        Assert.Equal(withText, await DownloadAsync(owner, path, undoPicture));
        Assert.False(undoPicture.GetProperty("imagesReused").GetBoolean());
        Assert.Equal(JsonValueKind.Null, undoPicture.GetProperty("imageDigest").ValueKind);
        Assert.Equal(Field(text, "mergeScope"), Field(undoPicture, "mergeScope"));

        var undoText = await SaveWordTextAsync(owner, path, undoPicture, "");
        var beforeUndoTableText = await DownloadAsync(owner, path, undoText);
        var undoTableText = await SaveAsync(owner, path, undoText, Restore(undoText, History(edited)));
        Assert.Equal(withTable, await DownloadAsync(owner, path, undoTableText));

        var redoTableText = await SaveAsync(owner, path, undoTableText, Restore(undoTableText, History(undoTableText)));
        Assert.Equal(beforeUndoTableText, await DownloadAsync(owner, path, redoTableText));
        var redoText = await SaveWordTextAsync(owner, path, redoTableText, "Interleaved text");
        var redoPicture = await SaveAsync(owner, path, redoText, Restore(redoText, History(undoPicture)));
        Assert.Equal(withPicture, await DownloadAsync(owner, path, redoPicture));
        Assert.Equal(Field(picture, "imageDigest"), Field(redoPicture, "imageDigest"));
        Assert.Equal(Field(picture, "mergeScope"), Field(redoPicture, "mergeScope"));
        Assert.False((await owner.GetFromJsonAsync<JsonElement>(path)).TryGetProperty("history", out _));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task RestoreRequiresAnUnambiguousRequestAndTheCurrentResourceAndActorChain(bool word)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        using var peer = await fixture.SignInAsync(Owner);
        const string guestSubject = "document-history-guest";
        using var guest = await fixture.SignInAsync(guestSubject);
        var (section, extension) = word ? ("word", "docx") : ("slides", "pptx");
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, $"History.{extension}", extension);
        var path = $"/api/{section}/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var saved = await InsertAsync(owner, path, initial, word);
        var version = Version(saved);
        var history = History(saved);
        var savedBytes = await DownloadAsync(owner, path, saved);

        object mixed = word
            ? new { version, history, restore = history, tableEdit = new { kind = "insert", source = -1 } }
            : new { version, history, restore = history, edit = new { kind = "insertShape", slide = 0, type = "rect" } };
        await RejectAsync(owner, path, saved, mixed, HttpStatusCode.BadRequest, "restore");
        await RejectAsync(owner, path, saved, new { version, history, restore = history, revision = 1 },
            HttpStatusCode.BadRequest, "restore");
        await RejectAsync(owner, path, saved, new { version, history, restore = 1 },
            HttpStatusCode.UnprocessableEntity, "proof");
        var tampered = (history[0] == 'A' ? "B" : "A") + history[1..];
        await RejectAsync(owner, path, saved, Restore(saved, tampered), HttpStatusCode.UnprocessableEntity, "proof");
        await RejectAsync(owner, path, saved, Restore(saved, history), HttpStatusCode.BadRequest, "request token",
            antiforgery: false);

        var head = await fixture.Service.GetDocumentMetadataAsync(id, OwnerActor);
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await fixture.Service.SetRecipientGrantAsync(id,
            head.LifecycleGeneration, head.AuthorityGeneration, OwnerActor, new(guestSubject, guestSubject, guestSubject),
            DocumentAccess.Read | DocumentAccess.Write));
        var guestView = await guest.GetFromJsonAsync<JsonElement>(path);
        Assert.True(guestView.GetProperty("canWrite").GetBoolean());
        await RejectAsync(guest, path, guestView, new { version = Version(guestView), history, restore = history },
            HttpStatusCode.UnprocessableEntity, "proof");

        var other = Assert.IsType<DocumentHead>(await fixture.Service.CreateAsync($"/shared/Other.{extension}",
            savedBytes, OwnerActor));
        var otherPath = $"/api/{section}/{other.ResourceId:D}";
        var otherView = await owner.GetFromJsonAsync<JsonElement>(otherPath);
        var otherSaved = await InsertAsync(owner, otherPath, otherView, word);
        await RejectAsync(owner, otherPath, otherSaved, Restore(otherSaved, history), HttpStatusCode.UnprocessableEntity, "proof");
        Assert.Equal(savedBytes, await DownloadAsync(owner, path, saved));

        var peerView = await peer.GetFromJsonAsync<JsonElement>(path);
        var peerSave = await InsertAsync(peer, path, peerView, word);
        await RejectAsync(owner, path, saved, Restore(saved, history), HttpStatusCode.Conflict, "changed");
        var peerBytes = await DownloadAsync(peer, path, peerSave);
        var ownerView = await owner.GetFromJsonAsync<JsonElement>(path);
        await RejectAsync(owner, path, ownerView, new { version = Version(ownerView), history, restore = history },
            HttpStatusCode.Conflict, "history");
        await RejectAsync(peer, path, peerSave, Restore(peerSave, history), HttpStatusCode.Conflict, "history");
        Assert.Equal(peerBytes, await DownloadAsync(owner, path, ownerView));

        var restarted = await InsertAsync(owner, path, ownerView, word, history);
        Assert.True(restarted.GetProperty("historyReset").GetBoolean());
        var undo = await SaveAsync(owner, path, restarted, Restore(restarted, History(restarted)));
        Assert.Equal(peerBytes, await DownloadAsync(owner, path, undo));
    }

    [Fact]
    public async Task WordReviewCanBeUndoneAlongsideObjectsAndRevisionsRejectRestoreCommands()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        var (id, _) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Review.docx", "docx");
        var path = $"/api/word/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var seeded = await SaveWordTextAsync(owner, path, initial, "Review target");
        Assert.False(seeded.TryGetProperty("history", out _));
        var paragraphBytes = await DownloadAsync(owner, path, seeded);
        var saved = await InsertAsync(owner, path, seeded, word: true);
        var tableBytes = await DownloadAsync(owner, path, saved);
        var history = History(saved);
        var review = new { kind = "comment", source = 0, start = 0, length = 6, text = "Check this" };
        await RejectAsync(owner, path, saved, new { version = Version(saved), history, restore = history, review },
            HttpStatusCode.BadRequest, "restore");
        await RejectAsync(owner, path + "/revisions", saved, Restore(saved, history), HttpStatusCode.BadRequest, "invalid JSON");

        var reviewed = await SaveAsync(owner, path, saved, new { version = Version(saved), history, review });
        Assert.False(reviewed.TryGetProperty("historyReset", out _));
        Assert.Equal("Check this", Field(Assert.Single(reviewed.GetProperty("comments").EnumerateArray()), "text"));
        await RejectAsync(owner, path, reviewed, new { version = Version(reviewed), history, restore = history },
            HttpStatusCode.Conflict, "history");
        var reviewedBytes = await DownloadAsync(owner, path, reviewed);
        var noComment = await SaveAsync(owner, path, reviewed, Restore(reviewed, History(reviewed)));
        Assert.Equal(tableBytes, await DownloadAsync(owner, path, noComment));
        var noTable = await SaveAsync(owner, path, noComment, Restore(noComment, history));
        Assert.Equal(paragraphBytes, await DownloadAsync(owner, path, noTable));
        var withTable = await SaveAsync(owner, path, noTable, Restore(noTable, History(noTable)));
        Assert.Equal(tableBytes, await DownloadAsync(owner, path, withTable));
        var restored = await SaveAsync(owner, path, withTable, Restore(withTable, History(noComment)));
        Assert.Equal(reviewedBytes, await DownloadAsync(owner, path, restored));
    }

    [Fact]
    public async Task SlidesHistoryCannotCrossAReboundTenant()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync(
            services => services.AddSingleton<IDocumentAuthorizationProvider>(new AllowDocumentAuthority()), enableOfficeRealTime: false);
        using var owner = await fixture.SignInAsync(Owner);
        var id = Guid.NewGuid();
        await fixture.Service.ImportExternalAsync(id, "/shared/History.pptx", SlidesTestDeck.CreateWithContent(),
            new("first-tenant", "workspace"), OwnerActor.Identity, OwnerActor);
        var path = $"/api/slides/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var saved = await InsertAsync(owner, path, initial, word: false);
        var head = await fixture.Service.GetDocumentMetadataAsync(id, OwnerActor);
        Assert.True(await fixture.Service.BindExternalAuthorizationAsync(id, head.StateVersion,
            head.Security.AuthorizationPolicy, new("second-tenant", "workspace")));
        var rebound = await owner.GetFromJsonAsync<JsonElement>(path);
        Assert.Equal(Version(saved), Version(rebound));

        var history = History(saved);
        await RejectAsync(owner, path, rebound, new { version = Version(rebound), history, restore = history },
            HttpStatusCode.UnprocessableEntity, "proof");
        Assert.Equal(Version(saved), Version(await owner.GetFromJsonAsync<JsonElement>(path)));
    }

    private static Task<JsonElement> InsertAsync(HttpClient client, string path, JsonElement view, bool word, string? history = null)
    {
        var version = Version(view);
        if (word)
        {
            var tableEdit = new { kind = "insert", source = -1, rows = 1, columns = 1 };
            return SaveAsync(client, path, view, history is null ? new { version, tableEdit } : new { version, history, tableEdit });
        }

        var edit = new { kind = "insertShape", slide = 0, type = "rect" };
        return SaveAsync(client, path, view, history is null ? new { version, edit } : new { version, history, edit });
    }

    private static Task<JsonElement> SaveWordTextAsync(HttpClient client, string path, JsonElement view, string text)
    {
        var version = Version(view);
        var paragraphs = JsonNode.Parse(view.GetProperty("paragraphs").GetRawText())!.AsArray();
        paragraphs[0]!["runs"] = new JsonArray(new JsonObject { ["text"] = text });
        return SaveAsync(client, path, view, view.TryGetProperty("history", out var history)
            ? new { version, paragraphs, history }
            : new { version, paragraphs });
    }

    private static object Restore(JsonElement current, string target) =>
        new { version = Version(current), history = History(current), restore = target };

    private static Task<byte[]> DownloadAsync(HttpClient client, string path, JsonElement view) =>
        client.GetByteArrayAsync($"{path}/download?version={Version(view)}");

    private static async Task<JsonElement> SaveAsync(HttpClient client, string path, JsonElement view, object body,
        string? digest = null)
    {
        using var response = await PostAsync(client, path, view, body, antiforgery: true, digest);
        var result = await response.Content.ReadFromJsonAsync<JsonElement>();
        Assert.True(response.StatusCode == HttpStatusCode.OK, result.GetRawText());
        return result;
    }

    private static async Task RejectAsync(HttpClient client, string path, JsonElement view, object body,
        HttpStatusCode status, string message, bool antiforgery = true)
    {
        using var response = await PostAsync(client, path, view, body, antiforgery);
        Assert.Equal(status, response.StatusCode);
        Assert.Contains(message, Field(await response.Content.ReadFromJsonAsync<JsonElement>(), "error"));
    }

    private static async Task<HttpResponseMessage> PostAsync(HttpClient client, string path, JsonElement view, object body,
        bool antiforgery, string? digest = null)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(body) };
        if (antiforgery) request.Headers.Add(AuthenticationServices.AntiforgeryHeader, Field(view, "csrfToken"));
        if (digest is not null) request.Headers.Add("X-CellBridge-Image-Digest", digest);
        return await client.SendAsync(request);
    }

    private static string History(JsonElement view) => Field(view, "history");

    private static string Version(JsonElement view) => Field(view, "version");

    private static string Field(JsonElement view, string property) => Assert.IsType<string>(view.GetProperty(property).GetString());

    private sealed class AllowDocumentAuthority : IDocumentAuthorizationProvider
    {
        public string PolicyDomain => "test:document-history";

        public ValueTask<DocumentAuthorizationDecision> AuthorizeAsync(DocumentAuthorizationRequest request,
            CancellationToken cancellationToken = default)
        {
            var now = DateTimeOffset.UtcNow;
            return ValueTask.FromResult(new DocumentAuthorizationDecision(true, now, now.AddMinutes(1)));
        }
    }
}
