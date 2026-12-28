using System.Net;
using System.Net.Http.Json;
using CellBridge.AspNetCore;
using CellBridge.Editors.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.WebDemo;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.WebDemo.Tests;

public sealed partial class StandaloneEditorTests
{
    [Theory]
    [InlineData("word")]
    [InlineData("workbooks")]
    [InlineData("slides")]
    public async Task RevisionReviewRecordsSuggestionsAndApprovalWithoutWritingPackages(string route)
    {
        using var directory = new ReviewTestDirectory();
        await using var app = await StartAsync(configureHost: builder => ConfigureDiscussionHost(builder, directory, true));
        using var owner = CreateClient(app, Owner);
        using var reviewer = CreateClient(app, Reviewer);
        using var writer = CreateClient(app, Writer);
        var documents = app.Services.GetRequiredService<CellBridgeDocumentService>();
        var sample = Samples.Single(sample => sample.Route == route);
        var bytes = route == "slides" ? SlidesTestDeck.CreateWithContent() : sample.CreateDocument();
        var id = await SeedAsync(documents, sample.DocumentName, bytes);
        await GrantDiscussionAccess(documents, id, Reviewer, DocumentAccess.Read);
        await GrantDiscussionAccess(documents, id, Writer, DocumentAccess.Read | DocumentAccess.Write);
        var path = $"{EditorRoot}/api/{route}/{id:D}";
        var ownerDoc = await OpenDiscussionAsync(owner, path);
        var readerDoc = await OpenDiscussionAsync(reviewer, path);
        var writerDoc = await OpenDiscussionAsync(writer, path);
        Assert.False(readerDoc.CanWrite);
        object anchor = route switch
        {
            "word" => new { paragraph = 0 },
            "workbooks" => new { sheet = 0, row = 1, column = 2, endRow = 3, endColumn = 4 },
            _ => new { slide = 0, shape = 0 },
        };
        var documentVersion = ownerDoc.DocumentVersion;
        var view = await ownerDoc.SendAsync(new { action = "read" });
        var recipient = view.GetProperty("reviewRecipients").EnumerateArray()
            .Single(candidate => candidate.GetProperty("name").GetString() == "Reviewer Name").GetProperty("id").GetString();
        Assert.DoesNotContain(Reviewer, view.GetRawText());
        var start = new { action = "requestReview", version = 0, documentVersion, assignee = recipient };
        await readerDoc.SendAsync(start, HttpStatusCode.Forbidden);
        using var noCsrf = await SaveAsync(owner, ownerDoc.Endpoint, start, ownerDoc.Cookie);
        Assert.Equal(HttpStatusCode.BadRequest, noCsrf.StatusCode);
        var reviewId = (await ownerDoc.SendAsync(start)).GetProperty("review").GetGuid();
        var reviewRequest = Assert.Single((await readerDoc.SendAsync(new { action = "inbox" }))
            .GetProperty("notices").EnumerateArray());
        Assert.Equal("reviewRequest", reviewRequest.GetProperty("kind").GetString());
        Assert.Equal($"{EditorRoot}/{route}/{id:D}?review={reviewId:D}", reviewRequest.GetProperty("url").GetString());
        Assert.Empty((await writerDoc.SendAsync(new { action = "inbox" })).GetProperty("notices").EnumerateArray());

        var proposed = new { action = "propose", version = 1, documentVersion, anchor, text = "Please replace the selected content." };
        var thread = (await readerDoc.SendAsync(proposed)).GetProperty("thread").GetGuid();
        var dismiss = new { action = "dismissSuggestion", version = 2, documentVersion, thread };
        await readerDoc.SendAsync(dismiss, HttpStatusCode.Forbidden);
        await writerDoc.SendAsync(dismiss);
        var reply = new { action = "reply", version = 3, thread, text = "Follow-up discussion on the proposal." };
        await readerDoc.SendAsync(reply);
        var decision = new { action = "approve", version = 4, documentVersion, review = reviewId };
        await writerDoc.SendAsync(decision, HttpStatusCode.Forbidden);
        await ownerDoc.SendAsync(decision, HttpStatusCode.Forbidden);
        await readerDoc.SendAsync(new { decision.action, decision.version, decision.documentVersion, decision.review, subject = Writer },
            HttpStatusCode.BadRequest);
        await readerDoc.SendAsync(decision);
        await readerDoc.SendAsync(new { decision.action, version = 5, decision.documentVersion, decision.review },
            HttpStatusCode.Conflict);

        view = await ownerDoc.SendAsync(new { action = "read" });
        Assert.Equal("1", view.GetProperty("documentRevision").GetString());
        var review = Assert.Single(view.GetProperty("reviewRequests").EnumerateArray());
        Assert.Equal("approved", review.GetProperty("state").GetString());
        Assert.Equal("test-editor-account", review.GetProperty("decidedBy").GetString());
        Assert.False(review.GetProperty("canDecide").GetBoolean());
        var proposal = Assert.Single(view.GetProperty("threads").EnumerateArray());
        Assert.Equal(2, proposal.GetProperty("messages").GetArrayLength());
        var suggestion = proposal.GetProperty("suggestion");
        Assert.Equal("dismissed", suggestion.GetProperty("state").GetString());
        Assert.Equal("test-editor-account", suggestion.GetProperty("decidedBy").GetString());
        Assert.False(suggestion.GetProperty("obsolete").GetBoolean());
        Assert.Equal(bytes, await owner.GetByteArrayAsync(path + "/download?version=" + documentVersion));
        Assert.Equal(documentVersion, (await OpenDiscussionAsync(owner, path)).DocumentVersion);
    }

    [Fact]
    public async Task RevisionReviewBecomesObsoleteAfterSaveAndCanBeRequestedAgain()
    {
        using var directory = new ReviewTestDirectory();
        await using var app = await StartAsync("word", configureHost: builder => ConfigureDiscussionHost(builder, directory, true));
        using var owner = CreateClient(app, Owner);
        using var reviewer = CreateClient(app, Reviewer);
        var documents = app.Services.GetRequiredService<CellBridgeDocumentService>();
        var bytes = OfficeDocumentTemplates.CreateWordDocument();
        var id = await SeedAsync(documents, "Review rounds.docx", bytes);
        var otherId = await SeedAsync(documents, "Other review.docx", bytes);
        await GrantDiscussionAccess(documents, id, Reviewer, DocumentAccess.Read);
        await GrantDiscussionAccess(documents, otherId, Reviewer, DocumentAccess.Read);
        var path = $"{EditorRoot}/api/word/{id:D}";
        var editor = await OpenDiscussionAsync(owner, path);
        var reader = await OpenDiscussionAsync(reviewer, path);
        var other = await OpenDiscussionAsync(reviewer, $"{EditorRoot}/api/word/{otherId:D}");
        var firstVersion = editor.DocumentVersion;
        var request = new { action = "requestReview", version = 0, documentVersion = firstVersion };
        var first = (await editor.SendAsync(request)).GetProperty("review").GetGuid();
        var second = (await editor.SendAsync(request with { version = 1 })).GetProperty("review").GetGuid();
        var rounds = (await reader.SendAsync(new { action = "read" })).GetProperty("reviewRequests");
        Assert.False(rounds[0].GetProperty("superseded").GetBoolean());
        Assert.True(rounds[1].GetProperty("superseded").GetBoolean());
        await reader.SendAsync(new { action = "approve", version = 2, documentVersion = firstVersion, review = first },
            HttpStatusCode.Conflict);
        await other.SendAsync(new { action = "approve", version = 0, other.DocumentVersion, review = second },
            HttpStatusCode.NotFound);
        await reader.SendAsync(new { action = "requestChanges", version = 2, documentVersion = firstVersion, review = second });
        var proposal = new { action = "propose", version = 3, documentVersion = firstVersion, anchor = new { paragraph = 0 },
            text = "A proposed change" };
        var accepted = (await reader.SendAsync(proposal)).GetProperty("thread").GetGuid();
        await editor.SendAsync(new { action = "acceptSuggestion", version = 4, documentVersion = firstVersion, thread = accepted });
        Assert.Equal(bytes, await owner.GetByteArrayAsync(path + "/download?version=" + firstVersion));
        var pending = (await reader.SendAsync(proposal with { version = 5 })).GetProperty("thread").GetGuid();

        await SaveReviewWordAsync(owner, path, editor);
        var state = await reader.SendAsync(new { action = "read" });
        var current = Assert.IsType<string>(state.GetProperty("documentVersion").GetString());
        Assert.NotEqual(firstVersion, current);
        Assert.All(state.GetProperty("threads").EnumerateArray(), thread =>
            Assert.True(thread.GetProperty("suggestion").GetProperty("obsolete").GetBoolean()));
        var history = state.GetProperty("reviewRequests").EnumerateArray().ToArray();
        Assert.Equal("changesRequested", history[0].GetProperty("state").GetString());
        Assert.All(history, review => Assert.True(review.GetProperty("obsolete").GetBoolean()));
        await editor.SendAsync(new { action = "acceptSuggestion", version = 6, documentVersion = current, thread = pending },
            HttpStatusCode.Conflict);
        await reader.SendAsync(proposal with { version = 6 }, HttpStatusCode.Conflict);
        await editor.SendAsync(request with { version = 6 }, HttpStatusCode.Conflict);
        var next = (await editor.SendAsync(request with { version = 6, documentVersion = current })).GetProperty("review").GetGuid();
        await reader.SendAsync(new { action = "approve", version = 6, documentVersion = current, review = next },
            HttpStatusCode.Conflict);
        state = await reader.SendAsync(new { action = "read" });
        Assert.Equal("pending", state.GetProperty("reviewRequests")[0].GetProperty("state").GetString());
        Assert.True(state.GetProperty("reviewRequests")[0].GetProperty("canDecide").GetBoolean());
    }

    [Theory]
    [InlineData("newRevision", HttpStatusCode.Conflict)]
    [InlineData("revoke", HttpStatusCode.Forbidden)]
    [InlineData("delete", HttpStatusCode.NotFound)]
    public async Task ReviewCommitChecksCurrentAuthorityAndRevisionBeforePublication(string change, HttpStatusCode expected)
    {
        using var directory = new ReviewTestDirectory();
        await using var app = await StartAsync("word", configureHost: builder =>
        {
            ConfigureDiscussionHost(builder, directory, true);
            builder.Services.AddSingleton<FileEditorDiscussionStore>();
            builder.Services.AddSingleton<IEditorDiscussionStore, GatedDiscussionStore>();
        });
        using var owner = CreateClient(app, Owner);
        using var reviewer = CreateClient(app, Reviewer);
        var documents = app.Services.GetRequiredService<CellBridgeDocumentService>();
        var id = await SeedAsync(documents, "Concurrent review.docx", OfficeDocumentTemplates.CreateWordDocument());
        await GrantDiscussionAccess(documents, id, Reviewer, DocumentAccess.Read);
        var path = $"{EditorRoot}/api/word/{id:D}";
        var editor = await OpenDiscussionAsync(owner, path);
        var reader = await OpenDiscussionAsync(reviewer, path);
        var review = (await editor.SendAsync(new { action = "requestReview", version = 0, editor.DocumentVersion })).GetProperty("review").GetGuid();
        var store = Assert.IsType<GatedDiscussionStore>(app.Services.GetRequiredService<IEditorDiscussionStore>());
        var key = new EditorDiscussionKey(id, (await documents.GetDocumentMetadataAsync(id, DiscussionOwner)).LifecycleGeneration);
        store.Pause = true;
        var deciding = reader.SendRawAsync(new { action = "approve", version = 1, reader.DocumentVersion, review });
        await store.ReachedCommit.Task.WaitAsync(TimeSpan.FromSeconds(10));
        try
        {
            switch (change)
            {
                case "newRevision":
                    await SaveReviewWordAsync(owner, path, editor);
                    break;
                case "revoke":
                    await GrantDiscussionAccess(documents, id, Reviewer, DocumentAccess.None);
                    break;
                case "delete":
                    var head = await documents.GetDocumentMetadataAsync(id, DiscussionOwner);
                    Assert.Equal(DocumentDeletionStatus.Deleted,
                        await documents.DeleteDocumentAsync(id, head.LifecycleGeneration, head.StateVersion, DiscussionOwner));
                    break;
            }
        }
        finally { store.ContinueCommit.SetResult(); }
        using var result = await deciding;
        Assert.Equal(expected, result.StatusCode);
        var saved = Assert.IsType<EditorDiscussionSnapshot>(await store.ReadAsync(key, default));
        Assert.Equal(1, saved.Version);
        Assert.Null(Assert.Single(saved.ReviewRequests).Decision);
    }

    private static async Task SaveReviewWordAsync(HttpClient owner, string path, ReviewSession editor)
    {
        var word = (await owner.GetFromJsonAsync<WordView>(path))!;
        var paragraph = Assert.Single(word.Paragraphs);
        var edit = new { word.Version, paragraphs = new[] { paragraph with { Runs = [new("New saved revision")] } } };
        using var result = await SaveAsync(owner, path, edit, editor.Cookie, editor.Token);
        Assert.True(result.IsSuccessStatusCode, await result.Content.ReadAsStringAsync());
    }
}
