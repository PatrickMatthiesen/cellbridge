using System.Net;
using System.Net.Http.Json;
using System.Text.Json.Serialization;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using static CellBridge.WebDemo.Tests.WordReviewDocument;

namespace CellBridge.WebDemo.Tests;

public sealed class NativeReviewTests
{
    private const string Owner = "native-review-owner";
    private const string Reader = "native-review-reader";
    private const string CsrfHeader = "X-CellBridge-CSRF";

    [Fact]
    public async Task DecisionsUseTheCurrentVersionAndPreserveAdjacentChangesInTheDownload()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        using var original = Create("""
            <w:p><w:r><w:t>Heading</w:t></w:r></w:p>
            <w:p>
              <w:r><w:t xml:space="preserve">Keep </w:t></w:r>
              <w:ins w:id="8" w:author="Desktop Editor" w:date="2026-12-01T10:00:00Z">
                <w:r><w:rPr><w:b/></w:rPr><w:t>fresh</w:t></w:r>
              </w:ins>
              <w:del w:id="9" w:author="Second Editor" w:date="2026-12-01T10:01:00Z">
                <w:r><w:rPr><w:i/></w:rPr><w:delText xml:space="preserve"> draft</w:delText></w:r>
              </w:del>
              <w:ins w:id="10" w:author="Third Editor" w:date="2026-12-01T10:02:00Z">
                <w:r><w:t xml:space="preserve"> proposal</w:t></w:r>
              </w:ins>
              <w:r><w:t>.</w:t></w:r>
            </w:p>
            """);
        var (id, download) = await SeedAsync(fixture, "Decisions.docx", original);

        var before = await ReadAsync(owner, id);
        Assert.True(before.CanReview);
        Assert.Equal(3, before.Revisions.Length);
        var insertion = Assert.Single(before.Revisions, revision => revision.Text == "fresh");
        var deletion = Assert.Single(before.Revisions, revision => revision.Text == " draft");
        var adjacent = Assert.Single(before.Revisions, revision => revision.Text == " proposal");
        Assert.Equal(3, before.Revisions.Select(revision => revision.Id).Distinct().Count());
        Assert.Equal(new Revision(insertion.Id, 1, "insert", "fresh", "Desktop Editor", "2026-12-01T10:00:00Z", 5, 5, true), insertion);
        Assert.Equal(new Revision(deletion.Id, 1, "delete", " draft", "Second Editor", "2026-12-01T10:01:00Z", 10, 0, true), deletion);
        Assert.Equal(new Revision(adjacent.Id, 1, "insert", " proposal", "Third Editor", "2026-12-01T10:02:00Z", 10, 9, true), adjacent);

        using var acceptResponse = await PostAsync(owner, id, before.Version, insertion, "accept", before.CsrfToken);
        var accepted = await ReadViewAsync(acceptResponse);
        Assert.True(accepted.CanReview);
        Assert.NotEqual(before.Version, accepted.Version);
        Assert.Equal(2, accepted.Revisions.Length);
        Assert.Contains(deletion, accepted.Revisions);
        Assert.Contains(adjacent, accepted.Revisions);

        using var stale = await PostAsync(owner, id, before.Version, deletion, "reject", accepted.CsrfToken);
        await AssertStatusAsync(stale, HttpStatusCode.Conflict);
        var afterConflict = await ReadAsync(owner, id);
        Assert.Equal(accepted.Version, afterConflict.Version);
        Assert.Equal(accepted.Revisions, afterConflict.Revisions);

        using var rejectResponse = await PostAsync(owner, id, afterConflict.Version, deletion, "reject", afterConflict.CsrfToken);
        var rejected = await ReadViewAsync(rejectResponse);
        Assert.True(rejected.CanReview);
        Assert.NotEqual(accepted.Version, rejected.Version);
        Assert.Equal(adjacent with { Start = 16 }, Assert.Single(rejected.Revisions));

        using var freshClient = await fixture.SignInAsync(Owner);
        var reopened = await ReadAsync(freshClient, id);
        Assert.Equal(rejected.Version, reopened.Version);
        Assert.Equal(rejected.Revisions, reopened.Revisions);
        using var bytes = new MemoryStream(await freshClient.GetByteArrayAsync(download));
        using var document = WordprocessingDocument.Open(bytes, false);
        Assert.Collection(ReadBody(document).Elements<Paragraph>(),
            heading => Assert.Equal("Heading", heading.InnerText),
            paragraph =>
            {
                Assert.Equal("Keep fresh draft proposal.", paragraph.InnerText);
                Assert.NotNull(Assert.Single(paragraph.Elements<Run>(), run => run.InnerText == "fresh").RunProperties?.Bold);
                Assert.NotNull(Assert.Single(paragraph.Elements<Run>(), run => run.InnerText == " draft").RunProperties?.Italic);
                Assert.Empty(paragraph.Descendants<DeletedRun>());
                Assert.Empty(paragraph.Descendants<DeletedText>());
                var pending = Assert.Single(paragraph.Elements<InsertedRun>());
                Assert.Equal("10", pending.Id?.Value);
                Assert.Equal("Third Editor", pending.Author?.Value);
                Assert.Equal(" proposal", pending.InnerText);
            });
    }

    [Fact]
    public async Task VersionFromAnotherDocumentIsRejectedEvenWithTheSameRevision()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        using var original = CreateSingleRevision();
        var (firstId, firstDownload) = await SeedAsync(fixture, "First.docx", original);
        var (secondId, secondDownload) = await SeedAsync(fixture, "Second.docx", original);
        var first = await ReadAsync(owner, firstId);
        var second = await ReadAsync(owner, secondId);
        Assert.True(first.CanReview);
        Assert.True(second.CanReview);
        var revision = Assert.Single(second.Revisions);
        Assert.Equal(Assert.Single(first.Revisions), revision);

        using var response = await PostAsync(owner, secondId, first.Version, revision, "accept", second.CsrfToken);
        await AssertStatusAsync(response, HttpStatusCode.Conflict);
        Assert.NotEqual(first.Version, second.Version);
        Assert.Equal(first.Version, (await ReadAsync(owner, firstId)).Version);
        Assert.Equal(second.Version, (await ReadAsync(owner, secondId)).Version);
        Assert.Equal(original.ToArray(), await owner.GetByteArrayAsync(firstDownload));
        Assert.Equal(original.ToArray(), await owner.GetByteArrayAsync(secondDownload));
    }

    [Fact]
    public async Task ReviewRequiresDocumentAccessForReadsAndWriteAccessAndAntiforgeryForDecisions()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        using var original = CreateSingleRevision();
        var (id, download) = await SeedAsync(fixture, "Permissions.docx", original);
        var head = Assert.Single(await fixture.Service.Provider.Documents.ListAsync(0, 100));
        Assert.Equal(DocumentSharingUpdateStatus.Applied, await fixture.Service.SetRecipientGrantAsync(id,
            head.LifecycleGeneration, head.AuthorityGeneration, Actor(Owner), new(Reader, Reader, Reader), DocumentAccess.Read));

        using var anonymous = fixture.CreateClient();
        using var challenge = await anonymous.GetAsync(ApiPath(id));
        if (challenge.StatusCode == HttpStatusCode.Redirect)
            Assert.Equal($"/Account/Login?ReturnUrl={Uri.EscapeDataString(ApiPath(id))}", challenge.Headers.Location?.PathAndQuery);
        else
            await AssertStatusAsync(challenge, HttpStatusCode.Unauthorized);

        using var stranger = await fixture.SignInAsync("native-review-stranger", canCreate: false);
        using var denied = await stranger.GetAsync(ApiPath(id));
        await AssertStatusAsync(denied, HttpStatusCode.Forbidden);

        using var reader = await fixture.SignInAsync(Reader, canCreate: false);
        var readerView = await ReadAsync(reader, id);
        var ownerView = await ReadAsync(owner, id);
        Assert.False(readerView.CanReview);
        Assert.True(ownerView.CanReview);
        var revision = Assert.Single(ownerView.Revisions);
        Assert.True(revision.CanReview);
        var readerRevision = Assert.Single(readerView.Revisions);
        Assert.Equal(revision with { CanReview = false }, readerRevision);

        using var forbidden = await PostAsync(reader, id, readerView.Version, readerRevision, "accept", readerView.CsrfToken);
        await AssertStatusAsync(forbidden, HttpStatusCode.Forbidden);
        using var missing = await PostAsync(owner, id, ownerView.Version, revision, "accept", null);
        await AssertStatusAsync(missing, HttpStatusCode.BadRequest);
        using var invalid = await PostAsync(owner, id, ownerView.Version, revision, "accept", "invalid");
        await AssertStatusAsync(invalid, HttpStatusCode.BadRequest);
        using var foreign = await PostAsync(owner, id, ownerView.Version, revision, "accept", readerView.CsrfToken);
        await AssertStatusAsync(foreign, HttpStatusCode.BadRequest);

        var unchanged = await ReadAsync(owner, id);
        Assert.Equal(ownerView.Version, unchanged.Version);
        Assert.Equal(revision, Assert.Single(unchanged.Revisions));
        Assert.Equal(original.ToArray(), await owner.GetByteArrayAsync(download));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task OwnerCannotReviewSignedOrProtectedPackages(bool signed)
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync(Owner);
        const string protection = """<w:documentProtection w:edit="readOnly" w:enforcement="1"/>""";
        using var original = CreateSingleRevision(signed ? null : protection, signed);
        var (id, download) = await SeedAsync(fixture, "ReadOnly.docx", original);

        var before = await ReadAsync(owner, id);
        Assert.False(before.CanReview);
        var revision = Assert.Single(before.Revisions);
        Assert.False(revision.CanReview);

        using var response = await PostAsync(owner, id, before.Version, revision, "accept", before.CsrfToken);
        await AssertStatusAsync(response, HttpStatusCode.UnprocessableEntity);
        Assert.Equal(before.Version, (await ReadAsync(owner, id)).Version);
        Assert.Equal(original.ToArray(), await owner.GetByteArrayAsync(download));
    }

    private static MemoryStream CreateSingleRevision(string? settingsXml = null, bool hasSignatureOrigin = false) => Create("""
        <w:p><w:ins w:id="1" w:author="Desktop Editor"><w:r><w:t>Proposed text</w:t></w:r></w:ins></w:p>
        """, settingsXml, hasSignatureOrigin);

    private static async Task<(Guid Id, string Download)> SeedAsync(BrowserEditorFixture fixture, string name, MemoryStream source)
    {
        var path = $"/shared/{name}";
        var document = await fixture.Service.CreateAsync(path, source.ToArray(), Actor(Owner) with { CanCreate = true });
        Assert.NotNull(document);
        return (document.ResourceId, $"{path}?download=true");
    }

    private static async Task<RevisionView> ReadAsync(HttpClient client, Guid id)
    {
        using var response = await client.GetAsync(ApiPath(id));
        return await ReadViewAsync(response);
    }

    private static async Task<RevisionView> ReadViewAsync(HttpResponseMessage response)
    {
        await AssertStatusAsync(response, HttpStatusCode.OK);
        var view = Assert.IsType<RevisionView>(await response.Content.ReadFromJsonAsync<RevisionView>());
        Assert.False(string.IsNullOrWhiteSpace(view.Version));
        Assert.False(string.IsNullOrWhiteSpace(view.CsrfToken));
        Assert.All(view.Revisions, revision => Assert.False(string.IsNullOrWhiteSpace(revision.Id)));
        return view;
    }

    private static async Task<HttpResponseMessage> PostAsync(HttpClient client, Guid id, string version, Revision revision,
        string decision, string? token)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, ApiPath(id))
        {
            Content = JsonContent.Create(new { version, source = revision.Source, id = revision.Id, decision }),
        };
        if (token is not null)
            request.Headers.Add(CsrfHeader, token);
        return await client.SendAsync(request);
    }

    private static async Task AssertStatusAsync(HttpResponseMessage response, HttpStatusCode expected)
    {
        if (response.StatusCode != expected)
            Assert.Fail($"Expected {expected}, received {response.StatusCode}: {await response.Content.ReadAsStringAsync()}");
    }

    private static string ApiPath(Guid id) => $"/api/word/{id:D}/revisions";

    private static CellBridgeActor Actor(string subject) => new(new(subject, subject, subject));

    private sealed record RevisionView(string Version, [property: JsonRequired] bool CanReview, string CsrfToken,
        Revision[] Revisions);

    private sealed record Revision(string Id, [property: JsonRequired] int Source, string Kind, string Text, string Author,
        [property: JsonRequired] string? Date, [property: JsonRequired] int Start, [property: JsonRequired] int Length,
        [property: JsonRequired] bool CanReview);
}
