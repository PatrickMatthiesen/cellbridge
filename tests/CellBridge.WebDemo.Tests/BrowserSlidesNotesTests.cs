using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using CellBridge.Authentication;
using CellBridge.Client.PowerPoint;
using CellBridge.Editors.AspNetCore;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class BrowserSlidesNotesTests
{
    [Fact]
    public async Task SavesAndClearsNativeSpeakerNotesThroughTheVersionedBrowserEndpoint()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        using var owner = await fixture.SignInAsync("notes-owner");
        var (id, download) = await BrowserEditorFixture.CreateDocumentAsync(owner, "Notes.pptx", "pptx");
        var path = $"/api/slides/{id:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var slideId = Assert.Single(initial.GetProperty("deck").GetProperty("slides").EnumerateArray())
            .GetProperty("slideId").GetUInt32();
        Assert.Equal("", ProjectedNotes(initial));

        const string notes = "Overview\n\nInternal follow-up 📌";
        using var response = await PostNotesAsync(owner, path, initial, slideId, notes.Replace("\n", "\r\n"));
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        var saved = await response.Content.ReadFromJsonAsync<JsonElement>();
        Assert.NotEqual(initial.GetProperty("version").GetString(), saved.GetProperty("version").GetString());
        Assert.Equal(notes, ProjectedNotes(saved));
        Assert.Equal(notes, ProjectedNotes(await owner.GetFromJsonAsync<JsonElement>(path)));
        Assert.Equal(notes, PowerPointPresentation.Open(await owner.GetByteArrayAsync(download)).ReadSlide(slideId).Notes);

        using var stale = await PostNotesAsync(owner, path, initial, slideId, "");
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
        Assert.Equal(notes, ProjectedNotes(await owner.GetFromJsonAsync<JsonElement>(path)));

        using var cleared = await PostNotesAsync(owner, path, saved, slideId, "");
        Assert.Equal(HttpStatusCode.OK, cleared.StatusCode);
        Assert.Equal("", ProjectedNotes(await owner.GetFromJsonAsync<JsonElement>(path)));
        Assert.Equal("", PowerPointPresentation.Open(await owner.GetByteArrayAsync(download)).ReadSlide(slideId).Notes);
    }

    [Fact]
    public void ReadsImportedNotesSeparatelyAndRequiresTheSameSlideIdWhenSaving()
    {
        var presentation = PowerPointPresentation.Open(SlidesTestDeck.CreateWithContent());
        var firstId = Assert.Single(presentation.ListSlides()).Id;
        var secondId = presentation.AddSlide();
        presentation.SetSlideNotes(firstId, "First slide notes");
        presentation.SetSlideNotes(secondId, "Second slide notes");
        using var input = new MemoryStream(presentation.ToArray());
        var deck = BrowserSlides.Read(input);
        Assert.Equal(["First slide notes", "Second slide notes"], deck.Slides.Select(slide => slide.Notes!.Text));
        Assert.DoesNotContain("First slide notes", deck.Slides[0].Shapes.SelectMany(shape => shape.Paragraphs)
            .Select(paragraph => paragraph.Text));

        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Author(input, new("slideNotes", 0, Text: "Wrong",
            SlideId: secondId)));
        input.Position = 0;
        using var edited = BrowserSlides.Author(input, new("slideNotes", 1, Text: "Updated", SlideId: secondId));
        var reopened = PowerPointPresentation.Open(edited.ToArray());
        Assert.Equal("First slide notes", reopened.ReadSlide(firstId).Notes);
        Assert.Equal("Updated", reopened.ReadSlide(secondId).Notes);
        using var document = PresentationDocument.Open(edited, false);
        SlidesTestDeck.AssertOriginalSlide(SlidesTestDeck.OrderedSlides(document)[0], "Original title");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void KeepsUnsafeNotesReadOnlyWhilePreservingTheCanvas(bool protectPresentation)
    {
        var presentation = PowerPointPresentation.Open(SlidesTestDeck.CreateWithContent());
        var slideId = Assert.Single(presentation.ListSlides()).Id;
        presentation.SetSlideNotes(slideId, "Keep these notes");
        using var input = new MemoryStream();
        input.Write(presentation.ToArray());
        input.Position = 0;
        using (var document = PresentationDocument.Open(input, true))
        {
            if (protectPresentation)
                document.PresentationPart!.Presentation!.ModificationVerifier = new P.ModificationVerifier();
            else
            {
                var notes = Assert.Single(SlidesTestDeck.OrderedSlides(document)).NotesSlidePart!.NotesSlide!;
                Assert.Single(notes.Descendants<A.Paragraph>()).Append(new A.Break(),
                    new A.Run(new A.Text("Soft break")));
            }
        }

        input.Position = 0;
        var deck = BrowserSlides.Read(input);
        var slide = Assert.Single(deck.Slides);
        var notesView = Assert.IsType<BrowserSlideNotes>(slide.Notes);
        Assert.Equal(protectPresentation, deck.ReadOnly);
        Assert.Equal(!protectPresentation, notesView.ReadOnly);
        Assert.Equal(protectPresentation ? "Keep these notes" : "Keep these notes\nSoft break", notesView.Text);
        Assert.Contains(slide.Shapes, shape => shape.Paragraphs.Any(paragraph => paragraph.Text == "Original title"));
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Author(input, new("slideNotes", 0, Text: "",
            SlideId: slideId)));
    }

    [Fact]
    public void DoesNotReadOrOverwriteNotesSharedByTwoSlideRelationships()
    {
        var presentation = PowerPointPresentation.Open(SlidesTestDeck.CreateWithContent());
        var slideId = Assert.Single(presentation.ListSlides()).Id;
        presentation.AddSlide();
        presentation.SetSlideNotes(slideId, "Private notes");
        using var input = new MemoryStream();
        input.Write(presentation.ToArray());
        input.Position = 0;
        using (var document = PresentationDocument.Open(input, true))
        {
            var slides = SlidesTestDeck.OrderedSlides(document);
            slides[1].AddPart(slides[0].NotesSlidePart!);
        }

        input.Position = 0;
        Assert.All(BrowserSlides.Read(input).Slides, slide => Assert.Null(slide.Notes));
        input.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Author(input, new("slideNotes", 0, Text: "Overwrite",
            SlideId: slideId)));
    }

    private static string? ProjectedNotes(JsonElement view) =>
        Assert.Single(view.GetProperty("deck").GetProperty("slides").EnumerateArray())
            .GetProperty("notes").GetProperty("text").GetString();

    private static async Task<HttpResponseMessage> PostNotesAsync(HttpClient client, string path, JsonElement view,
        uint slideId, string text)
    {
        var body = new { version = view.GetProperty("version").GetString(), edit = new { kind = "slideNotes", slide = 0, slideId, text } };
        using var request = new HttpRequestMessage(HttpMethod.Post, path) { Content = JsonContent.Create(body) };
        request.Headers.Add(AuthenticationServices.AntiforgeryHeader, view.GetProperty("csrfToken").GetString());
        return await client.SendAsync(request);
    }
}
