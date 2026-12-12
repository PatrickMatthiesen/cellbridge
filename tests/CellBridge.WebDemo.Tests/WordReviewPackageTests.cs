using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.ExtendedProperties;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using static CellBridge.WebDemo.Tests.WordReviewDocument;

namespace CellBridge.WebDemo.Tests;

public sealed class WordReviewPackageTests
{
    [Fact]
    public void EditsAnInsertionThenAcceptsItAndRestoresADeletion()
    {
        using var original = Create("""
            <w:p>
              <w:bookmarkStart w:id="7" w:name="start"/>
              <w:r><w:t xml:space="preserve">Keep </w:t></w:r>
              <w:bookmarkEnd w:id="7"/>
              <w:ins w:id="8" w:author="Desktop Editor" w:date="2026-12-01T10:00:00Z">
                <w:r><w:rPr><w:b/></w:rPr><w:t>fresh</w:t></w:r>
              </w:ins>
              <w:del w:id="9" w:author="Desktop Editor" w:date="2026-12-01T10:01:00Z">
                <w:r><w:rPr><w:i/></w:rPr><w:delText xml:space="preserve"> draft</w:delText></w:r>
              </w:del>
              <w:r><w:t>.</w:t></w:r>
            </w:p>
            """);

        var view = ReadView(original);
        Assert.False(view.ReadOnly);
        Assert.Equal("Keep fresh.", VisibleText(Assert.Single(view.Paragraphs)));
        var insertion = Assert.Single(view.Revisions, revision => revision.Kind == "insert");
        Assert.Equal(0, insertion.Source);
        Assert.Equal("Desktop Editor", insertion.Author);
        Assert.Equal("fresh", insertion.Text);
        Assert.Equal(5, insertion.Start);
        Assert.Equal(5, insertion.Length);
        Assert.True(insertion.CanReview);
        Assert.Equal(" draft", Assert.Single(view.Revisions, revision => revision.Kind == "delete").Text);

        using var edited = Review(original, new("editInsertion", insertion.Source, insertion.Id, "new"));
        var editedView = ReadView(edited);
        Assert.Equal("Keep new.", VisibleText(Assert.Single(editedView.Paragraphs)));
        var editedInsertion = Assert.Single(editedView.Revisions, revision => revision.Kind == "insert");
        Assert.Equal(insertion.Id, editedInsertion.Id);
        Assert.Equal("new", editedInsertion.Text);
        Assert.Equal(3, editedInsertion.Length);
        using (var document = WordprocessingDocument.Open(edited, false))
        {
            var paragraph = Assert.Single(ReadBody(document).Elements<Paragraph>());
            var run = Assert.Single(Assert.Single(paragraph.Elements<InsertedRun>()).Elements<Run>());
            Assert.NotNull(run.RunProperties?.Bold);
            Assert.Equal("new", run.InnerText);
        }

        using var accepted = Review(edited, new("accept", editedInsertion.Source, editedInsertion.Id));
        var acceptedView = ReadView(accepted);
        var deletion = Assert.Single(acceptedView.Revisions);
        Assert.Equal("delete", deletion.Kind);
        Assert.True(deletion.CanReview);

        using var restored = Review(accepted, new("reject", deletion.Source, deletion.Id));
        var restoredView = ReadView(restored);
        Assert.Empty(restoredView.Revisions);
        Assert.Equal("Keep new draft.", VisibleText(Assert.Single(restoredView.Paragraphs)));

        using var reopened = WordprocessingDocument.Open(restored, false);
        var body = ReadBody(reopened);
        var result = Assert.Single(body.Elements<Paragraph>());
        Assert.Equal("Keep new draft.", result.InnerText);
        Assert.Empty(result.Descendants<InsertedRun>());
        Assert.Empty(result.Descendants<DeletedRun>());
        Assert.Empty(result.Descendants<DeletedText>());
        Assert.NotNull(Assert.Single(result.Elements<Run>(), run => run.InnerText == "new").RunProperties?.Bold);
        Assert.NotNull(Assert.Single(result.Elements<Run>(), run => run.InnerText == " draft").RunProperties?.Italic);
        Assert.Equal("start", Assert.Single(result.Elements<BookmarkStart>()).Name?.Value);
        Assert.Equal("7", Assert.Single(result.Elements<BookmarkEnd>()).Id?.Value);
        AssertCompanionMarkup(reopened);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(reopened));
    }

    [Fact]
    public void SuggestsAReplacementAndCanAcceptBothChanges()
    {
        using var original = Create("""
            <w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Keep old value.</w:t></w:r></w:p>
            <w:p><w:bookmarkStart w:id="4" w:name="other"/><w:r><w:t>Keep this paragraph.</w:t></w:r><w:bookmarkEnd w:id="4"/></w:p>
            """, """<w:trackRevisions/>""");

        var before = ReadView(original);
        Assert.True(before.TrackChanges);
        Assert.False(before.ReadOnly);

        using var suggested = Review(original, new("suggest", 0, Text: "Keep new value."));
        var view = ReadView(suggested);
        Assert.True(view.TrackChanges);
        Assert.Equal("Keep new value.", VisibleText(view.Paragraphs[0]));
        var insertion = Assert.Single(view.Revisions, revision => revision.Kind == "insert");
        var deletion = Assert.Single(view.Revisions, revision => revision.Kind == "delete");
        Assert.NotEqual(insertion.Id, deletion.Id);
        Assert.Contains("new", insertion.Text);
        Assert.Contains("old", deletion.Text);
        Assert.All(view.Revisions, revision =>
        {
            Assert.Equal(0, revision.Source);
            Assert.Equal("Browser Editor", revision.Author);
            Assert.True(revision.CanReview);
        });

        using var acceptedDeletion = Review(suggested, new("accept", deletion.Source, deletion.Id));
        var remaining = Assert.Single(ReadView(acceptedDeletion).Revisions);
        Assert.Equal(insertion.Id, remaining.Id);
        using var accepted = Review(acceptedDeletion, new("accept", remaining.Source, remaining.Id));
        Assert.Empty(ReadView(accepted).Revisions);

        using var reopened = WordprocessingDocument.Open(accepted, false);
        Assert.Collection(ReadBody(reopened).Elements<Paragraph>(),
            paragraph => Assert.Equal("Keep new value.", paragraph.InnerText),
            paragraph =>
            {
                Assert.Equal("Keep this paragraph.", paragraph.InnerText);
                Assert.Equal("other", Assert.Single(paragraph.Elements<BookmarkStart>()).Name?.Value);
                Assert.Equal("4", Assert.Single(paragraph.Elements<BookmarkEnd>()).Id?.Value);
            });
        Assert.NotNull(reopened.MainDocumentPart?.DocumentSettingsPart?.Settings?.GetFirstChild<TrackRevisions>());
        AssertCompanionMarkup(reopened);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(reopened));
    }

    [Theory]
    [InlineData("accept")]
    [InlineData("reject")]
    public void ReviewsAnInsertedParagraphMark(string action)
    {
        using var original = Create("""
            <w:p>
              <w:pPr><w:rPr><w:ins w:id="3" w:author="Desktop Editor"/></w:rPr></w:pPr>
              <w:r><w:t xml:space="preserve">First </w:t></w:r>
            </w:p>
            <w:p><w:r><w:rPr><w:i/></w:rPr><w:t>second</w:t></w:r></w:p>
            <w:p><w:r><w:t>Third</w:t></w:r></w:p>
            """);

        var revision = Assert.Single(ReadView(original).Revisions);
        Assert.Equal("paragraphInsert", revision.Kind);
        Assert.Equal(0, revision.Source);
        Assert.Equal("¶", revision.Text);
        Assert.Equal(6, revision.Start);
        Assert.Equal(0, revision.Length);
        Assert.True(revision.CanReview);

        using var reviewed = Review(original, new(action, revision.Source, revision.Id));
        Assert.Empty(ReadView(reviewed).Revisions);

        using var reopened = WordprocessingDocument.Open(reviewed, false);
        var body = ReadBody(reopened);
        string[] expected = action == "accept" ? ["First ", "second", "Third"] : ["First second", "Third"];
        Assert.Equal(expected, body.Elements<Paragraph>().Select(paragraph => paragraph.InnerText));
        var second = Assert.Single(body.Descendants<Run>(), run => run.InnerText == "second");
        Assert.NotNull(second.RunProperties?.Italic);
        AssertCompanionMarkup(reopened);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(reopened));
    }

    [Fact]
    public void RejectsTwoInsertedParagraphMarksWithoutDiscardingTheAdjacentInsertions()
    {
        const string dateNamespace = "http://schemas.microsoft.com/office/word/2023/wordml/word16du";
        using var original = Create($"""
            <w:p>
              <w:pPr><w:rPr><w:ins w:id="10" w:author="Desktop Editor"/><w:lang w:val="en-US"/></w:rPr></w:pPr>
              <w:r><w:t xml:space="preserve">Opening </w:t></w:r>
            </w:p>
            <w:p>
              <w:pPr><w:rPr><w:ins w:id="11" w:author="Desktop Editor"/><w:lang w:val="en-US"/></w:rPr></w:pPr>
            </w:p>
            <w:p xmlns:w16du="{dateNamespace}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w16du">
              <w:pPr><w:rPr><w:lang w:val="en-US"/></w:rPr></w:pPr>
              <w:ins w:id="12" w:author="Desktop Editor" w:date="2026-12-01T10:00:00Z" w16du:dateUtc="2026-12-01T10:00:00Z">
                <w:r><w:rPr><w:lang w:val="en-US"/></w:rPr><w:t xml:space="preserve">draft </w:t></w:r>
              </w:ins>
              <w:ins w:id="13" w:author="Desktop Editor" w:date="2026-12-01T10:01:00Z" w16du:dateUtc="2026-12-01T10:01:00Z">
                <w:r><w:rPr><w:lang w:val="en-US"/></w:rPr><w:t>proposal</w:t></w:r>
              </w:ins>
            </w:p>
            """);

        var view = ReadView(original);
        Assert.Equal(new[] { "Opening ", "", "draft proposal" }, view.Paragraphs.Select(VisibleText));
        Assert.Equal(4, view.Revisions.Length);
        Assert.All(view.Revisions, revision => Assert.True(revision.CanReview));
        var firstMark = Assert.Single(view.Revisions, revision => revision.Source == 0 && revision.Kind == "paragraphInsert");
        var emptyMark = Assert.Single(view.Revisions, revision => revision.Source == 1 && revision.Kind == "paragraphInsert");
        Assert.Equal("¶", emptyMark.Text);
        Assert.Equal(0, emptyMark.Start);

        using var firstRejected = Review(original, new("reject", firstMark.Source, firstMark.Id));
        var afterFirst = ReadView(firstRejected);
        Assert.Equal(new[] { "Opening ", "draft proposal" }, afterFirst.Paragraphs.Select(VisibleText));
        var remainingMark = Assert.Single(afterFirst.Revisions, revision => revision.Kind == "paragraphInsert");
        Assert.Equal(emptyMark.Id, remainingMark.Id);
        Assert.Equal(0, remainingMark.Source);
        Assert.True(remainingMark.CanReview);

        using var joined = Review(firstRejected, new("reject", remainingMark.Source, remainingMark.Id));
        var afterSecond = ReadView(joined);
        Assert.Equal("Opening draft proposal", VisibleText(Assert.Single(afterSecond.Paragraphs)));
        Assert.Equal(2, afterSecond.Revisions.Length);
        Assert.All(afterSecond.Revisions, revision =>
        {
            Assert.Equal(0, revision.Source);
            Assert.Equal("insert", revision.Kind);
            Assert.True(revision.CanReview);
        });
        var draft = Assert.Single(afterSecond.Revisions, revision => revision.Text == "draft ");
        var proposal = Assert.Single(afterSecond.Revisions, revision => revision.Text == "proposal");

        using (var document = WordprocessingDocument.Open(joined, false))
        {
            var paragraph = Assert.Single(ReadBody(document).Elements<Paragraph>());
            var stored = Assert.Single(paragraph.Elements<InsertedRun>(), insertion => insertion.InnerText == "proposal");
            Assert.Equal("2026-12-01T10:01:00Z", stored.GetAttribute("dateUtc", dateNamespace).Value);
            Assert.Equal("en-US", stored.Descendants<Languages>().Single().Val?.Value);
        }

        using var rejected = Review(joined, new("reject", draft.Source, draft.Id));
        var remaining = Assert.Single(ReadView(rejected).Revisions);
        Assert.Equal(proposal.Id, remaining.Id);
        using var accepted = Review(rejected, new("accept", remaining.Source, remaining.Id));
        var final = ReadView(accepted);
        Assert.Empty(final.Revisions);
        Assert.Equal("Opening proposal", VisibleText(Assert.Single(final.Paragraphs)));
    }

    private static void AssertCompanionMarkup(WordprocessingDocument document)
    {
        Assert.Equal("Review test", document.ExtendedFilePropertiesPart?.Properties?.GetFirstChild<Company>()?.Text);
        var section = Assert.IsType<SectionProperties>(ReadBody(document).LastChild);
        Assert.Equal(11906U, section.GetFirstChild<PageSize>()?.Width?.Value);
    }
}
