using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using static CellBridge.WebDemo.Tests.WordReviewDocument;

namespace CellBridge.WebDemo.Tests;

public sealed class WordReviewCommentTests
{
    [Fact]
    public void AddsRepliesResolvesReopensAndDeletesAnAnchoredCommentThread()
    {
        using var original = Create("""
            <w:p>
              <w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Review </w:t></w:r>
              <w:r><w:rPr><w:i/></w:rPr><w:t>this paragraph</w:t></w:r>
            </w:p>
            <w:p><w:r><w:t>Another paragraph</w:t></w:r></w:p>
            """);

        using var commented = Review(original, new("comment", 0, Text: "Check wording", Start: 2, Length: 8));
        var root = Assert.Single(ReadView(commented).Comments);
        Assert.Equal(0, root.Source);
        Assert.Null(root.ParentId);
        Assert.Equal("Check wording", root.Text);
        Assert.Equal("Browser Editor", root.Author);
        Assert.Equal(2, root.Start);
        Assert.Equal(8, root.Length);
        Assert.True(root.CanReview);
        Assert.False(root.Resolved);

        using (var document = WordprocessingDocument.Open(commented, false))
        {
            var paragraph = ReadBody(document).Elements<Paragraph>().First();
            var start = Assert.Single(paragraph.Elements<CommentRangeStart>());
            var end = Assert.Single(paragraph.Elements<CommentRangeEnd>());
            var reference = Assert.Single(paragraph.Descendants<CommentReference>());
            Assert.Equal(root.Id, start.Id?.Value);
            Assert.Equal(root.Id, end.Id?.Value);
            Assert.Equal(root.Id, reference.Id?.Value);
            Assert.Equal("view thi", string.Concat(paragraph.Elements()
                .SkipWhile(element => element != start).Skip(1).TakeWhile(element => element != end)
                .Select(element => element.InnerText)));
            var stored = Assert.Single(ReadComments(document).Elements<Comment>());
            Assert.Equal(root.Id, stored.Id?.Value);
            Assert.Equal(root.Author, stored.Author?.Value);
            Assert.Equal(root.Text, stored.InnerText);
        }

        using var replied = Review(commented, new("reply", root.Source, root.Id, "Updated the text"), "Second Editor");
        var replyView = ReadView(replied);
        Assert.Equal(2, replyView.Comments.Length);
        var reply = Assert.Single(replyView.Comments, comment => comment.ParentId == root.Id);
        Assert.NotEqual(root.Id, reply.Id);
        Assert.Equal("Second Editor", reply.Author);
        Assert.Equal("Updated the text", reply.Text);

        using var resolved = Review(replied, new("resolve", root.Source, root.Id));
        Assert.True(Assert.Single(ReadView(resolved).Comments, comment => comment.Id == root.Id).Resolved);
        using var reopened = Review(resolved, new("reopen", root.Source, root.Id));
        var reopenedView = ReadView(reopened);
        Assert.False(Assert.Single(reopenedView.Comments, comment => comment.Id == root.Id).Resolved);
        Assert.Equal(root.Id, Assert.Single(reopenedView.Comments, comment => comment.Id == reply.Id).ParentId);

        using var twoThreads = Review(reopened, new("comment", 1, Text: "Keep this thread", Start: 0, Length: 7));
        using var deleted = Review(twoThreads, new("deleteComment", root.Source, root.Id));
        var after = ReadView(deleted);
        var remaining = Assert.Single(after.Comments);
        Assert.Equal(1, remaining.Source);
        Assert.Equal("Keep this thread", remaining.Text);
        Assert.Equal(new[] { "Review this paragraph", "Another paragraph" }, after.Paragraphs.Select(VisibleText));

        using var final = WordprocessingDocument.Open(deleted, false);
        var first = ReadBody(final).Elements<Paragraph>().First();
        Assert.Equal("Review this paragraph", first.InnerText);
        Assert.Empty(first.Descendants<CommentRangeStart>());
        Assert.Empty(first.Descendants<CommentRangeEnd>());
        Assert.Empty(first.Descendants<CommentReference>());
        Assert.Equal("Review ", string.Concat(first.Elements<Run>().Where(run => run.RunProperties?.Bold is not null)
            .Select(run => run.InnerText)));
        Assert.Equal("this paragraph", string.Concat(first.Elements<Run>().Where(run => run.RunProperties?.Italic is not null)
            .Select(run => run.InnerText)));
        var finalComment = Assert.Single(ReadComments(final).Elements<Comment>());
        Assert.Equal(remaining.Id, finalComment.Id?.Value);
        Assert.Equal("Keep this thread", finalComment.InnerText);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(final));
    }
}
