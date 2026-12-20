using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using static CellBridge.WebDemo.Tests.WordReviewDocument;

namespace CellBridge.WebDemo.Tests;

public sealed class WordRangeSuggestionTests
{
    [Theory]
    [InlineData("accept")]
    [InlineData("reject")]
    public void ReopensAndReviewsNativeTextAndParagraphMarkRevisions(string decision)
    {
        using var original = Create("""
            <w:p><w:pPr><w:jc w:val="center"/><w:rPr><w:lang w:val="en-US"/></w:rPr></w:pPr>
              <w:r><w:rPr><w:b/></w:rPr><w:t>Start first</w:t></w:r>
            </w:p>
            <w:p><w:r><w:t>middle</w:t></w:r></w:p>
            <w:p><w:r><w:t>😀</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve"> end</w:t></w:r></w:p>
            <w:p><w:r><w:t>outside</w:t></w:r></w:p>
            """);

        using var suggested = Review(original, new("suggest", 0, Start: 6, EndSource: 2, End: 2,
            ReplacementParagraphs: ["new", "", "lines\nsoft"]));
        var view = ReadView(suggested);
        Assert.Equal(["Start new", "", "lines\nsoft", "", " end", "outside"], view.Paragraphs.Select(VisibleText));
        Assert.Equal(2, view.Revisions.Count(change => change.Kind == "paragraphInsert"));
        Assert.Equal(2, view.Revisions.Count(change => change.Kind == "paragraphDelete"));
        Assert.Equal(2, view.Revisions.Count(change => change.Kind == "insert"));
        Assert.Equal(3, view.Revisions.Count(change => change.Kind == "delete"));
        Assert.Equal(view.Revisions.Length, view.Revisions.Select(change => change.Id.Split(':')[1]).Distinct().Count());
        Assert.All(view.Revisions, change =>
        {
            Assert.True(change.CanReview);
            Assert.Equal("Browser Editor", change.Author);
        });
        using (var document = WordprocessingDocument.Open(suggested, false))
        {
            Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document));
        }

        // Decide paragraph marks first. They move or merge pending text revisions.
        using var final = ApplyAll(suggested, decision);
        var finalView = ReadView(final);
        Assert.Empty(finalView.Revisions);
        var accept = decision == "accept";
        string[] expected = accept ? ["Start new", "", "lines\nsoft end", "outside"]
            : ["Start first", "middle", "😀 end", "outside"];
        Assert.Equal(expected, finalView.Paragraphs.Select(VisibleText));
        Assert.True(finalView.Paragraphs[0].Runs[0].Bold);
        Assert.True(finalView.Paragraphs[2].Runs[^1].Italic);
        Assert.Equal("center", finalView.Paragraphs[0].Align);
        using var reopened = WordprocessingDocument.Open(final, false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(reopened));
    }

    [Fact]
    public void TracksAnEmptyParagraphBreakDeletionAndCanStillRejectTheChange()
    {
        using var original = Create("""
            <w:p><w:r><w:t>Left</w:t></w:r></w:p>
            <w:p/>
            <w:p><w:r><w:t>Right</w:t></w:r></w:p>
            """);
        using var suggested = Review(original, new("suggest", 0, Start: 4, EndSource: 2, End: 0,
            ReplacementParagraphs: [""]));
        Assert.Collection(ReadView(suggested).Revisions,
            change => Assert.Equal("paragraphDelete", change.Kind),
            change => Assert.Equal("paragraphDelete", change.Kind));
        using var accepted = ApplyAll(suggested, "accept");
        Assert.Equal("LeftRight", VisibleText(Assert.Single(ReadView(accepted).Paragraphs)));
        using var rejected = ApplyAll(suggested, "reject");
        Assert.Equal(["Left", "", "Right"], ReadView(rejected).Paragraphs.Select(VisibleText));
    }

    [Fact]
    public void RejectsRangesThatCrossProtectedContentOrSplitSurrogates()
    {
        using var input = Create("""
            <w:p><w:r><w:t>😀</w:t></w:r></w:p>
            <w:p><w:bookmarkStart w:id="7" w:name="target"/><w:r><w:t>Keep</w:t></w:r><w:bookmarkEnd w:id="7"/></w:p>
            <w:p><w:r><w:t>Last</w:t></w:r></w:p>
            """);
        Assert.Throws<InvalidDataException>(() => Review(input,
            new("suggest", 0, Start: 0, EndSource: 2, End: 4, ReplacementParagraphs: ["new"])));
        Assert.Throws<InvalidDataException>(() => Review(input,
            new("suggest", 0, Start: 1, EndSource: 0, End: 2, ReplacementParagraphs: ["new", "text"])));
        Assert.Throws<InvalidDataException>(() => Review(input,
            new("suggest", 2, Start: 0, EndSource: 2, ReplacementParagraphs: ["new"])));
        Assert.Empty(ReadView(input).Revisions);
    }

    private static MemoryStream ApplyAll(MemoryStream input, string decision)
    {
        var current = new MemoryStream(input.ToArray());
        while (true)
        {
            var revisions = ReadView(current).Revisions;
            var change = revisions.FirstOrDefault(item => item.Kind.StartsWith("paragraph", StringComparison.Ordinal))
                ?? revisions.FirstOrDefault();
            if (change is null)
                return current;
            var next = Review(current, new(decision, change.Source, change.Id, Start: change.Start, Length: change.Length));
            current.Dispose();
            current = next;
        }
    }
}
