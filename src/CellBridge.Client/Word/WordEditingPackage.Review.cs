namespace CellBridge.Client.Word;

internal sealed record WordCommentProjection(string Id, int Source, string? ParentId, string Text, string Author, string? Date,
    bool Resolved, int Start, int Length, bool CanReview);

internal sealed record WordReviewAction(string Kind, int Source, string? Id = null,
    string? Text = null, int? Start = null, int? Length = null);

internal sealed record WordEditingView(WordParagraphProjection[] Paragraphs, WordTrackedChange[] Revisions, WordCommentProjection[] Comments,
    bool ReadOnly, bool TrackChanges);

internal static partial class WordEditingPackage
{
    internal static WordEditingView ReadView(Stream input) =>
        WithProjectionDocument(input, static (_, document) => document.ReadView());

    internal static MemoryStream Review(Stream input, WordReviewAction action, string author) =>
        WithProjectionDocument(input, (_, document) => new MemoryStream(document.Review(action, author)));

    private const int MaxReviewBlocks = 50_000;
    private const int MaxTrackedChanges = 50_000;
    private const int MaxTrackedText = 8 * 1024 * 1024;

    internal static WordTrackedChange[] ListTrackedChanges(byte[] bytes) =>
        WithDocument(bytes, ReviewLimits, MaxReviewBlocks, ReviewPackageError,
            static document => document.ReadRevisions(MaxTrackedChanges, MaxTrackedText,
                "The document exceeds the Word review limits."));

    internal static byte[]? TryReview(byte[] bytes, int source, string id, WordReviewDecision decision) =>
        WithDocument(bytes, ReviewLimits, MaxReviewBlocks, ReviewPackageError,
            document => document.TryReview(source, id, decision));

    private sealed partial class Document
    {
        internal WordEditingView ReadView() => new(Project(),
            ReadRevisions(MaxRuns, MaxText, "The document exceeds the browser's revision limit."),
            ReadComments(), _locked, _trackChanges);

        internal byte[]? TryReview(int source, string id, WordReviewDecision decision)
        {
            if (!IsReviewableParagraph(source) || FindRevision(source, id) is not { } target || !target.View.CanReview)
                return null;

            ApplyDecision(source, target, decision);
            return SaveDocument();
        }

        internal byte[] Review(WordReviewAction action, string author)
        {
            if (_locked)
                throw new InvalidDataException("Open this protected or signed document in Word to review it.");
            if ((uint)action.Source >= (uint)_blocks.Length)
                throw new InvalidDataException("Choose a paragraph in this document to review.");
            if (action.Start is < 0 or > MaxText || action.Length is < 0 or > MaxText)
                throw new InvalidDataException("Choose a review range within the document's text limit.");
            if (!IsXmlText(author) || action.Text is { } text && (text.Length > MaxText || !IsXmlText(text)))
                throw new InvalidDataException("Remove unsupported characters from the review text.");

            switch (action.Kind)
            {
                case "accept" or "reject" or "editInsertion" or "suggest":
                    ApplyRevision(action, author);
                    break;
                case "comment" or "reply" or "resolve" or "reopen" or "deleteComment":
                    ApplyComment(action, author);
                    break;
                default:
                    throw new InvalidDataException("Choose a supported Word review action.");
            }
            return SaveDocument();
        }

        private byte[] SaveDocument()
        {
            _changes[_documentPath] = _document;
            return PackageOperation(() => _zip.Rewrite(_changes, new HashSet<string>(), _limits, _budget), _packageError);
        }
    }
}
