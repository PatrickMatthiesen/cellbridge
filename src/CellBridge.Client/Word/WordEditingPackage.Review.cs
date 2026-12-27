namespace CellBridge.Client.Word;

internal sealed record WordCommentProjection(string Id, int Source, string? ParentId, string Text, string Author, string? Date,
    bool Resolved, int Start, int Length, bool CanReview);

internal sealed record WordReviewAction(string Kind, int Source, string? Id = null,
    string? Text = null, int? Start = null, int? Length = null, int? EndSource = null, int? End = null,
    string[]? ReplacementParagraphs = null);

internal sealed record WordEditingView(WordParagraphProjection[] Paragraphs, WordTrackedChange[] Revisions, WordCommentProjection[] Comments,
    bool ReadOnly, bool TrackChanges, WordLayout Layout, bool CanEditPageSetup);

internal static partial class WordEditingPackage
{
    internal static WordEditingView ReadView(Stream input, Action<string?>? appendStructure = null) =>
        ReadView(input, appendStructure, null);

    private static WordEditingView ReadView(Stream input, Action<string?>? appendStructure, ParagraphReuse? reuse) =>
        WithProjectionDocument(input, document => document.ReadView(appendStructure, reuse), LayoutMode.Display,
            projectSavedPackage: true);

    internal static MemoryStream Review(Stream input, WordReviewAction action, string author) =>
        WithProjectionDocument(input, document => document.Review(action, author));

    private const int MaxReviewBlocks = 50_000;
    private const int MaxTrackedChanges = 50_000;
    private const int MaxTrackedText = 8 * 1024 * 1024;

    internal static WordTrackedChange[] ListTrackedChanges(RawOfficeZip.Snapshot snapshot) =>
        WithDocument(snapshot.Bytes, ReviewLimits, MaxReviewBlocks, ReviewPackageError,
            static document => document.ReadRevisions(MaxTrackedChanges, MaxTrackedText,
                "The document exceeds the Word review limits."), snapshot: snapshot);

    internal static byte[]? TryReview(RawOfficeZip.Snapshot snapshot, int source, string id, WordReviewDecision decision) =>
        WithDocument(snapshot.Bytes, ReviewLimits, MaxReviewBlocks, ReviewPackageError,
            document => document.TryReview(source, id, decision), snapshot: snapshot);

    private sealed partial class Document
    {
        internal WordEditingView ReadView(Action<string?>? appendStructure, ParagraphReuse? reuse)
        {
            if (reuse?.Matches(_documentPath, _blocks.Length) != true)
                reuse = null;
            var useBasicStyles = EnsureStylePreviews();
            var blocks = new WordBlockLayout[_blocks.Length];
            var view = new WordEditingView(Project(layouts: blocks, reuse: reuse),
                ReadRevisions(MaxRuns, MaxText, "The document exceeds the browser's revision limit."), ReadComments(), _locked, _trackChanges,
                new WordLayout(ReadPageLayout(), blocks, useBasicStyles ? [] : ReadStyles(), useBasicStyles),
                TryGetEditablePageSetup(out _));
            if (appendStructure is not null)
                AppendDocumentStructure(appendStructure);
            return view;
        }

        private void AppendDocumentStructure(Action<string?> append)
        {
            append("/" + _documentPath);
            var paragraphName = W("p");
            var paragraphId = CommentParagraphs + "paraId";
            foreach (var block in _blocks)
            {
                append(block.Name.NamespaceName);
                append(block.Name.LocalName);
                append(block.Name == paragraphName ? (string?)block.Attribute(paragraphId) : null);
            }
        }

        internal byte[]? TryReview(int source, string id, WordReviewDecision decision)
        {
            if (!IsReviewableParagraph(source) || FindRevision(source, id) is not { } target || !target.View.CanReview)
                return null;

            ApplyDecision(source, target, decision);
            return SaveDocument();
        }

        internal MemoryStream Review(WordReviewAction action, string author)
        {
            if (_locked)
                throw new InvalidDataException("Open this protected or signed document in Word to review it.");
            if ((uint)action.Source >= (uint)_blocks.Length)
                throw new InvalidDataException("Choose a paragraph in this document to review.");
            if (action.Start is < 0 or > MaxText || action.Length is < 0 or > MaxText)
                throw new InvalidDataException("Choose a review range within the document's text limit.");
            if (!IsXmlText(author) || action.Text is { } text && (text.Length > MaxText || !IsXmlText(text)))
                throw new InvalidDataException("Remove unsupported characters from the review text.");
            if (action.EndSource is not null || action.End is not null || action.ReplacementParagraphs is not null)
            {
                if (action.Kind != "suggest")
                    throw new InvalidDataException("Only a text suggestion can replace a paragraph range.");
                ApplyRangeSuggestion(action, author);
                return SaveDocumentForEditor();
            }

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
            return SaveDocumentForEditor();
        }

        private MemoryStream SaveDocumentForEditor()
        {
            _changes[_documentPath] = _document;
            return SavePartsForEditor();
        }

        private MemoryStream SavePartsForEditor() =>
            PackageOperation(() => _zip.RewriteForEditor(_changes, new HashSet<string>(), _limits, _budget), _packageError);

        private byte[] SaveDocument()
        {
            _changes[_documentPath] = _document;
            return PackageOperation(() => _zip.Rewrite(_changes, new HashSet<string>(), _limits, _budget), _packageError);
        }
    }
}
