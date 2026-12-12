using System.Text.Json.Serialization;
using System.Xml;
using CellBridge.Client.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserRevision(string Id, int Source, string Kind, string Text, string Author, string? Date,
    int Start, int Length, bool CanReview);

internal sealed record BrowserComment(string Id, int Source, string? ParentId, string Text, string Author, string? Date,
    bool Resolved, int Start, int Length, bool CanReview);

internal sealed record BrowserReviewAction(string Kind, [property: JsonRequired] int Source, string? Id = null,
    string? Text = null, int? Start = null, int? Length = null);

internal sealed record BrowserWordView(BrowserParagraph[] Paragraphs, BrowserRevision[] Revisions, BrowserComment[] Comments,
    bool ReadOnly, bool TrackChanges);

internal static partial class BrowserWord
{
    internal static BrowserWordView ReadView(Stream input, BrowserMergeScope? scope = null)
    {
        var view = WordEditingPackage.ReadView(input);
        if (scope is not null)
            AppendMergeScope(input, scope);
        return new(Array.ConvertAll(view.Paragraphs, ToBrowser),
            Array.ConvertAll(view.Revisions, item => new BrowserRevision(item.Id, item.Source, item.Kind, item.Text,
                item.Author, item.Date, item.Start, item.Length, item.CanReview)),
            Array.ConvertAll(view.Comments, item => new BrowserComment(item.Id, item.Source, item.ParentId, item.Text,
                item.Author, item.Date, item.Resolved, item.Start, item.Length, item.CanReview)),
            view.ReadOnly, view.TrackChanges);
    }

    private static void AppendMergeScope(Stream input, BrowserMergeScope scope)
    {
        const int maxPartCharacters = 8 * 1024 * 1024;
        const string word2010 = "http://schemas.microsoft.com/office/word/2010/wordml";

        // The SDK projection already validated the package. Reopen only the main part for
        // the block names and paragraph IDs that the projection does not expose.
        input.Position = 0;
        try
        {
            using var package = WordprocessingDocument.Open(input, false, new OpenSettings
            {
                MaxCharactersInPart = maxPartCharacters,
                MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.NoProcess, FileFormatVersions.Office2013)
            });
            var main = package.MainDocumentPart ?? throw new InvalidDataException("The document has no main part.");
            scope.Append(main.Uri.OriginalString);
            using var stream = main.GetStream(FileMode.Open, FileAccess.Read);
            using var reader = XmlReader.Create(stream, new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = maxPartCharacters,
            });
            reader.MoveToContent();
            var word = reader.NamespaceURI;
            while (reader.Read())
            {
                if (reader.Depth == 1 && reader.IsStartElement("body", word))
                {
                    if (reader.IsEmptyElement)
                        return;
                    while (reader.Read() && reader.Depth > 1)
                    {
                        if (reader.Depth > 64)
                            throw new InvalidDataException("The Word XML exceeds the nesting limit.");
                        if (reader.Depth != 2 || reader.NodeType != XmlNodeType.Element ||
                            reader.LocalName == "sectPr" && reader.NamespaceURI == word)
                            continue;

                        scope.Append(reader.NamespaceURI);
                        scope.Append(reader.LocalName);
                        scope.Append(reader.LocalName == "p" && reader.NamespaceURI == word
                            ? reader.GetAttribute("paraId", word2010) : null);
                    }
                    return;
                }
            }
            throw new InvalidDataException("The document has no body.");
        }
        catch (Exception error) when (error is XmlException or IOException or OpenXmlPackageException)
        {
            throw new InvalidDataException("The browser cannot read the Word document structure.", error);
        }
    }

    internal static MemoryStream Review(Stream input, BrowserReviewAction action, string author) =>
        WordEditingPackage.Review(input, new(action.Kind, action.Source, action.Id, action.Text, action.Start, action.Length), author);
}
