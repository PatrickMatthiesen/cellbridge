using System.Text.Json.Serialization;
using CellBridge.Client.Word;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserRevision(string Id, int Source, string Kind, string Text, string Author, string? Date,
    int Start, int Length, bool CanReview);

internal sealed record BrowserComment(string Id, int Source, string? ParentId, string Text, string Author, string? Date,
    bool Resolved, int Start, int Length, bool CanReview);

internal sealed record BrowserReviewAction(string Kind, [property: JsonRequired] int Source, string? Id = null,
    string? Text = null, int? Start = null, int? Length = null, int? EndSource = null, int? End = null,
    string[]? ReplacementParagraphs = null);

internal sealed record BrowserWordView(BrowserParagraph[] Paragraphs, BrowserRevision[] Revisions, BrowserComment[] Comments,
    bool ReadOnly, bool TrackChanges, WordLayout Layout, bool CanEditPageSetup);

internal static partial class BrowserWord
{
    internal static BrowserWordView ReadView(Stream input, BrowserMergeScope? scope = null)
    {
        var view = WordEditingPackage.ReadView(input, scope is null ? null : scope.Append);
        return new(Array.ConvertAll(view.Paragraphs, ToBrowser),
            Array.ConvertAll(view.Revisions, item => new BrowserRevision(item.Id, item.Source, item.Kind, item.Text,
                item.Author, item.Date, item.Start, item.Length, item.CanReview)),
            Array.ConvertAll(view.Comments, item => new BrowserComment(item.Id, item.Source, item.ParentId, item.Text,
                item.Author, item.Date, item.Resolved, item.Start, item.Length, item.CanReview)),
            view.ReadOnly, view.TrackChanges, view.Layout, view.CanEditPageSetup);
    }

    internal static MemoryStream Review(Stream input, BrowserReviewAction action, string author) =>
        WordEditingPackage.Review(input, new(action.Kind, action.Source, action.Id, action.Text, action.Start,
            action.Length, action.EndSource, action.End, action.ReplacementParagraphs), author);
}
