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
    internal static BrowserWordView ReadView(Stream input, BrowserMergeScope? scope = null) =>
        ToBrowser(WordEditingPackage.ReadView(input, AppendStructure(scope)));

    internal static (MemoryStream Package, Func<BrowserMergeScope?, BrowserWordView>? Read) PrepareParagraphSave(
        Stream input, BrowserParagraph[] paragraphs)
    {
        var (package, read) = WordEditingPackage.PrepareParagraphSave(input, Array.ConvertAll(paragraphs, ToProjection));
        return (package, read is null ? null : scope => ToBrowser(read(AppendStructure(scope))));
    }

    internal static (MemoryStream Package, Func<BrowserMergeScope?, BrowserWordView> Read) PreparePictureInsert(
        Stream input, WordPictureInsert edit)
    {
        var (package, read) = WordEditingPackage.PreparePictureInsert(input, edit);
        return (package, scope => ToBrowser(read(AppendStructure(scope))));
    }

    internal static (MemoryStream Package, Func<BrowserMergeScope?, BrowserWordView>? Read) PrepareObjectEdit(
        Stream input, WordObjectEdit edit)
    {
        var (package, read) = WordEditingPackage.PrepareObjectEdit(input, edit);
        return (package, read is null ? null : scope => ToBrowser(read(AppendStructure(scope))));
    }

    internal static (MemoryStream Package, Func<BrowserMergeScope?, BrowserWordView>? Read) PrepareReferenceEdit(
        Stream input, WordReferenceEdit edit)
    {
        var (package, read) = WordEditingPackage.PrepareReferenceEdit(input, edit);
        return (package, read is null ? null : scope => ToBrowser(read(AppendStructure(scope))));
    }

    private static Action<string?>? AppendStructure(BrowserMergeScope? scope) => scope is null ? null : scope.Append;

    private static BrowserWordView ToBrowser(WordEditingView view) =>
        new(Array.ConvertAll(view.Paragraphs, ToBrowser),
            Array.ConvertAll(view.Revisions, item => new BrowserRevision(item.Id, item.Source, item.Kind, item.Text,
                item.Author, item.Date, item.Start, item.Length, item.CanReview)),
            Array.ConvertAll(view.Comments, item => new BrowserComment(item.Id, item.Source, item.ParentId, item.Text,
                item.Author, item.Date, item.Resolved, item.Start, item.Length, item.CanReview)),
            view.ReadOnly, view.TrackChanges, view.Layout, view.CanEditPageSetup);

    internal static MemoryStream Review(Stream input, BrowserReviewAction action, string author) =>
        WordEditingPackage.Review(input, new(action.Kind, action.Source, action.Id, action.Text, action.Start,
            action.Length, action.EndSource, action.End, action.ReplacementParagraphs), author);
}
