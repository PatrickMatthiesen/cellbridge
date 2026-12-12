namespace CellBridge.Client.Word;

/// <summary>A tracked change in a Word body block. The zero-based source counts tables and other body blocks.</summary>
/// <remarks>The source and ID identify a target within the document revision used to list it.
/// Start and length use UTF-16 offsets in the visible paragraph text. CanReview describes the
/// package's review capability. The document session also requires transport support for conditional review.</remarks>
public sealed record WordTrackedChange(string Id, int Source, string Kind, string Text, string Author, string? Date,
    int Start, int Length, bool CanReview);

public enum WordReviewDecision
{
    Accept,
    Reject
}
