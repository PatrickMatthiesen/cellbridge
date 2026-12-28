using System.Text.Json.Serialization;

namespace CellBridge.Client.PowerPoint;

/// <summary>Reads or edits one PowerPoint presentation.</summary>
public interface IPowerPointDocumentSession
{
    /// <summary>Executes one command. Edits require the exact version returned by the provider.</summary>
    Task<PowerPointDocumentResult> ExecuteAsync(PowerPointDocumentCommand command,
        CancellationToken cancellationToken = default);
}

public enum PowerPointDocumentOperation
{
    ListSlides,
    ReadSlide,
    SetShapeText,
    SetSlideNotes,
    AddSlide,
    DeleteSlide,
}

/// <summary>A command that addresses slides and shapes by their presentation IDs.</summary>
public sealed record PowerPointDocumentCommand([property: JsonRequired] PowerPointDocumentOperation Operation, string? Version = null,
    uint? SlideId = null, uint? ShapeId = null, string? Text = null, uint? LayoutFromSlideId = null);

public enum PowerPointDocumentStatus
{
    Success,
    Conflict,
    BaseRevisionUnavailable,
    NotFound,
    Unsupported,
    AccessDenied,
    RequestFailed,
    RetryExhausted,
    OutcomeUnknown,
    InvalidCommand,
    /// <summary>The provider acknowledged the save, but verification could not complete.</summary>
    AcknowledgedButUnverified,
    /// <summary>Verification found different content from the submitted presentation.</summary>
    ContentMismatch,
}

/// <summary>The command result and, when available, the provider version of its presentation.</summary>
/// <remarks><c>CanEdit</c> is null when edit permission is unknown.</remarks>
public sealed record PowerPointDocumentResult(PowerPointDocumentStatus Status, string? Message = null,
    string? Version = null, bool? CanEdit = null, IReadOnlyList<PowerPointSlide>? Slides = null,
    PowerPointSlide? Slide = null, uint? AddedSlideId = null);
