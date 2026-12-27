using System.Xml;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.PowerPoint;

internal static class PowerPointDocumentPackage
{
    // The host must authorize the input and conditionally publish the output against the same version.
    internal static (PowerPointDocumentResult Result, MemoryStream? UpdatedPackage) Execute(Stream input,
        PowerPointDocumentCommand command, string version, bool canEdit, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(input);
        var (result, updated) = ExecuteCore(() => PowerPointPackage.ReadBytes(input, cancellationToken),
            command, version, canEdit, cancellationToken);
        return (result, updated is null ? null : BrowserPackageInput.CreateOwnedStream(updated));
    }

    internal static (PowerPointDocumentResult Result, byte[]? UpdatedPackage) ExecuteSnapshot(PowerPointPresentation input,
        PowerPointDocumentCommand command, string version, bool canEdit, CancellationToken cancellationToken) =>
        ExecuteCore(() => input.Snapshot.Bytes, command, version, canEdit, cancellationToken, input);

    internal static bool IsRead(PowerPointDocumentOperation operation) =>
        operation is PowerPointDocumentOperation.ListSlides or PowerPointDocumentOperation.ReadSlide;

    internal static string? Validate(PowerPointDocumentCommand? command)
    {
        if (command is null)
            return "A PowerPoint command is required.";

        var validFields = command.Operation switch
        {
            PowerPointDocumentOperation.ListSlides =>
                command is { SlideId: null, ShapeId: null, Text: null, LayoutFromSlideId: null },
            PowerPointDocumentOperation.ReadSlide or PowerPointDocumentOperation.DeleteSlide =>
                command is { SlideId: > 0, ShapeId: null, Text: null, LayoutFromSlideId: null },
            PowerPointDocumentOperation.SetShapeText =>
                command is { SlideId: > 0, ShapeId: > 0, Text: not null, LayoutFromSlideId: null },
            PowerPointDocumentOperation.SetSlideNotes =>
                command is { SlideId: > 0, ShapeId: null, Text: not null, LayoutFromSlideId: null },
            PowerPointDocumentOperation.AddSlide =>
                command is { SlideId: null, ShapeId: null, Text: null, LayoutFromSlideId: null or > 0 },
            _ => false,
        };
        if (!validFields)
            return "The operation has missing or unexpected fields or an invalid ID.";

        if ((!IsRead(command.Operation) || command.Version is not null) && string.IsNullOrWhiteSpace(command.Version))
            return "Supply a PowerPoint document version.";

        if (command.Text is { } text)
        {
            if (text.Length > PowerPointPackage.MaxTextCharacters)
                return "The text exceeds the PowerPoint command size limit.";
            try { XmlConvert.VerifyXmlChars(text); }
            catch (XmlException) { return "The text contains characters that PowerPoint XML cannot store."; }
        }

        return null;
    }

    private static (PowerPointDocumentResult Result, byte[]? UpdatedPackage) ExecuteCore(Func<byte[]> readInput,
        PowerPointDocumentCommand command, string version, bool canEdit, CancellationToken cancellationToken,
        PowerPointPresentation? presentation = null)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (Validate(command) is { } message)
            return (new(PowerPointDocumentStatus.InvalidCommand, message), null);

        bool read = IsRead(command.Operation);
        if (!read && !canEdit)
            return (new(PowerPointDocumentStatus.AccessDenied, "The presentation is read-only.", version, false), null);
        if (command.Version is { } expected && !string.Equals(expected, version, StringComparison.Ordinal))
            return (new(PowerPointDocumentStatus.Conflict, "The presentation has changed. Read the current version.",
                version, canEdit), null);

        try
        {
            if (read && presentation is not null)
            {
                var view = presentation.Read(command.SlideId, ref canEdit);
                cancellationToken.ThrowIfCancellationRequested();
                return (new(PowerPointDocumentStatus.Success, Version: version, CanEdit: canEdit,
                    Slides: view.Slides, Slide: view.Slide), null);
            }

            var snapshot = presentation?.Snapshot ?? new RawOfficeZip.Snapshot(readInput());
            using var package = new PowerPointPackage(snapshot);
            if (presentation is null)
                PowerPointPresentation.ValidatePackage(snapshot.Bytes, package);
            cancellationToken.ThrowIfCancellationRequested();
            canEdit = canEdit && !package.IsReadOnly();
            var result = new PowerPointDocumentResult(PowerPointDocumentStatus.Success, Version: version, CanEdit: canEdit);

            if (command.Operation == PowerPointDocumentOperation.ListSlides)
                return (result with { Slides = package.ListSlides() }, null);
            if (command.Operation == PowerPointDocumentOperation.ReadSlide)
                return (result with { Slide = package.ReadSlide(command.SlideId!.Value) }, null);
            if (!canEdit)
                return (new(PowerPointDocumentStatus.Unsupported,
                    "Signed or protected presentations cannot be edited.", version, false), null);

            switch (command.Operation)
            {
                case PowerPointDocumentOperation.SetShapeText:
                    package.SetShapeText(command.SlideId!.Value, command.ShapeId!.Value,
                        PowerPointPresentation.NormalizeText(command.Text!));
                    break;
                case PowerPointDocumentOperation.SetSlideNotes:
                    package.SetSlideNotes(command.SlideId!.Value, PowerPointPresentation.NormalizeText(command.Text!));
                    break;
                case PowerPointDocumentOperation.AddSlide:
                    result = result with { AddedSlideId = package.AddSlide(package.SelectLayout(command.LayoutFromSlideId)) };
                    break;
                case PowerPointDocumentOperation.DeleteSlide:
                    package.DeleteSlide(command.SlideId!.Value);
                    break;
            }

            cancellationToken.ThrowIfCancellationRequested();
            return (result, package.HasChanges ? package.Save() : null);
        }
        catch (KeyNotFoundException)
        {
            return (new(PowerPointDocumentStatus.NotFound, "The specified slide or shape was not found.", version, canEdit), null);
        }
        catch (Exception error) when (IsPackageError(error) || error is InvalidOperationException)
        {
            return (new(PowerPointDocumentStatus.Unsupported, "The command cannot process this PowerPoint presentation.",
                version), null);
        }
        catch (IOException)
        {
            return (new(PowerPointDocumentStatus.RequestFailed, "The PowerPoint presentation could not be read.", version), null);
        }
    }

    internal static bool IsPackageError(Exception error) => error is InvalidDataException or OpenXmlPackageException or
        XmlException or ArgumentException or FormatException or OverflowException or NotSupportedException;
}
