using CellBridge.Storage.Abstractions;

namespace CellBridge.Client;

internal sealed record OfficePackageRevision(string Revision, RawOfficeZip.Snapshot Package);

internal sealed class OfficePackageUpdate
{
    internal OfficePackageUpdate(byte[] bytes)
    {
        Bytes = bytes;
        Length = bytes.LongLength;
    }

    internal OfficePackageUpdate(CompositePackageStream edit)
    {
        Edit = edit;
        Length = edit.Length;
    }

    internal byte[]? Bytes { get; }
    internal CompositePackageStream? Edit { get; }
    internal long Length { get; }
}

// Trusted in-process transports select packages with the current request's authorization.
internal interface IHostOfficePackageTransport
{
    IDocumentRepository Repository { get; }

    // Return null when the current package still has the supplied storage root.
    ValueTask<ChunkMapStream?> ReadCurrentAsync(DocumentPackage? previous, int maxBytes,
        CancellationToken cancellationToken);

    ValueTask<ChunkMapStream> ReadAcceptedAsync(DocumentPackage package, CancellationToken cancellationToken);
}
