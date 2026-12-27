using CellBridge.Storage.Abstractions;

namespace CellBridge.Client;

internal sealed record OfficePackageRevision(string Revision, RawOfficeZip.Snapshot Package)
{
    // A logical ZIP slice can keep a larger physical element alive in the shared cache.
    // Reserve its worst-case cache size even if this revision has not been read yet.
    internal long RetainedBytes => Math.Max(Package.Length, Package.Stream?.MaxRetainedCacheBytes ?? 0);

    // The transport can have installed this snapshot before revision history
    // rejects it. Drop its cache while leaving the underlying snapshot readable.
    internal void ClearUnretainedCache()
    {
        if (Package.Stream is { MaxRetainedCacheBytes: > 0 } stream)
            stream.ClearElementCache();
    }
}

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
