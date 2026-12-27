using CellBridge.FssHttpB;

namespace CellBridge.Storage.Abstractions;

/// <summary>Version-bound canonical graph root used to reproduce the exact package bytes.</summary>
public sealed record DocumentPackageRoot(IndexedGraphScope Scope, ExtendedId StorageIndex,
    IndexedCellId Cell, ExtendedId Revision, ExtendedId RootObject);

/// <summary>A package is a derived representation, never a physical content-store key.</summary>
public sealed record DocumentPackage(Guid ResourceId, long LifecycleGeneration,
    ulong RevisionNumber, int ReconstructionVersion, DocumentPackageRoot Root, long Length, string Sha256)
{
    public const int CurrentReconstructionVersion = 1;

    internal void ValidateDescriptor(long maxDocumentBytes)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxDocumentBytes);
        if (ReconstructionVersion != CurrentReconstructionVersion ||
            ResourceId != Root.Scope.ResourceId || LifecycleGeneration != Root.Scope.LifecycleGeneration ||
            Root.Scope.TargetPartition != 0 || RevisionNumber == 0 || Length < 0 ||
            Sha256.Length != 64 || Sha256.Any(c => !(c is >= '0' and <= '9' or >= 'a' and <= 'f')))
            throw new StorageCorruptionException("Invalid or unsupported package reconstruction descriptor.");
        StorageLimits.Check("document bytes", Length, maxDocumentBytes);
    }
}

public interface IDocumentPackageReader
{
    /// <summary>Returns verified bytes for this immutable version. Authorization belongs to the caller.</summary>
    ValueTask<Stream> OpenReadAsync(DocumentPackage package, CancellationToken cancellationToken = default);
}

/// <summary>Produces a verified seekable scratch stream. Closing it removes the temporary package.</summary>
public sealed class GraphDocumentPackageReader : IDocumentPackageReader
{
    private readonly Func<DocumentPackage, CancellationToken, ValueTask<ResolvedFileGraph>> loadFile;
    private readonly long maxDocumentBytes;

    public GraphDocumentPackageReader(
        Func<DocumentPackage, CancellationToken, ValueTask<IReadOnlyList<IndexedObjectBinding>>> readBindings,
        Func<IndexedGraphScope, ExtendedId, CancellationToken, ValueTask<DataElement>> readElement,
        long maxDocumentBytes)
        : this(async (package, ct) => await IndexedDocumentGraph.LoadFileAsync(package.Root,
            await readBindings(package, ct), readElement, ct), maxDocumentBytes) { }

    internal GraphDocumentPackageReader(Func<DocumentPackage, CancellationToken, ValueTask<ResolvedFileGraph>> loadFile,
        long maxDocumentBytes)
    {
        this.loadFile = loadFile;
        this.maxDocumentBytes = maxDocumentBytes;
    }

    internal static string ScratchFilePrefix { get; } = $"cellbridge-package-{Environment.ProcessId}-";

    public async ValueTask<Stream> OpenReadAsync(DocumentPackage package, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        package.ValidateDescriptor(maxDocumentBytes);
        var stream = ConfidentialFileSystem.CreateFile(Path.Combine(Path.GetTempPath(), ScratchFilePrefix + Guid.NewGuid().ToString("N")),
            options: FileOptions.Asynchronous | FileOptions.DeleteOnClose, bufferSize: 4096);
        try
        {
            var file = await loadFile(package, cancellationToken);
            var (length, hash) = await IndexedDocumentGraph.WritePackageAsync(file, stream, maxDocumentBytes, cancellationToken);
            if (length != package.Length || hash != package.Sha256)
                throw new StorageCorruptionException("Derived package disagrees with its recorded length or digest.");
            return stream;
        }
        catch
        {
            await stream.DisposeAsync();
            throw;
        }
    }
}
