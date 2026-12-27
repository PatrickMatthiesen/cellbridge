using System.Security.Cryptography;

namespace CellBridge.Storage.Abstractions;

// Only private, immutable save buffers can carry a digest across awaits. Public
// provider APIs take raw bytes and must establish their own content identity.
internal readonly struct PreparedContent
{
    internal byte[] Bytes { get; }
    internal ContentHandle Handle { get; }

    internal PreparedContent(byte[] ownedBytes)
    {
        Bytes = ownedBytes;
        var digest = Convert.ToHexStringLower(SHA256.HashData(ownedBytes));
        Handle = new(digest, ownedBytes.Length, digest);
    }
}

internal interface IPreparedContentWriter
{
    ValueTask WritePreparedAsync(PreparedContent[] batch, CancellationToken cancellationToken);
}

internal interface IPreparedDocumentPublisher : IAtomicDocumentPublisher
{
    ValueTask<PublicationResult> PublishPreparedAsync(PreparedDocumentPublication publication, IContentStore content,
        PreparedContent[] batch, CancellationToken cancellationToken);
}
