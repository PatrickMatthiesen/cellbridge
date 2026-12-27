using System.IO.Packaging;
using System.Xml;
using System.Xml.Linq;

namespace CellBridge.Client;

// Package validates OPC relationships and part-name collisions. The SDK opens
// only the typed parts it needs. Edits are isolated from the selected revision.
internal sealed class OfficePackageView(RawOfficeZip zip, XDocument manifest, OfficePackageEdit? edit = null)
    : Package(edit is null ? FileAccess.Read : FileAccess.ReadWrite)
{
    internal const string ContentTypesPath = "[Content_Types].xml";
    private static readonly XNamespace Types = "http://schemas.openxmlformats.org/package/2006/content-types";

    internal static XDocument ReadManifest(RawOfficeZip zip, PackageMemoryBudget budget, int maxDepth = 128)
    {
        var manifest = zip.ReadXml(ContentTypesPath, budget, maxDepth, static node =>
        {
            if (node.NodeType == XmlNodeType.CDATA || node.NodeType == XmlNodeType.Element && node.Prefix.Length != 0)
                throw new InvalidDataException("The package has an invalid content types manifest.");
        });
        if (manifest.Declaration?.Encoding is { Length: > 0 } encoding &&
            !encoding.Equals("utf-8", StringComparison.OrdinalIgnoreCase) &&
            !encoding.Equals("utf-16", StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("The package has an unsupported content types encoding.");
        return manifest;
    }

    internal static Package Open(RawOfficeZip zip, PackageMemoryBudget budget, XDocument? manifest = null)
    {
        // The OPC interleaved ZIP representation can split one part across multiple entries.
        // Let the standard ZIP package reader handle those uncommon packages.
        if (zip.PartPaths.Any(IsInterleavedPiece))
        {
            return Package.Open(zip.OpenPackageStream(), FileMode.Open, FileAccess.Read);
        }

        return OpenParts(new OfficePackageView(zip, manifest ?? ReadManifest(zip, budget)));
    }

    internal static Package OpenParts(OfficePackageView view)
    {
        try
        {
            // Eagerly apply the same part validation as Package.Open.
            view.GetParts();
            return view;
        }
        catch
        {
            view.Close();
            throw;
        }
    }

    protected override PackagePart[] GetPartsCore()
    {
        var root = manifest.Root;
        if (root?.Name != Types + "Types" || root.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
            HasNonWhitespaceText(root))
            throw new InvalidDataException("The package has an invalid content types manifest.");

        var defaults = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var overrides = new Dictionary<string, RawPart>(StringComparer.OrdinalIgnoreCase);
        foreach (var declaration in root.Elements())
        {
            var contentType = (string?)declaration.Attribute("ContentType");
            if (contentType is null || declaration.HasElements || HasNonWhitespaceText(declaration) ||
                declaration.Attributes().Count(attribute => !attribute.IsNamespaceDeclaration) != 2)
                throw new InvalidDataException("The package has an invalid content type declaration.");

            if (declaration.Name == Types + "Default" &&
                (string?)declaration.Attribute("Extension") is { Length: > 0 } extension)
            {
                // PackagePart applies the OPC URI and media type grammar, including to unused declarations.
                var part = new RawPart(this, "part." + extension, contentType);
                if (!defaults.TryAdd(Extension(part.Uri.OriginalString).ToString(), part.ContentType))
                    throw new InvalidDataException("The package has duplicate default content types.");
            }
            else if (declaration.Name == Types + "Override" &&
                (string?)declaration.Attribute("PartName") is { Length: > 1 } name && name[0] == '/')
            {
                var path = name[1..];
                var part = new RawPart(this, zip.FindPartPath(path) ?? path, contentType);
                if (!overrides.TryAdd(path, part))
                    throw new InvalidDataException("The package has duplicate content type overrides.");
            }
            else
                throw new InvalidDataException("The package has an invalid content type declaration.");
        }

        var parts = new List<PackagePart>();
        var defaultLookup = defaults.GetAlternateLookup<ReadOnlySpan<char>>();
        foreach (var path in edit?.PartPaths ?? zip.PartPaths)
        {
            if (path.Length == 0 || path[0] == '/' || path[^1] == '/' ||
                path.StartsWith(ContentTypesPath, StringComparison.OrdinalIgnoreCase))
                continue;
            if (overrides.TryGetValue(path, out var overridden))
                parts.Add(overridden);
            else if (defaultLookup.TryGetValue(Extension(path), out var contentType))
            {
                // Like ZipPackage, ignore physical entries that are not valid OPC parts.
                try { parts.Add(new RawPart(this, path, contentType)); }
                catch (ArgumentException) { }
            }
        }
        return parts.ToArray();
    }

    private static bool HasNonWhitespaceText(XElement element) =>
        element.Nodes().OfType<XText>().Any(text => text.Value.AsSpan().IndexOfAnyExcept(" \t\r\n") >= 0);

    private static ReadOnlySpan<char> Extension(string path) => Path.GetExtension(path.AsSpan()).TrimStart('.');

    internal static bool IsInterleavedPiece(string path)
    {
        var suffix = path.LastIndexOf("/[", StringComparison.Ordinal);
        if (suffix < 1 || !path.EndsWith(".piece", StringComparison.OrdinalIgnoreCase))
            return false;
        var piece = path.AsSpan(suffix + 2, path.Length - suffix - 8);
        if (piece.EndsWith(".last", StringComparison.OrdinalIgnoreCase))
            piece = piece[..^5];
        return piece.Length > 1 && piece[^1] == ']' &&
            piece[..^1].IndexOfAnyExceptInRange('0', '9') < 0;
    }

    // GetParts loaded all parts into the base class lookup.
    protected override PackagePart? GetPartCore(Uri partUri) => null;
    protected override PackagePart CreatePartCore(Uri partUri, string contentType, CompressionOption compressionOption)
    {
        var path = partUri.OriginalString[1..];
        var part = new RawPart(this, path, contentType);
        (edit ?? throw new NotSupportedException()).Create(path, contentType);
        return part;
    }
    protected override void DeletePartCore(Uri partUri) =>
        (edit ?? throw new NotSupportedException()).Delete(partUri.OriginalString[1..]);
    protected override void FlushCore() { }

    private Stream OpenStream(string path, FileMode mode, FileAccess access)
    {
        if (access == FileAccess.Read && mode is FileMode.Open or FileMode.OpenOrCreate)
            return edit?.ReadChanged(path) ?? new PartStream(zip, path);
        return (edit ?? throw new NotSupportedException()).OpenWriter(path, mode);
    }

    private sealed class RawPart(OfficePackageView owner, string path, string contentType)
        : PackagePart(owner, new Uri("/" + path, UriKind.Relative), contentType)
    {
        protected override Stream GetStreamCore(FileMode mode, FileAccess access) => owner.OpenStream(path, mode, access);
    }

    // The SDK queries Length even when the entry's decompression stream cannot report it.
    private sealed class PartStream(RawOfficeZip zip, string path) : Stream
    {
        private readonly Stream _stream = zip.OpenPart(path);
        public override bool CanRead => _stream.CanRead;
        public override bool CanSeek => _stream.CanSeek;
        public override bool CanWrite => false;
        public override long Length => zip.PartLength(path);
        public override long Position { get => _stream.Position; set => _stream.Position = value; }
        public override int Read(byte[] buffer, int offset, int count) => _stream.Read(buffer, offset, count);
        public override int Read(Span<byte> buffer) => _stream.Read(buffer);
        public override long Seek(long offset, SeekOrigin origin) => _stream.Seek(offset, origin);
        public override void Flush() => _stream.Flush();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();

        protected override void Dispose(bool disposing)
        {
            if (disposing)
                _stream.Dispose();
            base.Dispose(disposing);
        }
    }
}
