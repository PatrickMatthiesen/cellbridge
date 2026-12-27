using System.IO.Packaging;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Xml.Linq;

namespace CellBridge.Client;

/// <summary>
/// Collect the OPC parts written by the Open XML SDK. Unopened parts stay in
/// the parent ZIP, including when a chart calculation reopens the edited view.
/// </summary>
internal sealed class OfficePackageEdit(RawOfficeZip zip, OfficePackageLimits limits, PackageMemoryBudget budget)
{
    private static readonly XNamespace Types = "http://schemas.openxmlformats.org/package/2006/content-types";
    private readonly XDocument _manifest = OfficePackageView.ReadManifest(zip, budget);
    private readonly Dictionary<string, ReadOnlyMemory<byte>> _writes = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _removed = new(StringComparer.OrdinalIgnoreCase);
    private bool _manifestChanged;

    internal Package Open() => OfficePackageView.OpenParts(new(zip, _manifest, this));

    internal IEnumerable<string> PartPaths => zip.PartPaths.Where(path => !_removed.Contains(path))
        .Concat(_writes.Keys.Where(path => !zip.Contains(path)));

    internal MemoryStream Save()
    {
        var xml = new Dictionary<string, XDocument>();
        if (_manifestChanged) xml.Add(OfficePackageView.ContentTypesPath, _manifest);
        return zip.RewriteForEditor(xml, _removed, limits, budget, sdkParts: _writes);
    }

    internal void Create(string path, string contentType)
    {
        if (path.Equals(OfficePackageView.ContentTypesPath, StringComparison.OrdinalIgnoreCase) ||
            zip.Contains(path) && !_removed.Remove(path) || !_writes.TryAdd(path, ReadOnlyMemory<byte>.Empty))
            throw new InvalidDataException("A new package part conflicts with an existing ZIP record.");
        var root = _manifest.Root!;
        var extension = Path.GetExtension(path).TrimStart('.');
        var existing = Override(path);
        if (existing is not null)
        {
            existing.SetAttributeValue("ContentType", contentType);
        }
        else
        {
            if (root.Elements(Types + "Default").Any(e =>
                    string.Equals((string?)e.Attribute("Extension"), extension, StringComparison.OrdinalIgnoreCase) &&
                    (string?)e.Attribute("ContentType") == contentType))
                return;
            root.Add(new XElement(Types + "Override", new XAttribute("PartName", "/" + path),
                new XAttribute("ContentType", contentType)));
        }
        _manifestChanged = true;
    }

    internal void Delete(string path)
    {
        _writes.Remove(path);
        if (zip.FindPartPath(path) is { } original) _removed.Add(original);
        if (Override(path) is not { } entry) return;
        entry.Remove();
        _manifestChanged = true;
    }

    private XElement? Override(string path)
    {
        var partName = "/" + path;
        return _manifest.Root!.Elements(Types + "Override")
            .FirstOrDefault(e => string.Equals((string?)e.Attribute("PartName"), partName, StringComparison.OrdinalIgnoreCase));
    }

    internal Stream? ReadChanged(string path)
    {
        if (!_writes.TryGetValue(path, out var bytes)) return null;
        if (!MemoryMarshal.TryGetArray(bytes, out var segment))
            throw new InvalidOperationException("Expected an owned part buffer.");
        return new MemoryStream(segment.Array!, segment.Offset, segment.Count, writable: false);
    }

    internal Stream OpenWriter(string path, FileMode mode)
    {
        var writer = new PartWriter(limits, budget, bytes =>
        {
            if (_removed.Contains(path)) return;
            // AutoSave can serialize an opened but unmodified XML part.
            if (zip.TryGetValidatedEntry(path) is { } original && original.UncompressedBytes == bytes.Length &&
                Convert.ToHexStringLower(SHA256.HashData(bytes.Span)) == original.UncompressedSha256)
                _writes.Remove(path);
            else _writes[path] = bytes;
        });
        if (mode is FileMode.Open or FileMode.OpenOrCreate or FileMode.Append)
        {
            using var source = ReadChanged(path) ?? zip.OpenPart(path);
            source.CopyTo(writer);
            if (mode != FileMode.Append) writer.Position = 0;
        }
        return writer;
    }

    private sealed class PartWriter(OfficePackageLimits limits, PackageMemoryBudget budget,
        Action<ReadOnlyMemory<byte>> complete) : MemoryStream
    {
        private long _charged;
        private void Reserve(long end)
        {
            if (end > limits.MaxPartBytes || end > limits.MaxExpandedBytes)
                throw new InvalidDataException("The edited part exceeds the package part size limit.");
            if (end <= _charged) return;
            // Allow for growth and the compressed replacement record.
            budget.Charge(checked((end - _charged) * 3));
            _charged = end;
        }

        public override void SetLength(long value) { Reserve(value); base.SetLength(value); }
        public override void WriteByte(byte value) { Reserve(Position + 1); base.WriteByte(value); }
        public override void Write(ReadOnlySpan<byte> buffer)
        {
            Reserve(Position + buffer.Length);
            base.Write(buffer);
        }
        public override void Write(byte[] buffer, int offset, int count)
        {
            Reserve(Position + count);
            base.Write(buffer, offset, count);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && CanWrite) complete(GetBuffer().AsMemory(0, checked((int)Length)));
            base.Dispose(disposing);
        }
    }
}
