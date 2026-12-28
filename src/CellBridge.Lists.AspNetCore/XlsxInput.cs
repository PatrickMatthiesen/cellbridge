using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using CellBridge.Lists;

namespace CellBridge.Lists.AspNetCore;

internal sealed class XlsxInput : IDisposable
{
    private const int MaxPackageBytes = 2 * 1024 * 1024;
    private const int MaxXmlBytes = 8 * 1024 * 1024;
    private const int MaxEntries = 128;
    private const int MaxCellChars = 32767;
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace Package = "http://schemas.openxmlformats.org/package/2006/relationships";

    private readonly ZipArchive _archive;
    private readonly CancellationToken _ct;
    private readonly string _worksheet;
    private readonly string[] _strings;
    private int _remainingXml = MaxXmlBytes;
    public bool Date1904 { get; }

    internal static XlsxInput Open(string encoded, string? sheet, CancellationToken ct)
    {
        if (encoded.Length > 4 * ((MaxPackageBytes + 2) / 3)) throw PackageLimit();
        var bytes = Convert.FromBase64String(encoded);
        if (bytes.Length > MaxPackageBytes) throw PackageLimit();
        var archive = new ZipArchive(new MemoryStream(bytes, writable: false));
        try { return new XlsxInput(archive, sheet, ct); }
        catch { archive.Dispose(); throw; }
    }

    private XlsxInput(ZipArchive archive, string? sheet, CancellationToken ct)
    {
        _archive = archive;
        _ct = ct;
        if (archive.Entries.Count > MaxEntries) throw PackageLimit();
        var names = new HashSet<string>(StringComparer.Ordinal);
        long remaining = MaxXmlBytes;
        foreach (var part in archive.Entries)
        {
            if (!names.Add(part.FullName)) throw HttpState.Invalid();
            if (part.Length > remaining) throw PackageLimit();
            remaining -= part.Length;
        }

        var workbookPath = Target(Load("_rels/.rels"), "", "officeDocument", id: null) ?? throw HttpState.Invalid();
        var workbook = Load(workbookPath);
        if (workbook.Name != Main + "workbook") throw HttpState.Invalid();
        Date1904 = (string?)workbook.Element(Main + "workbookPr")?.Attribute("date1904") is "1" or "true";
        var selected = workbook.Element(Main + "sheets")?.Elements(Main + "sheet")
            .FirstOrDefault(candidate => sheet is null || (string?)candidate.Attribute("name") == sheet);
        var sheetId = (string?)selected?.Attribute(Office + "id") ?? throw HttpState.Invalid();
        var slash = workbookPath.LastIndexOf('/') + 1;
        var parent = workbookPath[..slash];
        var relations = Load(parent + "_rels/" + workbookPath[slash..] + ".rels");
        _worksheet = Target(relations, parent, "worksheet", sheetId) ?? throw HttpState.Invalid();
        _strings = Target(relations, parent, "sharedStrings", id: null) is { } shared ? LoadStrings(shared) : [];
    }

    internal IEnumerable<SpreadsheetRow> ReadRows()
    {
        using var reader = OpenReader(_worksheet);
        reader.MoveToContent();
        if (reader.LocalName != "worksheet" || reader.NamespaceURI != Main.NamespaceName) throw HttpState.Invalid();
        var previousRow = 0;
        var sheetData = false;
        while (reader.Read())
        {
            if (reader.Depth == 1 && reader.LocalName == "sheetData" && reader.NamespaceURI == Main.NamespaceName)
                sheetData = reader.NodeType == XmlNodeType.Element && !reader.IsEmptyElement;
            if (!sheetData || reader.Depth != 2 || reader.NodeType != XmlNodeType.Element ||
                reader.LocalName != "row" || reader.NamespaceURI != Main.NamespaceName) continue;

            using var subtree = reader.ReadSubtree();
            var row = XElement.Load(subtree, LoadOptions.PreserveWhitespace);
            var rowNumber = (string?)row.Attribute("r") is { } number
                ? PositiveInt(number)
                : previousRow + 1;
            if (rowNumber <= previousRow || rowNumber > 1_048_576) throw HttpState.Invalid();
            previousRow = rowNumber;
            var cells = new List<SpreadsheetCell>();
            foreach (var cell in row.Elements(Main + "c"))
            {
                var index = (string?)cell.Attribute("r") is { } address ? ColumnIndex(address, rowNumber) : cells.Count;
                if (index >= SpreadsheetInput.MaxColumns) throw new ListException(ListFailure.Limit, "The spreadsheet exceeds the column limit.");
                if (index < cells.Count) throw HttpState.Invalid();
                while (cells.Count < index) cells.Add(default);
                cells.Add(ReadCell(cell));
            }
            yield return new(rowNumber, cells);
        }
    }

    private SpreadsheetCell ReadCell(XElement cell)
    {
        if (cell.Element(Main + "f") is not null) return new(null, SpreadsheetCellKind.Formula);
        var value = cell.Element(Main + "v")?.Value;
        var result = (string?)cell.Attribute("t") switch
        {
            "inlineStr" when cell.Element(Main + "is") is { } inline => new SpreadsheetCell(ReadRichText(inline)),
            "s" when int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out var index) &&
                index >= 0 && index < _strings.Length => new(_strings[index]),
            "b" when value is "0" or "1" => new(value == "1" ? "true" : "false"),
            null or "n" => value is null or "" ? default : new(value, SpreadsheetCellKind.Number),
            "str" or "d" => new(value),
            _ => new(null, SpreadsheetCellKind.Error),
        };
        return result.Text?.Length > MaxCellChars
            ? throw new ListException(ListFailure.Limit, "XLSX cell text exceeds 32767 UTF-16 units.")
            : result;
    }

    private string[] LoadStrings(string path)
    {
        using var reader = OpenReader(path);
        reader.MoveToContent();
        if (reader.LocalName != "sst" || reader.NamespaceURI != Main.NamespaceName) throw HttpState.Invalid();
        var strings = new List<string>();
        while (reader.Read())
        {
            if (reader.Depth != 1 || reader.NodeType != XmlNodeType.Element ||
                reader.LocalName != "si" || reader.NamespaceURI != Main.NamespaceName) continue;
            if (strings.Count == ListSpreadsheetExchange.MaxWriteRows * SpreadsheetInput.MaxColumns + SpreadsheetInput.MaxColumns)
                throw PackageLimit();
            using var subtree = reader.ReadSubtree();
            strings.Add(ReadRichText(XElement.Load(subtree, LoadOptions.PreserveWhitespace)));
        }
        return strings.ToArray();
    }

    private static string ReadRichText(XElement cell)
    {
        var text = new StringBuilder();
        foreach (var child in cell.Elements())
        {
            var run = child.Name == Main + "r" ? child.Element(Main + "t") : child.Name == Main + "t" ? child : null;
            if (run is null) continue;
            // Escapes belong to each text run, not to the concatenated display string.
            XmlDisplayText.AppendDecoded(text, run.Value);
            if (text.Length > MaxCellChars) throw new ListException(ListFailure.Limit, "XLSX cell text exceeds 32767 UTF-16 units.");
        }
        return text.ToString();
    }

    private XElement Load(string path)
    {
        using var reader = OpenReader(path);
        return XDocument.Load(reader).Root ?? throw HttpState.Invalid();
    }

    private XmlReader OpenReader(string path)
    {
        var part = _archive.GetEntry(path) ?? throw HttpState.Invalid();
        var stream = new PartStream(this, part.Open());
        return XmlReader.Create(stream, new XmlReaderSettings
        {
            CloseInput = true, DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null,
            MaxCharactersInDocument = MaxXmlBytes,
        });
    }

    private static string? Target(XElement relations, string parent, string type, string? id)
    {
        if (relations.Name != Package + "Relationships") throw HttpState.Invalid();
        var matches = relations.Elements(Package + "Relationship")
            .Where(item => (string?)item.Attribute("Type") == Office.NamespaceName + "/" + type &&
                (id is null || (string?)item.Attribute("Id") == id)).Take(2).ToArray();
        if (matches.Length == 0) return null;
        if (matches.Length != 1 || (string?)matches[0].Attribute("TargetMode") is not (null or "Internal") ||
            (string?)matches[0].Attribute("Target") is not { Length: > 0 } target ||
            target.IndexOfAny(['\\', ':', '?', '#', '%']) >= 0)
            throw HttpState.Invalid();

        var path = target.StartsWith('/') ? target[1..] : parent + target;
        if (path.Split('/').Any(segment => segment is "" or "." or "..")) throw HttpState.Invalid();
        return path;
    }

    private static int ColumnIndex(string address, int row)
    {
        var position = 0;
        var column = 0;
        while (position < address.Length && address[position] is >= 'A' and <= 'Z')
        {
            if (position == 3) throw HttpState.Invalid();
            column = column * 26 + address[position++] - 'A' + 1;
        }
        if (column == 0 || PositiveInt(address.AsSpan(position)) != row) throw HttpState.Invalid();
        return column - 1;
    }

    private static int PositiveInt(ReadOnlySpan<char> text) =>
        int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var value) && value > 0
            ? value
            : throw HttpState.Invalid();

    private static ListException PackageLimit() => new(ListFailure.Limit, "The XLSX package exceeds the upload limit.");

    public void Dispose() => _archive.Dispose();

    private sealed class PartStream(XlsxInput owner, Stream part) : Stream
    {
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));
        public override int Read(Span<byte> buffer)
        {
            owner._ct.ThrowIfCancellationRequested();
            var read = part.Read(buffer[..Math.Min(buffer.Length, owner._remainingXml + 1)]);
            owner._remainingXml -= read;
            if (owner._remainingXml < 0) throw PackageLimit();
            return read;
        }
        public override void Flush() => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        protected override void Dispose(bool disposing)
        {
            if (disposing) part.Dispose();
            base.Dispose(disposing);
        }
    }
}
