using System.Text;
using System.Xml;
using CellBridge.Lists;

namespace CellBridge.Lists.AspNetCore;

internal enum SpreadsheetCellKind { Text, Number, Formula, Error }
internal readonly record struct SpreadsheetCell(string? Text, SpreadsheetCellKind Kind = SpreadsheetCellKind.Text);
internal sealed record SpreadsheetRow(int Number, IReadOnlyList<SpreadsheetCell> Cells, string? Error = null);
internal sealed record SpreadsheetInput(IReadOnlyList<string> Headers, IReadOnlyList<SpreadsheetRow> Rows, bool Date1904)
{
    internal const int MaxColumns = 256;
    internal const int MaxCellChars = 65536;
    private const int MaxExpandedCellChars = 2 * 1024 * 1024;

    internal static SpreadsheetInput Read(string format, string data, string? sheet, CancellationToken ct)
    {
        if (format != "xlsx") return ReadRows(ReadDelimited(data, format == "tsv" ? '\t' : ',', ct), xlsx: false, date1904: false, ct);
        try
        {
            using var workbook = XlsxInput.Open(data, sheet, ct);
            return ReadRows(workbook.ReadRows(), xlsx: true, workbook.Date1904, ct);
        }
        catch (Exception exception) when (exception is InvalidDataException or XmlException or FormatException or NotSupportedException)
        {
            throw HttpState.Invalid();
        }
    }

    private static SpreadsheetInput ReadRows(IEnumerable<SpreadsheetRow> source, bool xlsx, bool date1904, CancellationToken ct)
    {
        using var rows = source.GetEnumerator();
        if (!rows.MoveNext()) throw HttpState.Invalid();
        var header = rows.Current;
        if (header.Cells.Count == 0 || header.Cells.All(IsBlank) || header.Cells.Any(
            cell => cell.Kind is SpreadsheetCellKind.Formula or SpreadsheetCellKind.Error ||
                (cell.Text is { } text && !ListValidation.IsWellFormedText(text))))
            throw HttpState.Invalid();

        var headers = header.Cells.Select(cell => cell.Text ?? "").ToArray();
        var dataRows = new List<SpreadsheetRow>();
        var charsLeft = MaxExpandedCellChars - headers.Sum(text => text.Length);
        if (charsLeft < 0) throw new ListException(ListFailure.Limit, "The spreadsheet exceeds the cell data limit.");
        var rowCount = 0;
        while (rows.MoveNext())
        {
            ct.ThrowIfCancellationRequested();
            if (++rowCount > ListSpreadsheetExchange.MaxWriteRows) throw ListSpreadsheetExchange.RowLimit();
            var row = rows.Current;
            foreach (var cell in row.Cells)
            {
                charsLeft -= cell.Text?.Length ?? 0;
                if (charsLeft < 0) throw new ListException(ListFailure.Limit, "The spreadsheet exceeds the cell data limit.");
            }
            if (row.Cells.All(IsBlank)) continue;
            dataRows.Add((xlsx ? row.Cells.Count > headers.Length : row.Cells.Count != headers.Length)
                ? row with { Error = "rowWidth" }
                : row);
        }
        return new(headers, dataRows, date1904);
    }

    private static bool IsBlank(SpreadsheetCell cell) => cell.Text is null && cell.Kind == SpreadsheetCellKind.Text;

    private static IEnumerable<SpreadsheetRow> ReadDelimited(string data, char separator, CancellationToken ct)
    {
        var row = 1;
        var cells = new List<SpreadsheetCell>();
        var field = new StringBuilder();
        var quoted = false;
        var closed = false;
        var start = data.StartsWith('\uFEFF') ? 1 : 0;
        for (var index = start; index < data.Length; index++)
        {
            if ((index & 4095) == 0) ct.ThrowIfCancellationRequested();
            var c = data[index];
            if (quoted)
            {
                if (c != '"') Append(c);
                else if (index + 1 < data.Length && data[index + 1] == '"')
                {
                    Append('"');
                    index++;
                }
                else
                {
                    quoted = false;
                    closed = true;
                }
            }
            else if (c == separator)
                FinishCell();
            else if (c is '\r' or '\n')
            {
                FinishCell();
                if (c == '\r' && index + 1 < data.Length && data[index + 1] == '\n') index++;
                yield return new(row++, cells.ToArray());
                cells.Clear();
            }
            else if (!closed && c == '"' && field.Length == 0)
                quoted = true;
            else if (closed || c == '"')
                throw HttpState.Invalid();
            else
                Append(c);
        }

        if (quoted) throw HttpState.Invalid();
        if (closed || field.Length != 0 || cells.Count != 0)
        {
            FinishCell();
            yield return new(row, cells.ToArray());
        }

        void Append(char value)
        {
            if (field.Length == MaxCellChars) throw new ListException(ListFailure.Limit, "A delimited cell exceeds the text limit.");
            field.Append(value);
        }

        void FinishCell()
        {
            if (cells.Count == MaxColumns) throw new ListException(ListFailure.Limit, "The spreadsheet exceeds the column limit.");
            cells.Add(new(closed || field.Length != 0 ? field.ToString() : null));
            field.Clear();
            closed = false;
        }
    }
}
