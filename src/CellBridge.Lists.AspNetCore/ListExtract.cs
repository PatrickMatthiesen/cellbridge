using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Xml;
using CellBridge.Lists;
using Microsoft.AspNetCore.Http;

namespace CellBridge.Lists.AspNetCore;

internal static class ListExtract
{
    internal static IReadOnlyList<ListField> Projection(ListDefinition definition, string? fields)
    {
        if (fields is null) return definition.Fields.Where(f => f.Display?.Hidden != true).OrderBy(f => f.Display?.Order ?? 0).ToArray();
        var ids = fields.Split(',').Select(x => Guid.TryParse(x, out var id) ? id : throw HttpState.Invalid()).ToArray();
        if (ids.Length > definition.Fields.Count || ids.Distinct().Count() != ids.Length) throw HttpState.Invalid();
        return ids.Select(id => definition.Fields.SingleOrDefault(f => f.Id == id) ?? throw HttpState.Invalid()).ToArray();
    }

    internal static async Task<IResult> Export(HttpState s, bool xlsx)
    {
        s.CheckQuery("fields", "limit", "filter", "sort", "cursor");
        var definition = await s.Definition();
        var projection = s.SingleQuery("fields");
        var fields = Projection(definition, projection);
        var limitText = s.SingleQuery("limit");
        var limit = limitText is null ? s.Options.Limits.MaxPageSize : int.TryParse(limitText, out var n) ? n : throw HttpState.Invalid();
        var filter = s.SingleQuery("filter");
        var sort = s.SingleQuery("sort");
        var query = filter is null && sort is null
            ? new ListQuery(Limit: limit)
            : ODataFeed.ParseQuery(definition.Fields.ToDictionary(ODataFeed.FieldName), filter, sort, s.Options.Limits.MaxFilters, limit);
        var purpose = "export:" + projection;
        var applied = s.Query(query, s.SingleQuery("cursor"), definition, purpose);
        var page = await s.Engine.QueryAsync(s.Actor, s.Workspace, s.List, applied, s.Ct);
        s.CheckSchema(definition, page);
        var columns = Columns(fields);
        if (xlsx) ValidateWorksheet(columns, page.Records, s.Ct);

        var headers = s.Context.Response.Headers;
        if (s.Cursor(query, definition, page.NextRecordId, purpose) is { } cursor)
            headers["X-CellBridge-Export-Next-Cursor"] = cursor;
        headers["X-CellBridge-Export-Limit"] = limit.ToString(CultureInfo.InvariantCulture);
        headers["X-CellBridge-Export-Has-More"] = page.NextRecordId is null ? "false" : "true";
        headers["X-CellBridge-Schema-Version"] = page.SchemaVersion.ToString(CultureInfo.InvariantCulture);
        return xlsx
            ? Results.Stream(stream => Xlsx(stream, columns, page.Records.ToAsyncEnumerable(), s.Ct),
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "records.xlsx")
            : Results.Stream(stream => Csv(stream, columns, page.Records.ToAsyncEnumerable(), s.Ct), "text/csv; charset=utf-8", "records.csv");
    }

    private readonly record struct Column(string Key, string Name, ListFieldType Type, string? CurrencyCode);

    private static Column[] Columns(IReadOnlyList<ListField> fields) =>
        fields.Select(field => new Column(field.Id.ToString(), field.Name, field.Type, field.CurrencyCode)).ToArray();

    internal static Task Write(Stream stream, IReadOnlyList<ListField> fields, IAsyncEnumerable<ListRecord> records,
        bool xlsx, CancellationToken ct) => xlsx
            ? Xlsx(stream, Columns(fields), records, ct, distinguishEmptyText: true)
            : Csv(stream, Columns(fields), records, ct, distinguishEmptyText: true);

    private static async Task Csv(Stream stream, Column[] columns, IAsyncEnumerable<ListRecord> records, CancellationToken ct,
        bool distinguishEmptyText = false)
    {
        await using var writer = new StreamWriter(stream, new UTF8Encoding(false), leaveOpen: true);
        await writer.WriteAsync("id,number");
        foreach (var column in columns) await Quote(column.Name, true);
        await writer.WriteAsync("\r\n");
        await foreach (var record in records.WithCancellation(ct))
        {
            ct.ThrowIfCancellationRequested();
            await writer.WriteAsync(record.Id.ToString());
            await writer.WriteAsync(',');
            await writer.WriteAsync(record.Number.ToString(CultureInfo.InvariantCulture));
            foreach (var column in columns)
            {
                var node = record.Values[column.Key];
                if (node is not null || !distinguishEmptyText)
                    await Quote(CellText(column, node), !Numeric(column.Type) && column.Type != ListFieldType.Boolean);
                else
                    await writer.WriteAsync(',');
            }
            await writer.WriteAsync("\r\n");
        }

        async ValueTask Quote(string text, bool protectFormula)
        {
            // Quoting alone does not prevent spreadsheet formula execution.
            var trimmed = text.AsSpan().TrimStart();
            var prefix = protectFormula && (!trimmed.IsEmpty && "=+-@".Contains(trimmed[0])
                || text.StartsWith('\t') || text.StartsWith('\r') || text.StartsWith('\n'));
            await writer.WriteAsync(prefix ? ",\"'" : ",\"");
            await writer.WriteAsync(text.Replace("\"", "\"\"").AsMemory(), ct);
            await writer.WriteAsync('"');
        }
    }

    internal static string Text(JsonNode? value)
    {
        if (value is null) return "";
        if (value is JsonValue scalar)
        {
            if (scalar.TryGetValue<string>(out var text)) return text;
            if (scalar.TryGetValue<bool>(out var flag)) return flag ? "true" : "false";
            if (scalar.TryGetValue<JsonElement>(out var element)) return element.GetRawText();
        }
        return value.ToJsonString();
    }

    private static bool Numeric(ListFieldType type) =>
        type is ListFieldType.Integer or ListFieldType.Decimal or ListFieldType.Duration;

    private static string CellText(Column column, JsonNode? value)
    {
        if (value is null) return "";
        return column.Type switch
        {
            ListFieldType.Money => column.CurrencyCode + " " + DecimalText(value),
            ListFieldType.Percentage => DecimalText(value) + "%",
            // JSON string literals keep opaque IDs exact and protect CSV cells
            // that would otherwise begin with a formula character.
            ListFieldType.Person or ListFieldType.Group => value.ToJsonString(),
            _ => Text(value)
        };
    }

    private static string DecimalText(JsonNode value) =>
        decimal.Parse(Text(value), NumberStyles.Float, CultureInfo.InvariantCulture).ToString("G29", CultureInfo.InvariantCulture);

    // Validate the entire projection before committing headers. A late oversized
    // cell must return a JSON 413 instead of a partial ZIP and a successful status.
    private static void ValidateWorksheet(Column[] columns, IReadOnlyList<ListRecord> records, CancellationToken ct)
    {
        foreach (var column in columns) CheckLength(column.Name);
        foreach (var record in records)
        {
            ct.ThrowIfCancellationRequested();
            foreach (var column in columns)
            {
                if (record.Values[column.Key] is not { } node) continue;
                var text = CellText(column, node);
                var numeric = Numeric(column.Type);
                if (numeric && !decimal.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out _))
                    throw new ListException(ListFailure.Unavailable, "Invalid numeric export value.");
                if (column.Type is ListFieldType.Date or ListFieldType.Timestamp)
                    _ = DateValue(column.Type, text);
                CheckLength(text, numeric);
            }
        }

        static void CheckLength(string text, bool numeric = false)
        {
            // Count original UTF-16 units before SpreadsheetML escaping.
            if (text.Length > 32767 && (!numeric || NeedsTextNumber(text)))
                throw new ListException(ListFailure.Limit, "XLSX cell text exceeds 32767 UTF-16 units.");
        }
    }

    private static async Task Xlsx(Stream stream, Column[] columns, IAsyncEnumerable<ListRecord> records, CancellationToken ct,
        bool distinguishEmptyText = false)
    {
        await using var zip = await ZipArchive.CreateAsync(stream, ZipArchiveMode.Create, true, null, ct);
        await Add("[Content_Types].xml", """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>""");
        await Add("_rels/.rels", """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>""");
        await Add("xl/workbook.xml", """<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Records" sheetId="1" r:id="rId1"/></sheets></workbook>""");
        await Add("xl/_rels/workbook.xml.rels", """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>""");
        await Add("xl/styles.xml", """<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf/><xf numFmtId="14" applyNumberFormat="1"/><xf numFmtId="22" applyNumberFormat="1"/></cellXfs></styleSheet>""");
        await using var worksheet = await zip.CreateEntry("xl/worksheets/sheet1.xml").OpenAsync(ct);
        await using var xml = XmlWriter.Create(worksheet, new XmlWriterSettings
        {
            Async = true, Encoding = new UTF8Encoding(false), NewLineHandling = NewLineHandling.Entitize
        });
        const string ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        await xml.WriteStartElementAsync(null, "worksheet", ns);
        await xml.WriteStartElementAsync(null, "sheetData", ns);
        await xml.WriteStartElementAsync(null, "row", ns);
        await Inline("id");
        await Inline("number");
        foreach (var column in columns) await Inline(column.Name);
        await xml.WriteEndElementAsync();
        await foreach (var record in records.WithCancellation(ct))
        {
            ct.ThrowIfCancellationRequested();
            await xml.WriteStartElementAsync(null, "row", ns);
            await Inline(record.Id.ToString());
            await Number(record.Number.ToString(CultureInfo.InvariantCulture));
            foreach (var column in columns)
            {
                var node = record.Values[column.Key];
                var text = CellText(column, node);
                if (node is null)
                {
                    if (distinguishEmptyText)
                    {
                        await xml.WriteStartElementAsync(null, "c", ns);
                        await xml.WriteEndElementAsync();
                    }
                    else await Inline("");
                }
                else if (Numeric(column.Type)) await Number(text);
                else if (column.Type == ListFieldType.Boolean) await Value(text == "true" ? "1" : "0", "t", "b");
                else if (column.Type is ListFieldType.Date or ListFieldType.Timestamp)
                {
                    var date = DateValue(column.Type, text);
                    if (date.Year < 1900 || date.Ticks % TimeSpan.TicksPerMillisecond != 0) await Inline(text);
                    else
                    {
                        var serial = date.ToOADate();
                        // Excel's 1900 date system includes a nonexistent leap day.
                        if (date < new DateTime(1900, 3, 1)) serial--;
                        await Value(serial.ToString("R", CultureInfo.InvariantCulture), "s", column.Type == ListFieldType.Date ? "1" : "2");
                    }
                }
                else await Inline(text);
            }
            await xml.WriteEndElementAsync();
        }
        await xml.WriteEndElementAsync();
        await xml.WriteEndElementAsync();

        async Task Add(string path, string content)
        {
            await using var entry = await zip.CreateEntry(path).OpenAsync(ct);
            await entry.WriteAsync(Encoding.UTF8.GetBytes(content), ct);
        }

        async Task Inline(string text)
        {
            if (text.Length > 32767)
                throw new ListException(ListFailure.Limit, "XLSX cell text exceeds 32767 UTF-16 units.");
            await xml.WriteStartElementAsync(null, "c", ns);
            await xml.WriteAttributeStringAsync(null, "t", null, "inlineStr");
            await xml.WriteStartElementAsync(null, "is", ns);
            await xml.WriteStartElementAsync(null, "t", ns);
            await xml.WriteAttributeStringAsync("xml", "space", null, "preserve");
            await xml.WriteStringAsync(XmlDisplayText.Encode(text));
            await xml.WriteEndElementAsync();
            await xml.WriteEndElementAsync();
            await xml.WriteEndElementAsync();
        }

        Task Number(string text) => NeedsTextNumber(text) ? Inline(text) : Value(text);

        async Task Value(string text, string? attribute = null, string? value = null)
        {
            await xml.WriteStartElementAsync(null, "c", ns);
            if (attribute is not null) await xml.WriteAttributeStringAsync(null, attribute, null, value);
            await xml.WriteElementStringAsync(null, "v", ns, text);
            await xml.WriteEndElementAsync();
        }
    }

    private static DateTime DateValue(ListFieldType type, string text) => type == ListFieldType.Date
        ? DateTime.ParseExact(text, "yyyy-MM-dd", CultureInfo.InvariantCulture)
        : DateTimeOffset.Parse(text, CultureInfo.InvariantCulture).UtcDateTime;

    // Excel stores at most 15 significant numeric digits. Text cells preserve
    // large identities and decimal precision without rounding.
    private static bool NeedsTextNumber(string text)
    {
        var number = decimal.Parse(text, NumberStyles.Float, CultureInfo.InvariantCulture);
        var digits = number.ToString("G29", CultureInfo.InvariantCulture).Replace("-", "").Replace(".", "").TrimStart('0');
        return digits.Length > 15;
    }
}
