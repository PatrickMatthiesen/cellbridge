using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Nodes;
using CellBridge.Lists;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Routing;

namespace CellBridge.Lists.AspNetCore;

internal static class ListSpreadsheetExchange
{
    internal const int MaxWriteRows = 256;

    internal static void MapRoutes(RouteGroupBuilder group,
        Action<RouteGroupBuilder, string, string, Func<HttpState, Task<IResult>>> map)
    {
        map(group, "POST", "/{listId:guid}/import/preview", s => Import(s, apply: false));
        map(group, "POST", "/{listId:guid}/import/apply", s => Import(s, apply: true));
        map(group, "POST", "/{listId:guid}/records/batch", Batch);
        map(group, "POST", "/{listId:guid}/export/full.csv", s => ListFullExport.Export(s, xlsx: false));
        map(group, "POST", "/{listId:guid}/export/full.xlsx", s => ListFullExport.Export(s, xlsx: true));
    }

    private static async Task<IResult> Import(HttpState s, bool apply)
    {
        s.CheckQuery();
        var definition = await WriteDefinition(s);
        var request = await s.Read<ImportRequest>();
        if (request.OperationId == Guid.Empty || request.SchemaVersion <= 0 ||
            request.Format is not ("csv" or "tsv" or "xlsx") || (request.Sheet is not null && request.Format != "xlsx"))
            throw HttpState.Invalid();
        // An older apply can replay a receipt using its original defaults.
        if (!apply || request.SchemaVersion > definition.SchemaVersion)
            CheckVersion(request.SchemaVersion, definition.SchemaVersion);

        var workbook = SpreadsheetInput.Read(request.Format, request.Data, request.Sheet, s.Ct);
        if (!apply && request.Columns.Count == 0)
        {
            CheckVersion(request.SchemaVersion, (await WriteDefinition(s)).SchemaVersion);
            return Results.Json(new { schemaVersion = definition.SchemaVersion, workbook.Headers, rows = Array.Empty<PreparedRow>() }, HttpState.Json);
        }
        var currentSchema = request.SchemaVersion == definition.SchemaVersion;
        var mapping = MapColumns(request.Columns, definition, workbook.Headers.Count, currentSchema);
        var prepared = new List<PreparedRow>(workbook.Rows.Count);
        foreach (var row in workbook.Rows)
        {
            s.Ct.ThrowIfCancellationRequested();
            var id = RecordId(s, request.OperationId, row.Number);
            prepared.Add(await Prepare(s, definition, row, id, mapping, workbook.Date1904, apply, currentSchema));
        }

        if (!apply)
        {
            CheckVersion(request.SchemaVersion, (await WriteDefinition(s)).SchemaVersion);
            return Results.Json(new
            {
                schemaVersion = definition.SchemaVersion, workbook.Headers,
                rows = prepared.Select(row => new
                {
                    row.Row, row.Id, status = row.Errors.Count == 0 ? "ready" : "invalid", row.Values, row.Errors
                })
            }, HttpState.Json);
        }

        var results = new List<RowResult>(prepared.Count);
        foreach (var row in prepared)
        {
            s.Ct.ThrowIfCancellationRequested();
            results.Add(row.Values is null
                ? new RowResult(row.Row, row.Id, "invalid", Errors: row.Errors)
                : await WriteRow(s, row.Row, row.Id, request.SchemaVersion, row.Values, null, null));
        }
        return Results.Json(new { schemaVersion = request.SchemaVersion, rows = results }, HttpState.Json);
    }

    private static async Task<IResult> Batch(HttpState s)
    {
        s.CheckQuery();
        await WriteDefinition(s);
        var request = await s.Read<BatchRequest>();
        if (request.Rows.Count > MaxWriteRows) throw RowLimit();
        if (request.SchemaVersion <= 0 || request.Rows.Count == 0) throw HttpState.Invalid();

        var ids = new HashSet<Guid>();
        var results = new List<RowResult>(request.Rows.Count);
        for (var index = 0; index < request.Rows.Count; index++)
        {
            s.Ct.ThrowIfCancellationRequested();
            var row = request.Rows[index];
            var number = index + 1;
            if (row is null || row.Id == Guid.Empty ||
                !(row.Values is not null && row.ExpectedRevision is null && row.Changes is null ||
                  row.Values is null && row.ExpectedRevision is > 0 && row.Changes is { Count: > 0 } &&
                  row.Changes.All(change => change is not null)))
            {
                results.Add(new RowResult(number, row?.Id, "invalid", Errors: [new("invalidOperation")]));
                continue;
            }
            if (!ids.Add(row.Id))
            {
                results.Add(new RowResult(number, row.Id, "invalid", Errors: [new("duplicateId")]));
                continue;
            }
            results.Add(await WriteRow(s, number, row.Id, request.SchemaVersion, row.Values, row.ExpectedRevision, row.Changes));
        }
        return Results.Json(new { schemaVersion = request.SchemaVersion, rows = results }, HttpState.Json);
    }

    private static async Task<RowResult> WriteRow(HttpState s, int row, Guid id, long schemaVersion,
        JsonObject? values, long? expectedRevision, IReadOnlyList<FieldChange>? changes)
    {
        try
        {
            if (values is not null)
            {
                var created = await s.Engine.CreateRecordAsync(s.Actor, s.Workspace, s.List, new(id, schemaVersion, values), s.Ct);
                return new(row, id, created.Replayed ? "replayed" : "created", created.Revision, created.Number);
            }
            var updated = await s.Engine.UpdateRecordAsync(s.Actor, s.Workspace, s.List, id,
                new(expectedRevision!.Value, schemaVersion, changes!), s.Ct);
            return new(row, id, "updated", updated.Revision, updated.Number);
        }
        catch (ListException exception) when (exception.Failure is ListFailure.Validation or ListFailure.Conflict or
            ListFailure.Limit or ListFailure.Forbidden or ListFailure.NotFound)
        {
            var (status, error) = exception.Failure switch
            {
                ListFailure.Conflict => ("conflict", "writeConflict"),
                ListFailure.Limit => ("limit", "writeLimit"),
                ListFailure.NotFound or ListFailure.Forbidden => ("notFound", "targetUnavailable"),
                _ => ("invalid", "invalidRecord"),
            };
            return new(row, id, status, Errors: [new(error)]);
        }
    }

    private static async Task<PreparedRow> Prepare(HttpState s, ListDefinition definition, SpreadsheetRow row, Guid id,
        IReadOnlyList<MappedColumn> mapping, bool date1904, bool apply, bool currentSchema)
    {
        if (row.Error is { } error) return new(row.Number, id, null, [new(error)]);
        var errors = new List<RowError>();
        for (var index = 0; index < row.Cells.Count; index++)
        {
            if (row.Cells[index].Kind is SpreadsheetCellKind.Formula or SpreadsheetCellKind.Error)
                errors.Add(new(row.Cells[index].Kind == SpreadsheetCellKind.Formula ? "formula" : "spreadsheetError", index + 1));
        }

        var values = new JsonObject();
        foreach (var (index, field) in mapping)
        {
            var cell = index < row.Cells.Count ? row.Cells[index] : default;
            if (cell.Kind is SpreadsheetCellKind.Formula or SpreadsheetCellKind.Error) continue;
            JsonNode? value;
            try
            {
                value = ConvertValue(cell, field, date1904);
                if (value is not null || (currentSchema && field.DefaultValue is null))
                    ListValidation.ValidateValue(field, value);
            }
            catch (Exception exception) when (exception is ListException or FormatException or JsonException or ArgumentException)
            {
                var blank = cell.Text is null || (cell.Text.Length == 0 && field.Type != ListFieldType.Text);
                errors.Add(new(blank && field.Required ? "required" : "invalidValue", index + 1, field.Id));
                continue;
            }
            if (value is not null)
                values.Add(field.Id.ToString(), value);
        }

        if (errors.Count != 0) return new(row.Number, id, null, errors);
        try
        {
            if (currentSchema)
            {
                var expanded = ListValidation.PrepareCreateValues(definition, values, s.Options.Limits);
                // Submit the original cells so receipt identity preserves omission.
                if (!apply) values = expanded;
            }
        }
        catch (ListException exception) when (exception.Failure is ListFailure.Limit or ListFailure.Validation)
        {
            return new(row.Number, id, null, [new(exception.Failure == ListFailure.Limit ? "recordLimit" : "invalidValue")]);
        }

        if (!apply)
        {
            foreach (var (index, field) in mapping)
            {
                if (field.ReferenceListId is not { } target || values[field.Id.ToString()] is not { } reference) continue;
                try
                {
                    await s.Engine.GetRecordAsync(s.Actor, s.Workspace, target, Guid.Parse(reference.GetValue<string>()), s.Ct);
                }
                catch (ListException exception) when (exception.Failure is ListFailure.NotFound or ListFailure.Forbidden)
                {
                    errors.Add(new("referenceUnavailable", index + 1, field.Id));
                }
            }
        }
        return new(row.Number, id, errors.Count == 0 ? values : null, errors);
    }

    private static JsonNode? ConvertValue(SpreadsheetCell cell, ListField field, bool date1904)
    {
        if (cell.Text is not { } text) return null;
        var type = field.Type;
        if (type is not ListFieldType.Text && text.Length == 0) return null;
        if (type is ListFieldType.Text or ListFieldType.Choice or ListFieldType.Reference)
            return JsonValue.Create(text);

        var scalar = text.Trim();
        return type switch
        {
            ListFieldType.Boolean when bool.TryParse(scalar, out var value) => JsonValue.Create(value),
            ListFieldType.Integer or ListFieldType.Duration when long.TryParse(scalar, cell.Kind == SpreadsheetCellKind.Number
                ? NumberStyles.Integer | NumberStyles.AllowExponent | NumberStyles.AllowDecimalPoint
                : NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) => JsonValue.Create(value),
            ListFieldType.Decimal => ParseCellJson(scalar, JsonValueKind.Number, 128),
            ListFieldType.Money when cell.Kind == SpreadsheetCellKind.Text && field.CurrencyCode is { } currency &&
                scalar.StartsWith(currency + " ", StringComparison.Ordinal) => ParseCellJson(scalar[4..], JsonValueKind.Number, 128),
            ListFieldType.Percentage when cell.Kind == SpreadsheetCellKind.Text && scalar.EndsWith('%') =>
                ParseCellJson(scalar[..^1], JsonValueKind.Number, 128),
            ListFieldType.Url when cell.Kind == SpreadsheetCellKind.Text => JsonValue.Create(text),
            ListFieldType.Document or ListFieldType.Note when cell.Kind == SpreadsheetCellKind.Text => JsonValue.Create(text),
            ListFieldType.MultipleChoice when cell.Kind == SpreadsheetCellKind.Text => ParseCellJson(scalar, JsonValueKind.Array),
            ListFieldType.Location when cell.Kind == SpreadsheetCellKind.Text => ParseCellJson(scalar, JsonValueKind.Object),
            ListFieldType.Person or ListFieldType.Group when cell.Kind == SpreadsheetCellKind.Text =>
                ParseCellJson(scalar, JsonValueKind.String),
            ListFieldType.Date or ListFieldType.Timestamp when cell.Kind == SpreadsheetCellKind.Number =>
                JsonValue.Create(ExcelDate(scalar, type, date1904)),
            ListFieldType.Date or ListFieldType.Timestamp => JsonValue.Create(scalar),
            _ => throw new FormatException("Invalid spreadsheet value.")
        };
    }

    private static JsonNode ParseCellJson(string text, JsonValueKind kind, int maxLength = 32767)
    {
        if (text.Length <= maxLength && JsonNode.Parse(text, documentOptions: new() { MaxDepth = 4 }) is { } value &&
            value.GetValueKind() == kind) return value;
        throw new FormatException("Invalid spreadsheet value.");
    }

    private static string ExcelDate(string text, ListFieldType type, bool date1904)
    {
        if (!double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var serial) ||
            !double.IsFinite(serial) || serial < (date1904 ? 0 : 1) || (!date1904 && serial >= 60 && serial < 61) ||
            (type == ListFieldType.Date && serial != Math.Truncate(serial)))
            throw new FormatException("Invalid Excel date serial.");
        var date = DateTime.FromOADate(serial + (date1904 ? 1462 : serial < 60 ? 1 : 0));
        return date.ToString(type == ListFieldType.Date ? "yyyy-MM-dd" : "yyyy-MM-dd'T'HH:mm:ss.FFFFFFF'Z'",
            CultureInfo.InvariantCulture);
    }

    private static MappedColumn[] MapColumns(IReadOnlyList<ColumnMapping> columns, ListDefinition definition,
        int headerCount, bool currentSchema)
    {
        if (columns.Count == 0 || columns.Count > definition.Fields.Count) throw HttpState.Invalid();
        var source = new HashSet<int>();
        var fields = definition.Fields.ToDictionary(field => field.Id);
        var mapping = new List<MappedColumn>(columns.Count);
        foreach (var column in columns)
        {
            if (column is null || column.Column < 1 || column.Column > headerCount || !source.Add(column.Column) ||
                !fields.Remove(column.FieldId, out var field))
                throw HttpState.Invalid();
            mapping.Add(new(column.Column - 1, field));
        }
        if (currentSchema && fields.Values.Any(field => field.Required && field.DefaultValue is null))
            throw new ListException(ListFailure.Validation, "Map every required field without a default before importing.");
        return mapping.ToArray();
    }

    private static Guid RecordId(HttpState s, Guid operation, int row)
    {
        var identity = JsonSerializer.SerializeToUtf8Bytes(
            new { purpose = "CellBridge.Lists.Import.v1", s.Workspace, s.List, s.Actor.Subject, s.Actor.TenantId, operation, row });
        Span<byte> digest = stackalloc byte[SHA256.HashSizeInBytes];
        SHA256.HashData(identity, digest);
        digest[6] = (byte)((digest[6] & 0x0F) | 0x80);
        digest[8] = (byte)((digest[8] & 0x3F) | 0x80);
        return new Guid(digest[..16], bigEndian: true);
    }

    private static Task<ListDefinition> WriteDefinition(HttpState s) =>
        s.Engine is IListWriteDefinitionReader writer
            ? writer.GetWriteDefinitionAsync(s.Actor, s.Workspace, s.List, s.Ct)
            : throw new ListException(ListFailure.NotSupported, "The list engine does not support import authorization.");

    internal static void CheckVersion(long expected, long actual)
    {
        if (expected != actual) throw new ListException(ListFailure.Conflict, "The list schema changed.");
    }

    internal static ListException RowLimit() => new(ListFailure.Limit, "The spreadsheet or batch exceeds the row limit.");

    private sealed record ColumnMapping(int Column, Guid FieldId);
    private sealed record MappedColumn(int Index, ListField Field);
    private sealed record ImportRequest(string Format, string Data, long SchemaVersion, Guid OperationId,
        IReadOnlyList<ColumnMapping> Columns, string? Sheet = null);
    private sealed record BatchRequest(long SchemaVersion, IReadOnlyList<BatchRow?> Rows);
    private sealed record BatchRow(Guid Id, JsonObject? Values = null, long? ExpectedRevision = null,
        IReadOnlyList<FieldChange>? Changes = null);
    private sealed record PreparedRow(int Row, Guid Id, JsonObject? Values, IReadOnlyList<RowError> Errors);
    private sealed record RowError(string Code, int? Column = null, Guid? FieldId = null);
    private sealed record RowResult(int Row, Guid? Id, string Status, long? Revision = null, long? Number = null,
        IReadOnlyList<RowError>? Errors = null);
}
