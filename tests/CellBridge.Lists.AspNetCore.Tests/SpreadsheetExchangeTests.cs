using System.IO.Compression;
using System.Net;
using System.Text.Json;
using System.Text.Json.Nodes;
using CellBridge.Lists;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

namespace CellBridge.Lists.AspNetCore.Tests;

public sealed partial class HttpTests
{
    [Fact]
    public async Task Csv_preview_does_not_write_and_repeated_apply_reuses_creates_with_row_errors()
    {
        await using var host = await Host.Create();
        var engine = host.Engine;
        var operation = Guid.NewGuid();
        const string data = "\uFEFFname,count\r\n\"=literal, \"\"🧪\"\"\r\nline\",7\r\nbad,no\r\nwrong width\r\n\"\",9\r\n";
        var body = ImportBody("csv", data, [engine.Text, engine.Integer], operation);
        var preview = await ReadRows(await host.Post("/import/preview", body));
        Assert.Equal(["ready", "invalid", "invalid", "ready"], Statuses(preview));
        Assert.Empty(engine.Created);
        Assert.Equal("=literal, \"🧪\"\r\nline", preview[0]!["values"]![engine.Text.ToString()]!.GetValue<string>());
        Assert.Equal(2, preview[1]!["errors"]![0]!["column"]!.GetValue<int>());
        Assert.Equal("rowWidth", preview[2]!["errors"]![0]!["code"]!.GetValue<string>());
        Assert.Equal("", preview[3]!["values"]![engine.Text.ToString()]!.GetValue<string>());

        var applied = await ReadRows(await host.Post("/import/apply", body));
        Assert.Equal(["created", "invalid", "invalid", "created"], Statuses(applied));
        Assert.Equal(2, engine.Created.Count);
        var replay = await ReadRows(await host.Post("/import/apply", body));
        Assert.Equal(["replayed", "invalid", "invalid", "replayed"], Statuses(replay));
        Assert.Equal(applied[0]!["id"]!.GetValue<Guid>(), replay[0]!["id"]!.GetValue<Guid>());
        Assert.Equal(applied[0]!["number"]!.GetValue<long>(), replay[0]!["number"]!.GetValue<long>());
        Assert.Equal(preview[0]!["id"]!.GetValue<Guid>(), applied[0]!["id"]!.GetValue<Guid>());
        Assert.Equal(2, engine.Created.Count);

        var changed = ImportBody("csv", data.Replace(",7", ",8"), [engine.Text, engine.Integer], operation);
        Assert.Equal("conflict", Statuses(await ReadRows(await host.Post("/import/apply", changed)))[0]);

        engine.Definition = engine.Definition with { SchemaVersion = 2 };
        Assert.Equal(HttpStatusCode.Conflict, (await host.Post("/import/preview", body)).StatusCode);
        Assert.Equal(["replayed", "invalid", "invalid", "replayed"], Statuses(await ReadRows(await host.Post("/import/apply", body))));
        Assert.Equal("conflict", Statuses(await ReadRows(await host.Post("/import/apply",
            ImportBody("csv", "name,count\nnew,7", [engine.Text, engine.Integer]))))[0]);
        Assert.Equal(2, engine.Created.Count);
    }

    [Fact]
    public async Task Tsv_import_checks_authority_schema_mapping_and_request_limits_before_writes()
    {
        await using var host = await Host.Create();
        var engine = host.Engine;
        var body = ImportBody("tsv", "count\tname\r4\t\"\"\r", [engine.Integer, engine.Text]);

        engine.MayWrite = false;
        Assert.Equal(HttpStatusCode.NotFound, (await host.Post("/import/preview", body)).StatusCode);
        Assert.Equal(HttpStatusCode.NotFound, (await host.Post("/import/apply", body)).StatusCode);
        engine.MayWrite = true;
        host.Client.DefaultRequestHeaders.Add("Cookie", "session=user");
        Assert.Equal(HttpStatusCode.BadRequest, (await host.Post("/import/apply", body)).StatusCode);
        host.Client.DefaultRequestHeaders.Remove("Cookie");

        Assert.Empty(await ReadRows(await host.Post("/import/preview", ImportBody("tsv", "count\tname\r4\t\"\"\r", []))));
        Assert.Equal(HttpStatusCode.BadRequest, (await host.Post("/import/apply",
            ImportBody("tsv", "one\ttwo\na\tb", [engine.Text, engine.Text]))).StatusCode);
        Assert.Equal(HttpStatusCode.BadRequest, (await host.Post("/import/apply",
            ImportBody("csv", "title\n\"unclosed", [engine.Text]))).StatusCode);
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, (await host.Post("/import/apply",
            ImportBody("csv", "name\n" + string.Concat(Enumerable.Repeat("data\n", 257)), [engine.Text]))).StatusCode);
        Assert.Equal(HttpStatusCode.Conflict,
            (await host.Post("/import/apply", body.Replace("\"schemaVersion\":1", "\"schemaVersion\":2"))).StatusCode);
        Assert.Empty(engine.Created);

        var result = await ReadRows(await host.Post("/import/apply", body));
        Assert.Equal(["created"], Statuses(result));
        var values = Assert.Single(engine.Created.Values).Values;
        Assert.Equal(4L, values[engine.Integer.ToString()]!.GetValue<long>());
        Assert.Equal("", values[engine.Text.ToString()]!.GetValue<string>());
    }

    [Fact]
    public async Task Batch_reports_create_conditionally_updates_and_does_not_reapply_stale_updates()
    {
        await using var host = await Host.Create();
        var engine = host.Engine;
        var createId = Guid.NewGuid();
        var rowId = engine.Record.Id;
        var batch = JsonSerializer.Serialize(new
        {
            schemaVersion = 1,
            rows = new object[]
            {
                new { id = createId, values = new JsonObject { [engine.Text.ToString()] = "new row" } },
                new { id = rowId, expectedRevision = 1, changes = new[] { new { fieldId = engine.Text, value = "updated" } } },
                new { id = Guid.NewGuid(), expectedRevision = 1, changes = new[] { new { fieldId = engine.Text, value = "missing" } } },
                new { id = Guid.NewGuid(), values = new JsonObject { [engine.Integer.ToString()] = "bad type" } },
                new { id = createId, values = new JsonObject() },
            }
        });
        Assert.Equal(["created", "updated", "notFound", "invalid", "invalid"], Statuses(await ReadRows(await host.Post("/records/batch", batch))));
        Assert.Equal(["replayed", "conflict", "notFound", "invalid", "invalid"], Statuses(await ReadRows(await host.Post("/records/batch", batch))));
        Assert.Equal(2, engine.CurrentRevision);
        Assert.Single(engine.Created);
    }

    [Fact]
    public async Task Xlsx_expansion_limit_is_checked_before_apply()
    {
        await using var host = await Host.Create();
        using var buffer = new MemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            using var entry = zip.CreateEntry("xl/worksheets/import.xml").Open();
            var chunk = new byte[8192];
            for (var index = 0; index < 1024; index++) entry.Write(chunk);
            entry.WriteByte(0);
        }
        var body = ImportBody("xlsx", Convert.ToBase64String(buffer.ToArray()), [host.Engine.Text]);
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, (await host.Post("/import/apply", body)).StatusCode);
        Assert.Empty(host.Engine.Created);
    }

    [Theory]
    [InlineData("csv")]
    [InlineData("xlsx")]
    public async Task Full_export_reads_filtered_view_across_pages_and_round_trips_typed_values(string format)
    {
        await using var host = await Host.Create(configure: o => o.Limits = new ListLimits { MaxPageSize = 2 });
        var engine = host.Engine;
        var timestamp = Guid.NewGuid();
        engine.Definition = engine.Definition with { Fields = [..engine.Definition.Fields, new(timestamp, "Timestamp", ListFieldType.Timestamp)] };
        var text = format == "xlsx" ? "=formula-looking 🚀\u0001_x0001_" : "literal \"🚀\"\r\nsecond line";
        const string instant = "2026-10-13T23:59:59.9876543Z";
        const decimal amount = 1234567890123456.123456789012m;
        engine.Candidates = Enumerable.Range(1, 5).Select(number => engine.Record with
        {
            Id = Guid.NewGuid(), Number = number,
            Values = new JsonObject
            {
                [engine.Integer.ToString()] = number, [engine.Text.ToString()] = text, [engine.Decimal.ToString()] = amount,
                [engine.Boolean.ToString()] = true, [engine.Date.ToString()] = "1900-02-28", [timestamp.ToString()] = instant,
            },
        }).ToArray();
        engine.Candidates[^1].Values[engine.Hidden.ToString()] = "";
        var fields = new[] { engine.Integer, engine.Text, engine.Decimal, engine.Boolean, engine.Date, timestamp, engine.Hidden };
        var query = new ListQuery([new(engine.Integer, FilterOperator.GreaterThan, JsonValue.Create(1))],
            engine.Integer, Descending: true, Limit: 1);
        using var export = await host.Post("/export/full." + format, ExportBody(fields, query));
        Assert.Equal(HttpStatusCode.OK, export.StatusCode);
        Assert.Equal("4", export.Headers.GetValues("X-CellBridge-Export-Count").Single());
        Assert.Equal(2, engine.Queries);
        Assert.False(export.Headers.Contains(NextExportCursor));
        string data;
        if (format == "xlsx")
        {
            var bytes = await export.Content.ReadAsByteArrayAsync();
            using var workbook = SpreadsheetDocument.Open(new MemoryStream(bytes), false);
            Assert.Empty(new OpenXmlValidator().Validate(workbook));
            data = Convert.ToBase64String(bytes);
        }
        else data = await export.Content.ReadAsStringAsync();

        var result = await ReadRows(await host.Post("/import/apply", ImportBody(format, data, fields, firstColumn: 3)));
        Assert.Equal(["created", "created", "created", "created"], Statuses(result));
        Assert.Equal([5L, 4L, 3L, 2L], engine.Created.Values.Select(item => item.Values[engine.Integer.ToString()]!.GetValue<long>()));
        var values = engine.Created.Values.First().Values;
        Assert.Equal(text, values[engine.Text.ToString()]!.GetValue<string>());
        Assert.Equal(amount, values[engine.Decimal.ToString()]!.GetValue<decimal>());
        Assert.True(values[engine.Boolean.ToString()]!.GetValue<bool>());
        Assert.Equal("1900-02-28", values[engine.Date.ToString()]!.GetValue<string>());
        Assert.Equal(instant, values[timestamp.ToString()]!.GetValue<string>());
        Assert.Equal("", values[engine.Hidden.ToString()]!.GetValue<string>());
        Assert.False(engine.Created.Values.Skip(1).First().Values.ContainsKey(engine.Hidden.ToString()));
    }

    [Theory]
    [InlineData("csv")]
    [InlineData("xlsx")]
    public async Task A_data_change_during_export_returns_conflict_without_file_headers(string format)
    {
        await using var host = await Host.Create(configure: o => o.Limits = new ListLimits { MaxPageSize = 1 });
        var engine = host.Engine;
        engine.Candidates = [engine.Record, engine.Record with { Id = Guid.NewGuid() }];
        engine.QueryWait = _ =>
        {
            if (engine.Queries == 2)
            {
                var firstPageRow = engine.Candidates.OrderBy(r => r.Id.ToString(), StringComparer.Ordinal).First();
                firstPageRow.Values[engine.Text.ToString()] = "changed after the first page";
                engine.ExchangeVersion++;
            }
            return Task.CompletedTask;
        };
        using var response = await host.Post("/export/full." + format, ExportBody([engine.Text], new ListQuery(Limit: 1)));
        Assert.Equal(HttpStatusCode.Conflict, response.StatusCode);
        Assert.Equal("application/json", response.Content.Headers.ContentType!.MediaType);
        Assert.Null(response.Content.Headers.ContentDisposition);
        Assert.False(response.Headers.Contains("X-CellBridge-Export-Count"));
        Assert.Equal(1, engine.Definition.SchemaVersion);
    }

    [Fact]
    public async Task Full_export_rejects_an_oversized_view_without_an_attachment()
    {
        await using var host = await Host.Create();
        host.Engine.Candidates = Enumerable.Range(1, 10_001)
            .Select(number => host.Engine.Record with { Id = Guid.NewGuid(), Number = number }).ToArray();
        using var response = await host.Post("/export/full.csv", ExportBody([], new ListQuery()));
        Assert.Equal(HttpStatusCode.RequestEntityTooLarge, response.StatusCode);
        Assert.Null(response.Content.Headers.ContentDisposition);
        Assert.False(response.Headers.Contains("X-CellBridge-Export-Count"));
    }

    [Fact]
    public async Task Xlsx_import_supports_shared_strings_sparse_cells_and_never_uses_formula_cache()
    {
        await using var host = await Host.Create();
        var engine = host.Engine;
        using var buffer = new MemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            Add("_rels/.rels", """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="root" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """);
            Add("xl/workbook.xml", """
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <workbookPr date1904="true"/><sheets><sheet name="Import" sheetId="1" r:id="sheet"/></sheets>
                </workbook>
                """);
            Add("xl/_rels/workbook.xml.rels", """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="sheet" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/xl/worksheets/import.xml"/>
                  <Relationship Id="strings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
                </Relationships>
                """);
            Add("xl/sharedStrings.xml", """
                <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <si><t>Text</t></si><si><t>Ignored</t></si><si><t>Date</t></si>
                  <si><r><t xml:space="preserve"> words </t></r><r><t>_x005F_x0041_</t></r></si>
                </sst>
                """);
            Add("xl/worksheets/import.xml", """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
                  <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c></row>
                  <row r="3"><c r="A3" t="s"><v>3</v></c><c r="C3"><v>0</v></c></row>
                  <row r="5"><c r="A5" t="s"><v>3</v></c><c r="B5"><f>WEBSERVICE("https://example.invalid")</f><v>42</v></c><c r="C5"><v>1</v></c></row>
                </sheetData></worksheet>
                """);
            void Add(string name, string content)
            {
                using var writer = new StreamWriter(zip.CreateEntry(name).Open());
                writer.Write(content);
            }
        }
        var body = JsonSerializer.Serialize(new
        {
            format = "xlsx", data = Convert.ToBase64String(buffer.ToArray()), schemaVersion = 1,
            operationId = Guid.NewGuid(), sheet = "Import",
            columns = new[] { new { column = 1, fieldId = engine.Text }, new { column = 3, fieldId = engine.Date } }
        });
        var preview = await ReadRows(await host.Post("/import/preview", body));
        Assert.Equal(["ready", "invalid"], Statuses(preview));
        Assert.Equal(3, preview[0]!["row"]!.GetValue<int>());
        Assert.Equal("formula", preview[1]!["errors"]![0]!["code"]!.GetValue<string>());
        Assert.Equal(["created", "invalid"], Statuses(await ReadRows(await host.Post("/import/apply", body))));
        var values = Assert.Single(engine.Created.Values).Values;
        Assert.Equal(" words _x0041_", values[engine.Text.ToString()]!.GetValue<string>());
        Assert.Equal("1904-01-01", values[engine.Date.ToString()]!.GetValue<string>());
    }

    private static string ImportBody(string format, string data, Guid[] fields, Guid? operation = null, int firstColumn = 1)
        => JsonSerializer.Serialize(new
        {
            format, data, schemaVersion = 1, operationId = operation ?? Guid.NewGuid(),
            columns = fields.Select((fieldId, index) => new { column = index + firstColumn, fieldId }),
        });

    private static string ExportBody(Guid[] fields, ListQuery query)
        => JsonSerializer.Serialize(new { query, visibleFields = fields, schemaVersion = 1 }, JsonSerializerOptions.Web);

    private static async Task<JsonArray> ReadRows(HttpResponseMessage response)
    {
        var body = await response.Content.ReadAsStringAsync();
        Assert.True(response.IsSuccessStatusCode, $"{response.StatusCode}: {body}");
        return JsonNode.Parse(body)!["rows"]!.AsArray();
    }

    private static string[] Statuses(JsonArray rows) => rows.Select(row => row!["status"]!.GetValue<string>()).ToArray();

    private sealed partial class FakeEngine
    {
        public Dictionary<Guid, CreateRecordRequest> Created { get; } = new();
        private readonly Dictionary<Guid, (CreateRecordResult Result, string Digest)> _receipts = new();
        public bool MayWrite { get; set; } = true;
        public int ExchangeVersion { get; set; }
        public int CurrentRevision { get; private set; } = 1;

        public Task<ListDefinition> GetWriteDefinitionAsync(ListActor actor, Guid workspaceId, Guid listId, CancellationToken ct)
            => MayWrite ? GetListAsync(actor, workspaceId, listId, ct) : throw new ListException(ListFailure.Forbidden, "private");

        public async Task<string> GetExportVersionAsync(ListActor actor, Guid workspaceId, Guid listId, CancellationToken ct)
        {
            var definition = await GetListAsync(actor, workspaceId, listId, ct);
            var version = listId == RollupParent?.Id ? RollupParentVersion : ExchangeVersion;
            return $"{definition.SchemaVersion}/{version}";
        }

        public Task<CreateRecordResult> CreateRecordAsync(ListActor actor, Guid workspaceId, Guid listId,
            CreateRecordRequest request, CancellationToken ct = default)
        {
            var digest = ListValidation.CreateDigest(request);
            if (_receipts.TryGetValue(request.Id, out var receipt))
            {
                if (receipt.Digest != digest) throw new ListException(ListFailure.Conflict, "private receipt");
                return Task.FromResult(receipt.Result with { Replayed = true });
            }
            if (request.SchemaVersion != Definition.SchemaVersion) throw new ListException(ListFailure.Conflict, "stale schema");
            ListValidation.ValidateValues(Definition, request.Values, new ListLimits());
            Created.Add(request.Id, request);
            var result = new CreateRecordResult(request.Id, 1, Created.Count);
            _receipts.Add(request.Id, (result, digest));
            ExchangeVersion++;
            return Task.FromResult(result);
        }

        public Task<ListRecord> GetRecordAsync(ListActor actor, Guid workspaceId, Guid listId, Guid recordId, CancellationToken ct = default)
            => recordId == Record.Id && listId == Definition.Id
                ? Task.FromResult(Record)
                : throw new ListException(ListFailure.NotFound, "private record");

        public Task<ListRecord> UpdateRecordAsync(ListActor actor, Guid workspaceId, Guid listId, Guid recordId,
            UpdateRecordRequest request, CancellationToken ct = default)
        {
            if (recordId != Record.Id) throw new ListException(ListFailure.NotFound, "private record");
            if (request.ExpectedRevision != CurrentRevision || request.SchemaVersion != Definition.SchemaVersion)
                throw new ListException(ListFailure.Conflict, "private revision");
            var values = ListValidation.ApplyChanges(Definition, Record.Values, request.Changes, new ListLimits());
            ExchangeVersion++;
            return Task.FromResult(Record with { Revision = ++CurrentRevision, Values = values });
        }
    }
}
