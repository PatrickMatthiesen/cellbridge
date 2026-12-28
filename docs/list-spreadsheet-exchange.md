# Lists spreadsheet exchange

The routes below are relative to `/api/workspaces/{workspaceId}/lists/{listId}` when the host uses the default Lists route prefix. Send JSON with the host's normal authentication and antiforgery credentials. Import and batch operations require list read and write access. Full-view export requires read access.

## Import

Send the same request to `POST /import/preview` and `POST /import/apply`. Preview returns the headers and one result per nonblank data row. A ready row includes its proposed typed values. Invalid rows include error codes and the source column and field ID where applicable. Preview makes no writes. Use an empty `columns` array with preview to discover headers before mapping.

```json
{
  "format": "csv",
  "schemaVersion": 3,
  "operationId": "f606d3b3-4f4f-4efb-abe9-9a9dc517c2d6",
  "data": "Name,Quantity\r\nSample,12\r\n",
  "columns": [
    { "column": 1, "fieldId": "a14eb271-99ed-4813-a6d5-d370957b3822" },
    { "column": 2, "fieldId": "af37cda1-8c88-4113-9330-ab707254da48" }
  ]
}
```

- For `csv` or `tsv`, supply delimited text in `data`. For `xlsx`, supply base64 file bytes and optionally an exact `sheet` name. The first tab is the default and must be a worksheet.
- The first row contains headers. Column positions are one-based. Map each required field once. Unmapped columns are ignored, including the exported `id` and `number` columns. A blank cell leaves the destination field unset. A quoted empty string or XLSX empty inline string remains empty in a Text field.
- Use invariant numbers, `true` or `false`, ISO dates (`yyyy-MM-dd`), UTC timestamps, choice IDs and canonical reference record IDs. XLSX boolean cells and numeric date serials are also supported. Preview checks read access to assigned reference targets. The engine revalidates references, schema, quotas and access on each create.
- Formula-looking delimited text is imported as literal text. XLSX formulas and spreadsheet error cells invalidate the row, including when their columns are unmapped. The reader opens package parts locally and rejects DTDs. Limits are 256 data rows, 256 columns and 2,097,152 UTF-16 code units of expanded cell text, in addition to the configured JSON request limit. XLSX has a 2 MiB compressed and 8 MiB expanded package limit.

Apply validates the request again and attempts each valid row independently. Results include row number, record ID and status. Delimited row numbers count records, so quoted line breaks do not advance the count. Created and replayed rows include the record number and revision assigned at creation. A bad row does not roll back successful rows. If the request times out or the backend becomes unavailable after some commits, retry the identical request with the same operation ID. The actor, workspace, list, operation ID and source row number yield the same create identity. The engine replays matching receipts within its configured receipt lifetime and rejects reuse of a committed identity with different values. If the schema has advanced, a retry can replay committed rows. Preview and new writes require the current schema. Treat edited or reordered input as a different import.

## Batch writes

`POST /records/batch` accepts `schemaVersion` and up to 256 `rows`. Each row has an `id` and either `values` for creation or `expectedRevision` and `changes` for a conditional update. Field values and changes use the same shapes as the single-record endpoints. Results preserve input order and report `created`, `replayed`, `updated`, `invalid`, `conflict`, `limit` or `notFound`. A successful update increments the revision. Repeating it with the original expected revision returns a conflict and leaves the record unchanged. Rows commit individually.

## Full-view export

`POST /export/full.csv` and `POST /export/full.xlsx` accept `schemaVersion`, an ordered `visibleFields` array of field UUIDs and the native Lists `query` without `afterRecordId`. The query's filters and sort apply to all exported records. Its page size is validated, then the adapter reads bounded engine pages through the end of the view. A successful response includes `X-CellBridge-Export-Count` and `X-CellBridge-Schema-Version`.

The adapter writes pages to a temporary file before starting the response. The file is limited to 32 MiB and 10,000 rows. The PostgreSQL and SQL Server providers check access and supply an export version backed by the schema and the existing workspace audit counters. A committed workspace mutation that changes those counters during generation returns HTTP 409, including writes to other lists. Retry the export to generate the current view. An oversized export returns HTTP 413. Neither error includes a partial attachment. The final validation precedes the download. Later writes do not affect the file.

The existing GET export routes return one page and an optional continuation. CSV prefixes potentially executable text with an apostrophe. An import treats that prefix as text. Use XLSX when literal formula-looking text must round-trip without the CSV protection prefix.

Custom list engines can implement `IListWriteDefinitionReader` for import and batch authorization and `IListExportVersionProvider` for full-view export. The version must change across committed record and schema mutations so the adapter can detect changes between query transactions. Without the relevant capability the corresponding routes return HTTP 501.
