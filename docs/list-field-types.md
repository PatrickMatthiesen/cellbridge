# Additional Lists field types

The types below are available through the Lists API and both relational stores.
Set the type on the field definition and use the field UUID as the record value
key. See [Lists schemas and values](lists.md) for the existing field types,
record limits and schema publication rules.

| Field type | Native JSON value | Field constraints |
| --- | --- | --- |
| `MultipleChoice` | Array of distinct declared choice IDs, such as `["review","sample"]`. The array may be empty. | Declare 1 to 256 choices. IDs are stable and case-sensitive. `MaxSelections` is optional and may range from 1 to the smaller of 64 and the declared choice count. The default ceiling is 64. |
| `Url` | Absolute HTTP or HTTPS URL string, such as `"https://example.org/item?id=9"`. | An explicit host is required. Credentials, whitespace and control characters are rejected. The length is bounded by the smaller of `MaxLength` and 2,048 UTF-16 code units. The API preserves the supplied spelling. |
| `Money` | Exact decimal amount, such as `-49.95`. | Declare `CurrencyCode` on the field, such as `"USD"`. The store validates three uppercase ASCII letters. The host chooses the currency code. Every amount in the field uses that currency. |
| `Percentage` | Exact decimal percentage points from 0 through 100. For example, `12.5` represents 12.5%. | Uses the same decimal precision and scale as `Decimal`. |
| `Duration` | JSON integer in elapsed seconds from 0 through 922,337,203,685. | Accepts whole seconds in the range of a .NET `TimeSpan`. |
| `Location` | Object with exactly `latitude` and `longitude` decimal properties, such as `{"latitude":55.6761,"longitude":12.5683}`. | Latitude ranges from −90 through 90 and longitude from −180 through 180. Both coordinates are in degrees and use the `Decimal` precision and scale. |
| `Person`, `Group` | Case-sensitive, opaque host principal ID string, such as `"tenant:user:9"` or `"tenant:group:7"`. | IDs contain 1 to the smaller of `MaxLength` and 256 UTF-16 code units. Leading and trailing whitespace and all control characters are rejected. |

Money uses the same precision and scale as `Decimal`. The API does no currency
conversion or minor-unit rounding. Hosts should apply their currency-specific
formatting and input rules before submitting values. Hosts also issue and
interpret principal IDs. Storing an ID performs no directory lookup, membership
check or access grant.

The schema fixes the currency code, the declared choice IDs and the selection
limit at publication. Choice labels remain editable on unprotected fields.
Existing schemas can add these fields as optional extensions. Missing values and
explicit `null` follow the same rules as other field types. A required multiple
choice field requires an array. An empty array records a present selection set.

Create retries and merge comparison treat multiple choice as a set. Both stores
persist the IDs in ordinal order. Location comparison uses the coordinates'
numeric values and disregards property order and decimal spelling.

## Queries and OData

| Types | Filters | Sort |
| --- | --- | --- |
| Money, percentage, duration | Equality and ordered comparisons | Numeric |
| URL, person, group | Equality and inequality on the exact string | Ordinal |
| Multiple choice, location | Equal or not equal to `null` | Unsupported |

Both relational providers apply these rules to filters and keyset pagination.
Equality against `null` matches missing values too. Unsupported filters and sorts
return a validation error. String search, selection membership and geographic
predicates are unavailable for these types.

OData projects money and percentage as `Edm.Decimal`, duration as `Edm.Int64`,
and URLs and principal IDs as `Edm.String`. Money properties declare
`CellBridge.Lists.CurrencyCode` in metadata. A present multiple choice value is a
complex value with an `ids` string collection, such as `{"ids":["review"]}`.
That wrapper lets the feed distinguish a missing or null value from an empty
collection. Location is a complex value with both decimal coordinates.
`IEEE754Compatible=true` renders all of these numeric values as strings,
including the coordinates. OData and the paged extracts support the same
comparison and ordering rules within their existing query syntax.

## Spreadsheet exchange

Use the following cell formats for CSV, TSV and XLSX import. Paged and full CSV
and XLSX exports write these formats. CSV quoting and XLSX cell encoding still
apply.

| Type | Cell content |
| --- | --- |
| Multiple choice | JSON array text with the stable IDs, such as `["review","sample"]`. |
| URL | Text containing the URL. |
| Money | Text containing the field's currency, a space and an invariant amount, such as `USD -49.95`. Import rejects a currency mismatch. |
| Percentage | Literal text ending in `%`, such as `12.5%`. In an XLSX import, enter this as a text cell. Numeric cells with percent formatting are rejected for this field. |
| Duration | Whole seconds, such as `3600`. |
| Location | JSON object text, such as `{"latitude":55.6761,"longitude":12.5683}`. |
| Person, group | JSON string literal text, including the double quotes, such as `"tenant:user:9"`. This preserves opaque IDs such as `"001"` or `"=user"` when exchanged through CSV. |

Blank cells represent unset optional values. Wrong formats report
`invalidValue` with the row, column and field. See the [spreadsheet exchange
guide](list-spreadsheet-exchange.md) for column mapping and file limits.
