using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Migrations;

namespace CellBridge.Lists.SqlServer.Migrations;

[DbContext(typeof(SqlServerListDbContext))]
[Migration("20261226000000_ReceiptExpiry")]
public sealed class ReceiptExpiry : Migration
{
    protected override void Up(MigrationBuilder migrationBuilder)
    {
        migrationBuilder.CreateIndex("create_receipts_by_expiry", "create_receipts",
            new[] { "workspace_id", "expires_utc" }, schema: "cellbridge_lists");
        migrationBuilder.AddColumn<byte[]>("record_id_key", "records", schema: "cellbridge_lists", type: "binary(16)",
            computedColumnSql: "ISNULL(CONVERT(binary(16), REPLACE(CONVERT(char(36), [record_id]), '-', ''), 2), 0x)", stored: false);
        migrationBuilder.CreateIndex("records_by_uuid", "records",
            new[] { "workspace_id", "list_id", "record_id_key" }, schema: "cellbridge_lists");
        migrationBuilder.Sql("""
            ALTER FUNCTION cellbridge_lists.scalar_key(@json nvarchar(max), @field nvarchar(36), @type int)
            RETURNS nvarchar(max) WITH SCHEMABINDING AS
            BEGIN
                DECLARE @value nvarchar(max) = cellbridge_lists.json_scalar(@json,@field);
                IF @value IS NULL RETURN NULL;
                IF @type IN (2,3)
                BEGIN
                    -- Exact decimal key: sign and 28 integer/12 fractional digits. The
                    -- accepted domain spans both extremes; no SQL fixed-scale cast fits it.
                    -- Normalize JSON exponent spelling using digit operations only.
                    DECLARE @negative bit = CASE WHEN LEFT(@value,1)='-' THEN 1 ELSE 0 END;
                    IF @negative=1 SET @value=SUBSTRING(@value,2,DATALENGTH(@value)/2);
                    DECLARE @epos int=CHARINDEX('e',LOWER(@value)), @exp bigint=0;
                    IF @epos>0
                    BEGIN
                        SET @exp=TRY_CONVERT(bigint,SUBSTRING(@value,@epos+1,DATALENGTH(@value)/2));
                        SET @value=LEFT(@value,@epos-1);
                    END;
                    DECLARE @dot int=CHARINDEX('.',@value), @before bigint;
                    SET @before=CASE WHEN @dot=0 THEN DATALENGTH(@value)/2 ELSE @dot-1 END;
                    SET @value=REPLACE(@value,'.','');
                    DECLARE @start int=PATINDEX('%[^0]%',@value COLLATE Latin1_General_100_BIN2);
                    IF @start=0 RETURN N'1'; -- All accepted spellings of zero, including huge exponents.
                    SET @before=@before+@exp-(@start-1);
                    SET @value=SUBSTRING(@value,@start,DATALENGTH(@value)/2);
                    IF @before>28 OR @before < -12 OR @before IS NULL RETURN NULL;
                    DECLARE @integer nvarchar(28)=N'', @fraction nvarchar(12), @magnitude nvarchar(40);
                    IF @before>0
                        SET @integer=LEFT(@value,CONVERT(int,@before))+REPLICATE(N'0',
                            CASE WHEN @before>DATALENGTH(@value)/2 THEN CONVERT(int,@before)-DATALENGTH(@value)/2 ELSE 0 END);
                    SET @fraction=CASE WHEN @before<0 THEN LEFT(REPLICATE(N'0',CONVERT(int,-@before))+@value,12)
                        ELSE SUBSTRING(@value,CONVERT(int,@before)+1,12) END;
                    SET @magnitude=RIGHT(REPLICATE(N'0',28)+@integer,28)+LEFT(@fraction+REPLICATE(N'0',12),12);
                    RETURN CASE WHEN @negative=1 THEN N'0'+TRANSLATE(@magnitude,N'0123456789',N'9876543210') ELSE N'2'+@magnitude END;
                END;
                IF @type=1 RETURN CASE WHEN @value=N'true' THEN N'1' ELSE N'0' END;
                IF @type=5
                    RETURN LEFT(@value,19)+LEFT(CASE WHEN DATALENGTH(@value)/2>20
                        THEN SUBSTRING(@value,21,DATALENGTH(@value)/2-21) ELSE N'' END+N'0000000',7)+N'!';
                -- BIN2 compares nvarchar as UTF-16 code units. A trailing U+0000
                -- sorts before every allowed unit and prevents SQL space padding
                -- from equating a value with a longer value ending in spaces.
                RETURN @value + NCHAR(0);
            END;
            """);
    }

    protected override void Down(MigrationBuilder migrationBuilder) =>
        throw new NotSupportedException("The Lists schema migration does not support destructive downgrade.");
}
