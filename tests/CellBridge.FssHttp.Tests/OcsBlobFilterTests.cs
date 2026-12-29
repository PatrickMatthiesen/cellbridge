using System.Text.Json;
using CellBridge.AspNetCore;

namespace CellBridge.FssHttp.Tests;

public sealed partial class OcsEndpointTests
{
    [Fact]
    public async Task Revision_blob_filter_accepts_alternative_Office_patterns_and_ignores_unsupported_ones()
    {
        await using var fixture = await Fixture.StartAsync(enabled: true);
        using var owner = fixture.Client("writer");
        using var ocs = fixture.Client();
        var ticket = await fixture.GetTicketAsync(owner);
        var session = await JoinAsync(ocs, ticket);
        var (baseline, baselineBlobs) = await GetRevisionAsync(ocs, ticket, session);

        var (filtered, filteredBlobs) = await GetRevisionAsync(ocs, ticket, session,
            BlobFilterControl(@"^(?!(xl/workbook\.xml|.*\.rels)$)").GetRawText());
        var revisionContent = baseline.GetProperty("RevisionContent");
        Assert.True(JsonElement.DeepEquals(revisionContent, filtered.GetProperty("RevisionContent")));
        var expected = revisionContent.GetProperty("Items").EnumerateArray()
            .Where(item => item.GetProperty("Key").GetString() is { } key &&
                (key == "main/" + WorkbookPart || key.EndsWith(".rels", StringComparison.Ordinal)))
            .Select(item => Assert.Single(item.GetProperty("Value").EnumerateArray())
                .GetProperty("BlobReference").GetString())
            .Distinct()
            .Order();
        Assert.Equal(expected, filteredBlobs.Select(blob => blob.Reference).Order());
        Assert.True(filteredBlobs.Count < baselineBlobs.Count);

        var (fallback, fallbackBlobs) = await GetRevisionAsync(ocs, ticket, session,
            BlobFilterControl(@"^(?!((a+)+|xl/workbook\.xml)$)").GetRawText());
        Assert.True(JsonElement.DeepEquals(revisionContent, fallback.GetProperty("RevisionContent")));
        Assert.Equal(baselineBlobs.Select(blob => blob.Reference).Order(),
            fallbackBlobs.Select(blob => blob.Reference).Order());
    }

    [Theory]
    [InlineData(@"^(?!(\[Content_Types\]\.xml|docMetadata/LabelInfo\.xml|docProps/app\.xml|xl/workbook\.xml|xl/workbook\.bin|.*\.rels)$)",
        "main/[Content_Types].xml", true)]
    [InlineData(@"^(?!(?:xl/workbook\.xml|.*\.rels)$)", "alt/xl/_rels/workbook.xml.rels", true)]
    [InlineData(@"^(?!(xl/workbook\.xml|.*\.rels)$)", "main/xl/workbookXxml", false)]
    [InlineData(@"^(?!(xl/workbook\.xml|.*\.rels)$)", "main/xl/_rels/workbook.xml.rels.bak", false)]
    [InlineData(@"^(?:xl/styles\.xml|.*\.rels)$", "main/xl/styles.xml", false)]
    [InlineData(@"^xl/styles\.xml$", "main/xl/workbook.xml", true)]
    [InlineData(@"^xl/styles\.xml|xl/workbook\.xml$", "main/xl/styles.xml", true)]
    [InlineData(@"^?:xl/styles\.xml$", "main/xl/styles.xml", true)]
    [InlineData(@"^(?!(xl/workbook\.xml|[)$)", "main/xl/styles.xml", true)]
    public void Key_regex_interprets_only_whole_path_literals_and_suffixes(string pattern, string key, bool include)
    {
        var options = OcsBlobOptions.Parse(BlobFilterControl(pattern));
        Assert.Equal(include, options.Include(key, new(BlobFilterReference, 10, "")));
    }

    [Fact]
    public void Key_regex_falls_back_when_alternatives_or_pattern_exceed_the_bound()
    {
        var blob = new OcsValue(BlobFilterReference, 10, "");
        var tooMany = @"^(?!(" + string.Join("|", Enumerable.Range(0, 40).Select(i => $"part{i}")) + ")$)";
        var tooLong = @"^(?!(" + new string('a', 2048) + ")$)";

        Assert.True(OcsBlobOptions.Parse(BlobFilterControl(tooMany)).Include("main/xl/styles.xml", blob));
        Assert.True(OcsBlobOptions.Parse(BlobFilterControl(tooLong)).Include("main/xl/styles.xml", blob));
    }

    [Fact]
    public void Blob_filter_preserves_size_host_and_explicit_blob_options()
    {
        const string key = "main/xl/styles.xml";
        const string pattern = @"^(?!(xl/workbook\.xml)$)";
        var blob = new OcsValue(BlobFilterReference, 10, "");
        var options = OcsBlobOptions.Parse(BlobFilterControl(pattern, minimum: 10, hostOnly: true));

        Assert.False(options.Include(key, blob));
        Assert.True(options.Include(key, blob with { BlobSize = 9 }));
        Assert.True(options.Include("alt/xl/styles.xml", blob));

        const string unsupported = @"^(?!((a+)+)$)";
        Assert.True(OcsBlobOptions.Parse(BlobFilterControl(unsupported, minimum: 10)).Include(key, blob));
        Assert.False(OcsBlobOptions.Parse(BlobFilterControl(unsupported, known: [BlobFilterReference])).Include(key, blob));
        Assert.False(OcsBlobOptions.Parse(BlobFilterControl(unsupported, noBlobs: true)).Include(key, blob));
    }

    private const string BlobFilterReference = "AAAAAAAAAAAAAAAAAAAAAA==";

    private static JsonElement BlobFilterControl(string pattern, long minimum = 0, bool hostOnly = false,
        string[]? known = null, bool noBlobs = false) => JsonSerializer.SerializeToElement(new
    {
        BlobOptions = new
        {
            AlreadyKnownBlobs = known ?? [],
            NoBlobsInResponse = noBlobs,
            ExclusionFilter = new[] { new
            {
                KeyRegex = new[] { pattern },
                MinimumBlobSize = new[] { minimum },
                OnlyBlobsKnownToBeOnHost = new[] { hostOnly },
            } },
        },
    });
}
