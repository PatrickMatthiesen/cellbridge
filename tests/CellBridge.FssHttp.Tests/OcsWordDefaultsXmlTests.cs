using System.IO.Compression;
using System.Text;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.TestFixtures;

namespace CellBridge.FssHttp.Tests;

public sealed class OcsWordDefaultsXmlTests
{
    private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
    private const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private const string Compatibility = "http://schemas.microsoft.com/office/word";

    [Fact]
    public void ReadsMinimalDocxCompatibilityWithNoStyleOrThemeParts()
    {
        Assert.Equal(new OcsWordDefaults(), OcsWordDefaultsXml.Read(null, null, null, default).Defaults);
        using var package = new ZipArchive(new MemoryStream(MinimalDocx.Create()));
        using var settings = package.GetEntry("word/settings.xml")!.Open();
        Assert.Equal(new OcsWordDefaults(CompatibilityMode: 15), OcsWordDefaultsXml.Read(settings, null, null, default).Defaults);
    }

    [Fact]
    public void ReadsAnExplicitDocumentIdAndRejectsAnAmbiguousOne()
    {
        const string id = $"<w14:docId xmlns:w14='{W14}' w14:val='653CE7D2'/>";
        using var settings = new ForwardInput(Settings(id));
        Assert.Equal(0x653CE7D2u, OcsWordDefaultsXml.Read(settings, null, null, default).DocumentId);
        Assert.Throws<InvalidDataException>(() => Read(settings: Settings(id + id)));
        Assert.Throws<InvalidDataException>(() => Read(settings: Settings(id.Replace("653CE7D2", "123"))));
    }

    [Fact]
    public void CombinesDocumentDefaultsAndNormalOverrides()
    {
        var styles = Styles(
            """
            <w:docDefaults>
              <w:rPrDefault><w:rPr><w:rFonts w:ascii="Base family" w:hAnsi="Base family"/>
              <w:sz w:val="20"/><w:kern w:val="2"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault>
              <w:pPrDefault><w:pPr><w:spacing w:before="12" w:after="18" w:line="278"/></w:pPr></w:pPrDefault>
            </w:docDefaults>
            <w:style w:type="paragraph" w:styleId="Normal" w:default="true">
              <w:name w:val="Normal"/><w:next w:val="Normal"/>
              <w:pPr><w:spacing w:after="42" w:lineRule="auto"/></w:pPr>
              <w:rPr><w:rFonts w:ascii="Custom face" w:hAnsi="Custom face"/>
              <w:sz w:val="24"/><w:szCs w:val="24"/><w:b w:val="false"/></w:rPr>
            </w:style>
            <w:style w:type="paragraph" w:styleId="Unrelated"><w:rPr><w:b/></w:rPr></w:style>
            """);
        Assert.Equal(new OcsWordDefaults("Custom face", 24, 12, 42, 278, 2, 2057), Read(styles: styles));
    }

    [Theory]
    [InlineData("major", "Major typeface")]
    [InlineData("minor", "Minor typeface")]
    public void ResolvesTheSelectedLatinThemeFont(string family, string font)
    {
        var styles = Styles($"""
            <w:docDefaults><w:rPrDefault><w:rPr>
              <w:rFonts w:ascii="Overridden face" w:asciiTheme="{family}HAnsi" w:hAnsiTheme="{family}Ascii"
                        w:eastAsiaTheme="{family}HAnsi" w:cstheme="{family}Bidi"/>
              <w:sz w:val="24"/><w:szCs w:val="24"/><w:kern w:val="2"/>
              <w:lang w:val="en-DK" w:eastAsia="en-US" w:bidi="ar-SA"/>
              <w14:ligatures w14:val="standardContextual"/>
            </w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>
              <w:spacing w:after="160" w:line="278" w:lineRule="auto"/>
            </w:pPr></w:pPrDefault></w:docDefaults>
            """);
        using var settings = new ForwardInput(Settings(Modes(15)));
        using var source = new ForwardInput(styles);
        using var theme = new ForwardInput(Theme());
        var defaults = OcsWordDefaultsXml.Read(settings, source, theme, default).Defaults;
        Assert.Equal(new OcsWordDefaults(font, 24, 0, 160, 278, 2, 9, 15), defaults);
        Assert.False(settings.Closed);
        Assert.False(source.Closed);
        Assert.False(theme.Closed);
    }

    [Fact]
    public void IgnoresAnUnreferencedThemePart()
    {
        var styles = Styles("""<w:style w:styleId="Normal"><w:rPr><w:rFonts w:ascii="Custom font"/></w:rPr></w:style>""");
        using var theme = new ForwardInput("not XML");
        using var source = new ForwardInput(styles);
        Assert.Equal("Custom font", OcsWordDefaultsXml.Read(null, source, theme, default).Defaults.FontName);
        Assert.Equal(0, theme.BytesRead);
    }

    [Theory]
    [InlineData("<w:b/>")]
    [InlineData("<w:color w:val='000000'/>")]
    [InlineData("<w:rStyle w:val='Other'/>")]
    [InlineData("<w:sz w:val='24'/><w:szCs w:val='22'/>")]
    [InlineData("<w:kern w:val='1639'/>")]
    [InlineData("<w:rFonts w:ascii='Face A' w:hAnsi='Face B'/>")]
    [InlineData("<w:rFonts w:asciiTheme='majorHAnsi'/>")]
    [InlineData("<w:rFonts w:hint='eastAsia'/>")]
    [InlineData("<w:lang w:val='zz-ZZ'/>")]
    [InlineData("<w14:ligatures w14:val='standardContextual'/>")]
    [InlineData("<w:sz w:val='22'/><w:sz w:val='23'/>")]
    public void RejectsUnsupportedInheritedRunFormatting(string runProperties)
    {
        var styles = Styles($"<w:style w:type='paragraph' w:styleId='Normal'><w:rPr>{runProperties}</w:rPr></w:style>");
        Assert.Throws<InvalidDataException>(() => Read(styles: styles));
    }

    [Theory]
    [InlineData("<w:style w:type='paragraph' w:styleId='Replacement' w:default='1'/>")]
    [InlineData("<w:style w:styleId='Normal'><w:basedOn w:val='Another'/></w:style>")]
    [InlineData("<w:style w:styleId='Normal'><w:next w:val='Another'/></w:style>")]
    [InlineData("<w:style w:styleId='Normal'/><w:style w:styleId='Normal'/>")]
    [InlineData("<w:style w:type='character' w:styleId='DefaultFont' w:default='1'><w:rPr><w:b/></w:rPr></w:style>")]
    [InlineData("<w:docDefaults><w:pPrDefault><w:pPr><w:jc w:val='center'/></w:pPr></w:pPrDefault></w:docDefaults>")]
    [InlineData("<w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:line='278' w:lineRule='exact'/></w:pPr></w:pPrDefault></w:docDefaults>")]
    [InlineData("<w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:line='31681'/></w:pPr></w:pPrDefault></w:docDefaults>")]
    [InlineData("<w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:before='31681'/></w:pPr></w:pPrDefault></w:docDefaults>")]
    [InlineData("<w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:after='31681'/></w:pPr></w:pPrDefault></w:docDefaults>")]
    public void RejectsUnsupportedActiveStylesOrParagraphDefaults(string body) =>
        Assert.Throws<InvalidDataException>(() => Read(styles: Styles(body)));

    [Theory]
    [InlineData("documentProtection")]
    [InlineData("writeProtection")]
    [InlineData("trackRevisions")]
    [InlineData("attachedTemplate")]
    [InlineData("mailMerge")]
    public void RetainsSettingsEligibilityChecks(string name) =>
        Assert.Throws<InvalidDataException>(() => Read(settings: Settings($"<w:{name}/>")));

    [Fact]
    public void RejectsMalformedOrDuplicateCompatibilityMode()
    {
        Assert.Throws<InvalidDataException>(() => Read(settings: Settings(Modes(13))));
        Assert.Throws<InvalidDataException>(() => Read(settings: Settings(Modes(15, 14))));
        Assert.Throws<InvalidDataException>(() => Read(settings: Settings(
            "<w:compat><w:compatSetting w:name='compatibilityMode' w:uri='urn:unknown' w:val='15'/></w:compat>")));
        Assert.Throws<InvalidDataException>(() => Read(settings: Settings(
            "<w:compat><w:compatSetting w:name='compatibilityMode' w:uri='" + Compatibility + "'/></w:compat>")));
    }

    [Fact]
    public void RejectsAmbiguousOrUnresolvedThemeFonts()
    {
        var styles = Styles("""
            <w:style w:styleId="Normal"><w:rPr><w:rFonts w:asciiTheme="majorAscii" w:hAnsiTheme="minorHAnsi"/></w:rPr></w:style>
            """);
        Assert.Throws<InvalidDataException>(() => Read(styles: styles, theme: Theme()));
        Assert.Throws<InvalidDataException>(() => Read(styles: styles, theme: $"<a:theme xmlns:a='{A}'/>"));
        Assert.Throws<InvalidDataException>(() => Read(styles: styles, theme: $"<a:theme xmlns:a='{A}'>"));
    }

    [Fact]
    public void BoundsBytesDepthAndEntitiesAndChecksCancellation()
    {
        Assert.Throws<InvalidDataException>(() => Read(settings: "<!DOCTYPE x [<!ENTITY x 'boom'>]>" + Settings("")));
        var boundedByBytes = Settings(new string(' ', 525_000));
        using var large = new MemoryStream(Encoding.Unicode.GetPreamble().Concat(Encoding.Unicode.GetBytes(boundedByBytes)).ToArray());
        Assert.Throws<InvalidDataException>(() => OcsWordDefaultsXml.Read(large, null, null, default));
        var deep = string.Concat(Enumerable.Repeat("<w:inner>", 50)) + string.Concat(Enumerable.Repeat("</w:inner>", 50));
        Assert.Throws<InvalidDataException>(() => Read(styles: Styles("<w:style w:styleId='Other'>" + deep + "</w:style>")));
        using var canceled = new CancellationTokenSource();
        canceled.Cancel();
        Assert.Throws<OperationCanceledException>(() => OcsWordDefaultsXml.Read(null, null, null, canceled.Token));
    }

    private static string Styles(string body) => $"<w:styles xmlns:w='{W}' xmlns:w14='{W14}'>{body}</w:styles>";
    private static string Settings(string body) => $"<w:settings xmlns:w='{W}'>{body}</w:settings>";

    private static string Modes(params int[] modes) => "<w:compat>" + string.Concat(modes.Select(mode =>
        $"<w:compatSetting w:name='compatibilityMode' w:uri='{Compatibility}' w:val='{mode}'/>")) + "</w:compat>";

    private static string Theme() => $"""
        <a:theme xmlns:a="{A}"><a:themeElements><a:fontScheme name="Custom">
          <a:majorFont><a:latin typeface="Major typeface"/><a:ea typeface=""/><a:cs typeface=""/>
            <a:font script="Jpan" typeface="Script typeface"/></a:majorFont>
          <a:minorFont><a:latin typeface="Minor typeface"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
        </a:fontScheme></a:themeElements></a:theme>
        """;

    private static OcsWordDefaults Read(string? settings = null, string? styles = null, string? theme = null)
    {
        using var settingsInput = settings is null ? null : new ForwardInput(settings);
        using var stylesInput = styles is null ? null : new ForwardInput(styles);
        using var themeInput = theme is null ? null : new ForwardInput(theme);
        return OcsWordDefaultsXml.Read(settingsInput, stylesInput, themeInput, default).Defaults;
    }

    private sealed class ForwardInput(string xml) : Stream
    {
        private readonly MemoryStream input = new(Encoding.UTF8.GetBytes(xml));
        internal bool Closed { get; private set; }
        internal long BytesRead => input.Position;
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override int Read(byte[] buffer, int offset, int count) => input.Read(buffer, offset, Math.Min(count, 7));

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                Closed = true;
                input.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
