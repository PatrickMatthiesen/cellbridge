using System.Text;
using System.Xml.Linq;
using CellBridge.AspNetCore;

namespace CellBridge.FssHttp.Tests;

public sealed class OcsPresentationNamesTests
{
    private const string P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private const string P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";
    private const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string Rel = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string Types = "http://schemas.openxmlformats.org/package/2006/content-types";
    private const string Presentation = "ppt/presentation.xml";
    private const string PresentationRels = "ppt/_rels/presentation.xml.rels";
    private const string Master = "ppt/slideMasters/slideMaster7.xml";
    private const string MasterRels = "ppt/slideMasters/_rels/slideMaster7.xml.rels";
    private const string Layout = "ppt/slideLayouts/slideLayout4.xml";
    private const string LayoutRels = "ppt/slideLayouts/_rels/slideLayout4.xml.rels";
    private const string Slide = "ppt/slides/slide3.xml";
    private const string SlideRels = "ppt/slides/_rels/slide3.xml.rels";
    private const string Theme = "ppt/theme/theme2.xml";
    private const string WireMaster = "ppt/slideMasters/slideMaster_80000000_E6506F03.xml";
    private const string WireMasterRels = "ppt/slideMasters/_rels/slideMaster_80000000_E6506F03.xml.rels";
    private const string WireLayout = "ppt/slideLayouts/slideLayout_80000001_14E4A64C.xml";
    private const string WireLayoutRels = "ppt/slideLayouts/_rels/slideLayout_80000001_14E4A64C.xml.rels";
    private const string WireSlide = "ppt/slides/slide_100_E863B026.xml";
    private const string WireSlideRels = "ppt/slides/_rels/slide_100_E863B026.xml.rels";
    private const string WireTheme = "ppt/theme/theme_80000000_E6506F03.xml";

    [Fact]
    public void Builds_wire_paths_using_relationship_and_creation_ids()
    {
        var files = PresentationParts();
        var opened = new Dictionary<string, Stream>(StringComparer.Ordinal);
        var aliases = OcsPresentationNames.Build(files.Keys.ToHashSet(StringComparer.Ordinal), name =>
        {
            var input = Utf8(files[name]);
            opened.Add(name, input);
            return input;
        }, default);

        Assert.Equal(8, aliases.Count);
        Assert.Equal(WireMaster, aliases[Master]);
        Assert.Equal(WireMasterRels, aliases[MasterRels]);
        Assert.Equal(WireLayout, aliases[Layout]);
        Assert.Equal(WireLayoutRels, aliases[LayoutRels]);
        Assert.Equal(WireSlide, aliases[Slide]);
        Assert.Equal(WireSlideRels, aliases[SlideRels]);
        Assert.Equal(WireTheme, aliases[Theme]);
        Assert.DoesNotContain("ppt/theme/_rels/theme2.xml.rels", files.Keys);
        Assert.Equal("ppt/theme/_rels/theme_80000000_E6506F03.xml.rels", aliases["ppt/theme/_rels/theme2.xml.rels"]);
        Assert.Equal(new[] { Layout, Master, MasterRels, Presentation, PresentationRels, Slide }.Order(),
            opened.Keys.Order());
        Assert.Equal(opened.Keys.Order(), files.Keys.Where(OcsPresentationNames.IsMappingPart).Order());
        Assert.All(opened.Values, stream => Assert.False(stream.CanRead));
        Assert.False(aliases.ContainsKey(Slide.ToUpperInvariant()));
    }

    [Theory]
    [InlineData(Master, MasterRels)]
    [InlineData(Layout, LayoutRels)]
    [InlineData(Theme, "ppt/theme/_rels/theme2.xml.rels")]
    public void Restored_parts_and_their_relationships_use_the_same_paths_as_a_cold_host(string part, string rels)
    {
        var aliases = Build(PresentationParts());
        using var presentation = new OcsPresentation(aliases, new OcsBlobBudget());
        Assert.Equal(part, presentation.HostName(aliases[part]));
        Assert.Contains(aliases[part], presentation.AliasedParts);
        Assert.False(presentation.RemovePartAlias(aliases[rels]));
        Assert.True(presentation.RemovePartAlias(aliases[part]));
        Assert.DoesNotContain(aliases[part], presentation.AliasedParts);
        Assert.Equal(aliases[part], presentation.HostName(aliases[part]));
        Assert.Equal(aliases[rels], presentation.HostName(aliases[rels]));
        Assert.Equal(Slide, presentation.HostName(WireSlide));
    }

    [Fact]
    public void Accepts_canonical_paths_and_rewrites_metadata_in_both_directions()
    {
        var host = PresentationParts();
        var aliases = Build(host);
        var reverse = aliases.ToDictionary(pair => pair.Value, pair => pair.Key, StringComparer.Ordinal);
        var wire = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var (name, data) in host)
        {
            string wireName = aliases.GetValueOrDefault(name, name);
            string wireData = Rewrite(name, data, aliases) ?? data;
            wire.Add(wireName, wireData);
            string hostData = Rewrite(wireName, wireData, reverse) ?? wireData;
            if (wireData != data)
                Assert.True(XNode.DeepEquals(XDocument.Parse(data), XDocument.Parse(hostData)));
            else
                Assert.Equal(data, hostData);
        }

        Assert.Empty(Build(wire));
        Assert.Contains("Target=\"/ppt/slides/slide_100_E863B026.xml\"", wire[PresentationRels]);
        Assert.Contains("Target=\"../slideLayouts/slideLayout_80000001_14E4A64C.xml\"", wire[WireSlideRels]);
        Assert.Contains("Target=\"../slideMasters/slideMaster_80000000_E6506F03.xml\"", wire[WireLayoutRels]);
        Assert.Contains("Target=\"../theme/theme_80000000_E6506F03.xml\"", wire[WireMasterRels]);
        Assert.Contains("PartName=\"/" + WireSlide + "\"", wire["[Content_Types].xml"]);

        wire[WireSlide] = SlideMarkup("sld", 789);
        Assert.Throws<InvalidDataException>(() => Build(wire));
    }

    [Fact]
    public void Preserves_relative_path_spelling_fragments_and_unrelated_metadata()
    {
        string input = $"""
            <?xml version="1.0" standalone="yes"?>
            <r:Relationships xmlns:r="{Rel}" xmlns:a="urn:extra">
              <!-- keep me -->
              <r:Relationship Id="relative" TargetMode="Internal" Target="./../slides/./slide3.xml#shape"/>
              <r:Relationship Id="external" TargetMode="External" Target="/{Slide}"/>
              <r:Relationship Id="self" Target="#shape"/>
              <r:Relationship Id="image" Target="../media/a%20b.png"/>
              <a:Extension Target="../slides/slide3.xml"><r:Relationship Target="../slides/slide3.xml"/></a:Extension>
            </r:Relationships>
            """;
        var aliases = Build(PresentationParts());

        var output = Rewrite(LayoutRels, input, aliases);

        Assert.NotNull(output);
        var expected = XDocument.Parse(input.Replace("./../slides/./slide3.xml#shape",
            "./../slides/./slide_100_E863B026.xml#shape", StringComparison.Ordinal), LoadOptions.PreserveWhitespace);
        Assert.True(XNode.DeepEquals(expected, XDocument.Parse(output, LoadOptions.PreserveWhitespace)));
        Assert.Contains("standalone=\"yes\"", output);
        Assert.Contains("Target=\"" + WireSlide + "\"", Rewrite("_rels/.rels",
            Relationships(Relationship("root", "slide", Slide)), aliases));
    }

    [Fact]
    public void Leaves_streams_open_and_writes_nothing_when_no_target_matches()
    {
        using var input = Utf8(Relationships(Relationship("other", "slide", "slides/SLIDE3.xml")));
        using var output = new MemoryStream();
        Assert.False(OcsPresentationNames.Rewrite(PresentationRels, input, output, Build(PresentationParts()), default));
        Assert.True(input.CanRead);
        Assert.True(output.CanWrite);
        Assert.Equal(0, output.Length);
    }

    [Theory]
    [InlineData("missing creation ID")]
    [InlineData("duplicate creation ID")]
    [InlineData("out of range creation ID")]
    [InlineData("wrong creation scope")]
    [InlineData("missing layout")]
    [InlineData("orphaned slide")]
    [InlineData("ambiguous casing")]
    [InlineData("duplicate slide ID")]
    [InlineData("duplicate relationship ID")]
    [InlineData("external naming relationship")]
    [InlineData("wrong relationship type")]
    [InlineData("theme without slide master")]
    [InlineData("wire name collision")]
    [InlineData("DTD")]
    public void Rejects_unproven_or_ambiguous_names(string problem)
    {
        var files = PresentationParts();
        switch (problem)
        {
            case "missing creation ID": files[Slide] = $"<p:sld xmlns:p=\"{P}\"/>"; break;
            case "duplicate creation ID": files[Slide] = files[Slide].Replace("</p:ext>",
                "<p14:creationId val=\"54\"/></p:ext>", StringComparison.Ordinal); break;
            case "out of range creation ID": files[Slide] = files[Slide].Replace("3898847270",
                "4294967296", StringComparison.Ordinal); break;
            case "wrong creation scope": files[Slide] = files[Slide].Replace("p:cSld", "p:ext", StringComparison.Ordinal); break;
            case "missing layout": files.Remove(Layout); break;
            case "orphaned slide": files["ppt/slides/slide5.xml"] = SlideMarkup("sld", 10); break;
            case "ambiguous casing": files[Slide.ToUpperInvariant()] = files[Slide]; break;
            case "duplicate slide ID": files[Presentation] = files[Presentation].Replace("</p:sldIdLst>",
                "<p:sldId id=\"256\" r:id=\"extra\"/></p:sldIdLst>", StringComparison.Ordinal); break;
            case "duplicate relationship ID": files[PresentationRels] = files[PresentationRels].Replace("</Relationships>",
                Relationship("slide", "slide", Slide) + "</Relationships>", StringComparison.Ordinal); break;
            case "external naming relationship": files[PresentationRels] = files[PresentationRels].Replace("Id=\"slide\"",
                "Id=\"slide\" TargetMode=\"External\"", StringComparison.Ordinal); break;
            case "wrong relationship type": files[PresentationRels] = files[PresentationRels].Replace("/slide\"",
                "/slideLayout\"", StringComparison.Ordinal); break;
            case "theme without slide master": files["ppt/theme/theme9.xml"] = files[Theme]; break;
            case "wire name collision": files[WireSlide] = files[Slide]; break;
            case "DTD": files[Slide] = "<!DOCTYPE p:sld>" + files[Slide]; break;
        }

        Assert.Throws<InvalidDataException>(() => Build(files));
    }

    [Theory]
    [InlineData("../../ppt/slides/slide3.xml")]
    [InlineData("/ppt/slides/../slides/slide3.xml")]
    [InlineData("//ppt/slides/slide3.xml")]
    [InlineData("slides/%73lide3.xml")]
    [InlineData("slides/%2e%2e/slides/slide3.xml")]
    [InlineData("slides%2Fslide3.xml")]
    [InlineData("slides\\slide3.xml")]
    [InlineData("https://example.test/slide3.xml")]
    public void Rejects_unsafe_internal_targets(string target)
    {
        var aliases = Build(PresentationParts());
        Assert.Throws<InvalidDataException>(() => Rewrite(PresentationRels,
            Relationships(Relationship("slide", "slide", target)), aliases));
    }

    [Theory]
    [InlineData("ppt/slideMasters/slideMaster3.xml")]
    [InlineData("ppt/slides/../slide3.xml")]
    [InlineData("ppt/slides/..")]
    [InlineData("ppt/slides/%2fslide3.xml")]
    public void Rejects_unsafe_aliases(string destination)
    {
        var aliases = new Dictionary<string, string>(StringComparer.Ordinal) { [Slide] = destination };
        Assert.Throws<InvalidDataException>(() => Rewrite(PresentationRels,
            Relationships(Relationship("slide", "slide", "/" + Slide)), aliases));
    }

    [Fact]
    public void Honors_cancellation_before_accessing_xml()
    {
        using var input = Utf8("");
        using var output = new MemoryStream();
        var ct = new CancellationToken(canceled: true);
        Assert.Throws<OperationCanceledException>(() => OcsPresentationNames.Build(
            new HashSet<string>(), _ => throw new InvalidOperationException(), ct));
        Assert.Throws<OperationCanceledException>(() => OcsPresentationNames.Rewrite(
            PresentationRels, input, output, new Dictionary<string, string>(), ct));
    }

    private static Dictionary<string, string> PresentationParts() => new(StringComparer.Ordinal)
    {
        [Presentation] = $"""
            <p:presentation xmlns:p="{P}" xmlns:r="{R}">
              <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="master"/></p:sldMasterIdLst>
              <p:sldIdLst><p:sldId id="256" r:id="slide"/></p:sldIdLst>
            </p:presentation>
            """,
        [PresentationRels] = Relationships(Relationship("master", "slideMaster", "slideMasters/slideMaster7.xml") +
            Relationship("slide", "slide", "/" + Slide) + Relationship("theme", "theme", "theme/theme2.xml")),
        [Master] = SlideMarkup("sldMaster", 0xE6506F03,
            "<p:sldLayoutIdLst><p:sldLayoutId id=\"2147483649\" r:id=\"layout\"/></p:sldLayoutIdLst>"),
        [MasterRels] = Relationships(Relationship("layout", "slideLayout", "../slideLayouts/slideLayout4.xml") +
            Relationship("theme", "theme", "../theme/theme2.xml")),
        [Layout] = SlideMarkup("sldLayout", 0x14E4A64C),
        [LayoutRels] = Relationships(Relationship("master", "slideMaster", "../slideMasters/slideMaster7.xml")),
        [Slide] = SlideMarkup("sld", 0xE863B026),
        [SlideRels] = Relationships(Relationship("layout", "slideLayout", "../slideLayouts/slideLayout4.xml")),
        [Theme] = "<theme/>",
        ["ppt/media/image1.png"] = "unused",
        ["[Content_Types].xml"] = $"""
            <Types xmlns="{Types}">
              <Default Extension="png" ContentType="image/png"/>
              <Override PartName="/{Slide}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
            </Types>
            """,
    };

    private static string SlideMarkup(string root, uint creationId, string afterCommonSlide = "") => $"""
        <p:{root} xmlns:p="{P}" xmlns:p14="{P14}" xmlns:r="{R}" xmlns:other="urn:other">
          <p:cSld>
            <p:spTree><p:extLst><p:ext><p14:creationId val="1"/></p:ext></p:extLst></p:spTree>
            <p:extLst><p:ext><other:creationId val="2"/><p14:creationId val="{creationId}"/></p:ext></p:extLst>
          </p:cSld>
          {afterCommonSlide}
        </p:{root}>
        """;

    private static string Relationships(string elements) => $"<Relationships xmlns=\"{Rel}\">{elements}</Relationships>";

    private static string Relationship(string id, string type, string target) =>
        $"<Relationship Id=\"{id}\" Type=\"{R}/{type}\" Target=\"{target}\"/>";

    private static MemoryStream Utf8(string xml) => new(Encoding.UTF8.GetBytes(xml));

    private static Dictionary<string, string> Build(Dictionary<string, string> files) =>
        OcsPresentationNames.Build(files.Keys.ToHashSet(StringComparer.Ordinal), name => Utf8(files[name]), default);

    private static string? Rewrite(string name, string xml, IReadOnlyDictionary<string, string> aliases)
    {
        using var input = Utf8(xml);
        using var output = new MemoryStream();
        return OcsPresentationNames.Rewrite(name, input, output, aliases, default)
            ? Encoding.UTF8.GetString(output.ToArray()) : null;
    }
}
