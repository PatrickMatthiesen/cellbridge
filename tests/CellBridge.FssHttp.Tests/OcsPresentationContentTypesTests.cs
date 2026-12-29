using System.Text;
using System.Xml.Linq;
using CellBridge.AspNetCore;

namespace CellBridge.FssHttp.Tests;

public sealed class OcsPresentationContentTypesTests
{
    private const string Namespace = "http://schemas.openxmlformats.org/package/2006/content-types";
    private const string OfficeType = "application/vnd.openxmlformats-officedocument.";
    private const string PresentationType = OfficeType + "presentationml.";
    private const string RelationshipsType = "application/vnd.openxmlformats-package.relationships+xml";
    private const string RevisionType = "application/vnd.ms-powerpoint.revisioninfo+xml";
    private const string MainType = PresentationType + "presentation.main+xml";
    private const string MainPart = "ppt/presentation.xml";
    private const string XmlDefault = """<Default Extension="xml" ContentType="application/xml"/>""";
    private const string MainOverride = $"""<Override PartName="/{MainPart}" ContentType="{MainType}"/>""";
    private const string Baseline = XmlDefault + MainOverride;

    [Fact]
    public void Restores_the_host_types_after_a_sparse_native_update()
    {
        var host = Baseline +
            Default("jpeg", "image/jpeg") +
            Override("ppt/slides/slide1.xml", PresentationType + "slide+xml") +
            Override("ppt/slides/slide2.xml", PresentationType + "slide+xml") +
            Override("ppt/media/picture.jpeg", "image/jpeg") +
            Override("ppt/viewProps.xml", PresentationType + "viewProps+xml");
        var wire = Baseline + Default("rels", RelationshipsType) +
            Override("ppt/slides/slide2.xml", PresentationType + "slide+xml");

        var result = Project(host, wire,
        [
            "ppt/slides/slide1.xml", "ppt/slides/slide_100_E863B026.xml", "ppt/revisionInfo.xml",
            "ppt/viewProps.xml", "ppt/media/picture.jpeg", "_rels/.rels",
            "ppt/slides/_rels/slide_100_E863B026.xml.rels"
        ]);

        Assert.Equal(PresentationType + "slide+xml", Type(result, "ppt/slides/slide1.xml"));
        Assert.Equal(PresentationType + "slide+xml", Type(result, "ppt/slides/slide_100_E863B026.xml"));
        Assert.Equal(RevisionType, Type(result, "ppt/revisionInfo.xml"));
        Assert.Equal(PresentationType + "viewProps+xml", Type(result, "ppt/viewProps.xml"));
        Assert.Equal("image/jpeg", Type(result, "ppt/media/picture.jpeg"));
        Assert.Equal("image/jpeg", ReadTypes(result, "Default", "Extension")["jpeg"]);
        Assert.Equal(RelationshipsType, Type(result, "_rels/.rels"));
        Assert.Equal(RelationshipsType, Type(result, "ppt/slides/_rels/slide_100_E863B026.xml.rels"));
        Assert.DoesNotContain("/ppt/slides/slide2.xml", ReadTypes(result, "Override", "PartName").Keys);
        Assert.DoesNotContain("/[Content_Types].xml", ReadTypes(result, "Override", "PartName").Keys);
    }

    [Theory]
    [InlineData("ppt/slides/slide17.xml", PresentationType + "slide+xml")]
    [InlineData("ppt/slides/slide_100_1.xml", PresentationType + "slide+xml")]
    [InlineData("ppt/slideLayouts/slideLayout_8000000B_EA7221DE.xml", PresentationType + "slideLayout+xml")]
    [InlineData("ppt/slideMasters/slideMaster_80000000_E6506F03.xml", PresentationType + "slideMaster+xml")]
    [InlineData("ppt/theme/theme_80000000_E6506F03.xml", OfficeType + "theme+xml")]
    [InlineData("ppt/notesSlides/notesSlide1.xml", PresentationType + "notesSlide+xml")]
    [InlineData("ppt/notesMasters/notesMaster1.xml", PresentationType + "notesMaster+xml")]
    [InlineData("ppt/handoutMasters/handoutMaster1.xml", PresentationType + "handoutMaster+xml")]
    [InlineData("docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml")]
    [InlineData("docProps/app.xml", OfficeType + "extended-properties+xml")]
    [InlineData("customXml/item1.xml", "application/xml")]
    [InlineData("ppt/presProps.xml", PresentationType + "presProps+xml")]
    [InlineData("ppt/tableStyles.xml", PresentationType + "tableStyles+xml")]
    [InlineData("ppt/revisionInfo.xml", RevisionType)]
    public void Types_known_additions_without_an_uploaded_manifest(string path, string contentType)
    {
        Assert.Equal(contentType, Type(Project(Baseline, null, [path]), path));
    }

    [Fact]
    public void Projects_uploaded_overrides_and_defaults_onto_the_final_package()
    {
        const string wirePath = "ppt/slides/slide_100_E863B026.xml";
        const string hostPath = "ppt/slides/slide7.xml";
        const string extensionPart = "ppt/view/extension.xml";
        const string extensionType = "application/vnd.example.presentation-extension+xml";
        var wire = Override(wirePath, PresentationType + "slide+xml") +
            Override(extensionPart, extensionType) +
            Default("PNG", "image/png");

        var result = Project(Baseline, wire, [hostPath, extensionPart, "ppt/media/image1.png"],
            new Dictionary<string, string>(StringComparer.Ordinal) { [wirePath] = hostPath });

        Assert.Equal(PresentationType + "slide+xml", Type(result, hostPath));
        Assert.Equal(extensionType, Type(result, extensionPart));
        Assert.Equal("image/png", Type(result, "ppt/media/image1.png"));
        Assert.DoesNotContain("/" + wirePath, ReadTypes(result, "Override", "PartName").Keys);
    }

    [Theory]
    [InlineData("ppt/slides/unknown.xml")]
    [InlineData("ppt/slides/archive/slide1.xml")]
    [InlineData("ppt/slides/slide_100_E863B026_extra.xml")]
    [InlineData("ppt/Slides/slide1.xml")]
    [InlineData("ppt/media/data.bin")]
    public void Rejects_unknown_parts_without_a_specific_type(string path)
    {
        Assert.Throws<InvalidDataException>(() => Project(Baseline, Baseline, [path]));
    }

    [Fact]
    public void Matches_wire_overrides_case_sensitively()
    {
        const string wirePath = "ppt/custom/Extension.xml";
        const string hostPath = "ppt/custom/extension.xml";
        var wire = Override(wirePath, "application/vnd.example.extension+xml");

        Assert.Throws<InvalidDataException>(() => Project(Baseline, wire, [hostPath]));
    }

    [Fact]
    public void Preserves_an_explicit_custom_xml_content_type()
    {
        const string path = "customXml/item1.xml";
        const string customType = "application/vnd.example.custom+xml";

        Assert.Equal(customType, Type(Project(Baseline + Override(path, customType), Baseline, [path]), path));
    }

    [Fact]
    public void Rejects_conflicting_projected_overrides()
    {
        const string wirePath = "ppt/slides/slide_100_E863B026.xml";
        const string hostPath = "ppt/slides/slide1.xml";
        var wire = Override(wirePath, PresentationType + "slide+xml") +
            Override(hostPath, PresentationType + "slideLayout+xml");

        Assert.Throws<InvalidDataException>(() => Project(Baseline, wire, [hostPath],
            new Dictionary<string, string>(StringComparer.Ordinal) { [wirePath] = hostPath }));
    }

    [Fact]
    public void Rejects_a_wire_override_that_retypes_a_retained_host_part()
    {
        const string path = "ppt/media/image1.png";
        var host = Baseline + Override(path, "image/png");
        var wire = Override(path, "image/jpeg");

        Assert.Throws<InvalidDataException>(() => Project(host, wire, [path]));
    }

    [Fact]
    public void Rejects_conflicting_defaults_without_retyping_parts()
    {
        var host = Baseline + Default("png", "image/png");
        var wire = Default("PNG", "image/jpeg");

        Assert.Throws<InvalidDataException>(() => Project(host, wire, ["ppt/media/image1.png"]));
    }

    [Theory]
    [InlineData("application/xml")]
    [InlineData(PresentationType + "slideLayout+xml")]
    [InlineData("application/vnd.ms-office.vbaProject")]
    [InlineData("application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml")]
    [InlineData(OfficeType + "spreadsheetml.sheet.main+xml")]
    [InlineData("image/*")]
    [InlineData("not a MIME type")]
    public void Rejects_incompatible_or_invalid_types_for_a_known_part(string contentType)
    {
        const string path = "ppt/slides/slide1.xml";

        Assert.Throws<InvalidDataException>(() => Project(Baseline, Override(path, contentType), [path]));
    }

    [Fact]
    public void Rejects_vba_paths_even_when_given_an_opaque_content_type()
    {
        const string path = "ppt/vbaProject.bin";

        Assert.Throws<InvalidDataException>(() => Project(Baseline, Default("bin", "application/octet-stream"), [path]));
    }

    [Fact]
    public void Rejects_an_original_manifest_without_a_pptx_main_type()
    {
        Assert.Throws<InvalidDataException>(() => Project(XmlDefault, Baseline, []));
    }

    [Theory]
    [InlineData(XmlDefault + """<Default Extension="XML" ContentType="text/xml"/>""")]
    [InlineData(MainOverride + MainOverride)]
    [InlineData("""<Override PartName="/ppt/../slide1.xml" ContentType="application/xml"/>""")]
    [InlineData("""<Override PartName="//slide1.xml" ContentType="application/xml"/>""")]
    [InlineData("""<Default Extension="xml" ContentType="application/xml"><Nested/></Default>""")]
    [InlineData("<Override")]
    public void Rejects_invalid_manifest_declarations(string declarations)
    {
        Assert.Throws<InvalidDataException>(() => Project(Baseline, declarations, []));
    }

    [Fact]
    public void Prohibits_dtds_and_leaves_stream_ownership_with_the_caller()
    {
        using var original = Manifest(Baseline);
        using var wire = new MemoryStream(Encoding.UTF8.GetBytes("""<!DOCTYPE Types SYSTEM "file:///unused">""" +
            $"""<Types xmlns="{Namespace}"/>"""));
        using var output = new MemoryStream();

        Assert.Throws<InvalidDataException>(() => OcsPresentationContentTypes.WriteHost(original, wire, output,
            new HashSet<string>(StringComparer.Ordinal) { MainPart }, new Dictionary<string, string>(), default));
        Assert.True(original.CanRead);
        Assert.True(wire.CanRead);
        Assert.True(output.CanWrite);
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void Bounds_manifest_xml()
    {
        var wire = "<!--" + new string('a', 4 * 1024 * 1024) + "-->";

        Assert.Throws<InvalidDataException>(() => Project(Baseline, wire, []));
    }

    [Fact]
    public void Honors_cancellation()
    {
        using var original = Manifest(Baseline);
        using var output = new MemoryStream();
        using var cts = new CancellationTokenSource();
        cts.Cancel();

        Assert.Throws<OperationCanceledException>(() => OcsPresentationContentTypes.WriteHost(original, null, output,
            new HashSet<string>(StringComparer.Ordinal) { MainPart }, new Dictionary<string, string>(), cts.Token));
        Assert.Equal(0, original.Position);
        Assert.Equal(0, output.Length);
    }

    private static XElement Project(string host, string? wire, string[] members,
        IReadOnlyDictionary<string, string>? renames = null)
    {
        using var original = Manifest(host);
        using var uploaded = wire is null ? null : Manifest(wire);
        using var output = new MemoryStream();
        var names = new HashSet<string>(members, StringComparer.Ordinal) { MainPart, "[Content_Types].xml" };
        OcsPresentationContentTypes.WriteHost(original, uploaded, output, names, renames ?? new Dictionary<string, string>(),
            CancellationToken.None);
        output.Position = 0;
        return XElement.Load(output);
    }

    private static MemoryStream Manifest(string declarations) =>
        new(Encoding.UTF8.GetBytes($"""<Types xmlns="{Namespace}">{declarations}</Types>"""));

    private static string Default(string extension, string contentType) =>
        $"""<Default Extension="{extension}" ContentType="{contentType}"/>""";

    private static string Override(string name, string contentType) =>
        $"""<Override PartName="/{name}" ContentType="{contentType}"/>""";

    private static string Type(XElement manifest, string path) =>
        ReadTypes(manifest, "Override", "PartName").GetValueOrDefault("/" + path) ??
        ReadTypes(manifest, "Default", "Extension", StringComparer.OrdinalIgnoreCase)[Path.GetExtension(path).TrimStart('.')];

    private static Dictionary<string, string> ReadTypes(XElement manifest, string element, string key,
        StringComparer? comparer = null) =>
        manifest.Elements(XName.Get(element, Namespace)).ToDictionary(entry => (string)entry.Attribute(key)!,
            entry => (string)entry.Attribute("ContentType")!, comparer ?? StringComparer.Ordinal);
}
