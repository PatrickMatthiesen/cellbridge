using System.Text;
using System.Xml.Linq;
using CellBridge.Client.PowerPoint;
using CellBridge.Client.Word;
using CellBridge.TestFixtures;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Tests;

public sealed class MacroDocumentTests
{
    private const string Manifest = "[Content_Types].xml";
    private const string WordMain = "word/document.xml";
    private const string PresentationMain = "ppt/presentation.xml";
    private const string Slide = "ppt/slides/slide1.xml";
    private static readonly XNamespace Types = "http://schemas.openxmlformats.org/package/2006/content-types";

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void WordParagraphEditsKeepTheMacroEnabledTypeAndUntouchedParts(bool includeProject)
    {
        var source = InertMacroOfficePackage.Create(".docm", includeProject: includeProject);
        var document = WordDocument.Open(source);
        var paragraph = Assert.Single(document.ReadParagraphs());
        document.ApplyEdits([new WordReplaceParagraph(paragraph.Reference, "Edited in .NET")]);
        var updated = document.ToArray();
        AssertOnlyChanged(source, updated, WordMain);
        Assert.Equal("Edited in .NET", Assert.Single(WordDocument.Open(updated).ReadParagraphs()).Text);

        using var input = new MemoryStream(updated);
        var projected = Assert.Single(WordEditingPackage.ReadView(input).Paragraphs);
        Assert.False(projected.ReadOnly);
        input.Position = 0;
        using var saved = WordEditingPackage.Apply(input, [projected with { Runs = [new("Edited in browser")] }]);
        AssertOnlyChanged(updated, saved.ToArray(), WordMain);
        Assert.Equal("Edited in browser", Assert.Single(WordDocument.Open(saved.ToArray()).ReadParagraphs()).Text);
        using var package = WordprocessingDocument.Open(saved, false);
        Assert.Equal(WordprocessingDocumentType.MacroEnabledDocument, package.DocumentType);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void PowerPointShapeEditsKeepTheMacroEnabledTypeAndUntouchedParts(bool includeProject)
    {
        var source = Presentation(includeProject: includeProject);
        var presentation = PowerPointPresentation.Open(source);
        var slide = Assert.Single(presentation.ListSlides());
        var shape = Assert.Single(slide.Shapes);
        presentation.SetShapeText(slide.Id, shape.Id, "Edited in .NET");
        var updated = presentation.ToArray();
        AssertOnlyChanged(source, updated, Slide);
        Assert.Equal("Edited in .NET", Assert.Single(PowerPointPresentation.Open(updated).ReadSlide(slide.Id).Shapes).Text);

        using var input = new MemoryStream(updated);
        var command = new PowerPointDocumentCommand(PowerPointDocumentOperation.SetShapeText, "v1", slide.Id, shape.Id, "Edited again");
        var (result, package) = PowerPointDocumentPackage.Execute(input, command, "v1", canEdit: true);
        Assert.Equal(PowerPointDocumentStatus.Success, result.Status);
        Assert.True(result.CanEdit);
        using var saved = Assert.IsType<MemoryStream>(package, exactMatch: false);
        AssertOnlyChanged(updated, saved.ToArray(), Slide);
        Assert.Equal("Edited again", Assert.Single(PowerPointPresentation.Open(saved.ToArray()).ReadSlide(slide.Id).Shapes).Text);
        using var opened = PresentationDocument.Open(saved, false);
        Assert.Equal(PresentationDocumentType.MacroEnabledPresentation, opened.DocumentType);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("application/vnd.openxmlformats-package.digital-signature-origin")]
    [InlineData("application/vnd.ms-office.activeX+xml")]
    [InlineData("application/vnd.ms-excel.macrosheet+xml")]
    public void ProtectedMacroPackagesCanBeReadButCannotBeEdited(string? restrictedType)
    {
        var wordBytes = Restrict(InertMacroOfficePackage.Create(".docm", signed: restrictedType is null), restrictedType);
        var document = WordDocument.Open(wordBytes);
        var paragraph = Assert.Single(document.ReadParagraphs());
        Assert.Throws<InvalidOperationException>(() => document.ApplyEdits([new WordReplaceParagraph(paragraph.Reference, "Blocked")]));
        Assert.Null(WordDocument.Merge(document, document, [new WordAppendParagraph("Blocked")]).Package);
        Assert.Equal(wordBytes, document.ToArray());
        using var wordInput = new MemoryStream(wordBytes);
        var view = WordEditingPackage.ReadView(wordInput);
        Assert.True(view.ReadOnly);
        wordInput.Position = 0;
        Assert.Throws<InvalidDataException>(() => WordEditingPackage.Apply(wordInput, view.Paragraphs));

        var slidesBytes = Restrict(Presentation(signed: restrictedType is null), restrictedType);
        var presentation = PowerPointPresentation.Open(slidesBytes);
        var slide = Assert.Single(presentation.ListSlides());
        var shape = Assert.Single(slide.Shapes);
        Assert.Throws<InvalidOperationException>(() => presentation.SetShapeText(slide.Id, shape.Id, "Blocked"));
        Assert.Throws<InvalidOperationException>(() => presentation.SetSlideNotes(slide.Id, "Blocked"));
        Assert.Throws<InvalidOperationException>(() => presentation.DeleteSlide(slide.Id));
        Assert.False(PowerPointPresentation.Merge(presentation, presentation, new PowerPointAddSlide(slide.Id)).Succeeded);
        Assert.Equal(slidesBytes, presentation.ToArray());

        var (read, unchanged) = PowerPointDocumentPackage.ExecuteSnapshot(presentation,
            new(PowerPointDocumentOperation.ListSlides), "v1", canEdit: true, CancellationToken.None);
        Assert.Equal(PowerPointDocumentStatus.Success, read.Status);
        Assert.False(read.CanEdit);
        Assert.Null(unchanged);
        var (write, update) = PowerPointDocumentPackage.ExecuteSnapshot(presentation,
            new(PowerPointDocumentOperation.SetShapeText, "v1", slide.Id, shape.Id, "Blocked"),
            "v1", canEdit: true, CancellationToken.None);
        Assert.Equal(PowerPointDocumentStatus.Unsupported, write.Status);
        Assert.Null(update);
    }

    [Theory]
    [InlineData(".docm", WordMain, "application/vnd.ms-word.template.macroEnabledTemplate.main+xml")]
    [InlineData(".pptm", PresentationMain, "application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml")]
    public void UnrelatedMacroEnabledDocumentTypesRemainUnsupported(string extension, string main, string unsupportedType)
    {
        var parts = InertMacroOfficePackage.ReadParts(InertMacroOfficePackage.Create(extension));
        EditXml(parts, Manifest, xml => xml.Root!.Elements(Types + "Override")
            .Single(element => (string?)element.Attribute("PartName") == "/" + main)
            .SetAttributeValue("ContentType", unsupportedType));
        var source = InertMacroOfficePackage.WriteParts(parts);
        if (extension == ".docm")
            Assert.Throws<InvalidDataException>(() => WordDocument.Open(source));
        else
            Assert.Throws<InvalidDataException>(() => PowerPointPresentation.Open(source));
    }

    [Fact]
    public void MissingVbaRelationshipTargetMakesThePackageInvalid()
    {
        var word = InertMacroOfficePackage.ReadParts(InertMacroOfficePackage.Create(".docm"));
        Assert.True(word.Remove("word/opaque/project.bin"));
        Assert.Throws<InvalidDataException>(() => WordDocument.Open(InertMacroOfficePackage.WriteParts(word)));

        var slides = InertMacroOfficePackage.ReadParts(Presentation());
        Assert.True(slides.Remove("ppt/opaque/project.bin"));
        Assert.Throws<InvalidDataException>(() => PowerPointPresentation.Open(InertMacroOfficePackage.WriteParts(slides)));
    }

    [Fact]
    public void WordDoesNotEditAProjectDependencyEvenWhenItIsTheMainDocument()
    {
        var parts = InertMacroOfficePackage.ReadParts(InertMacroOfficePackage.Create(".docm"));
        EditXml(parts, "word/opaque/_rels/project.bin.rels", xml => xml.Root!.Add(
            new XElement(xml.Root.Name.Namespace + "Relationship", new XAttribute("Id", "custom"),
                new XAttribute("Type", "urn:dependency"), new XAttribute("Target", "../document.xml"))));
        var source = InertMacroOfficePackage.WriteParts(parts);
        var document = WordDocument.Open(source);
        var paragraph = Assert.Single(document.ReadParagraphs());
        Assert.Throws<InvalidOperationException>(() => document.ApplyEdits([new WordReplaceParagraph(paragraph.Reference, "Blocked")]));
        Assert.Equal(source, document.ToArray());
    }

    private static byte[] Presentation(bool signed = false, bool includeProject = true)
    {
        XNamespace presentation = "http://schemas.openxmlformats.org/presentationml/2006/main";
        var parts = InertMacroOfficePackage.ReadParts(InertMacroOfficePackage.Create(".pptm", signed, includeProject));
        EditXml(parts, Slide, xml => xml.Descendants(presentation + "spTree").Single().Add(XElement.Parse("""
            <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
              <p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Original title</a:t></a:r></a:p></p:txBody>
            </p:sp>
            """)));
        return InertMacroOfficePackage.WriteParts(parts);
    }

    private static byte[] Restrict(byte[] source, string? contentType)
    {
        if (contentType is null)
            return source;
        var parts = InertMacroOfficePackage.ReadParts(source);
        parts["opaque/restricted.xml"] = "<inert/>"u8.ToArray();
        EditXml(parts, Manifest, xml => xml.Root!.Add(new XElement(Types + "Override",
            new XAttribute("PartName", "/opaque/restricted.xml"), new XAttribute("ContentType", contentType))));
        return InertMacroOfficePackage.WriteParts(parts);
    }

    private static void EditXml(Dictionary<string, byte[]> parts, string path, Action<XDocument> edit)
    {
        var xml = XDocument.Parse(Encoding.UTF8.GetString(parts[path]));
        edit(xml);
        parts[path] = Encoding.UTF8.GetBytes(xml.ToString(SaveOptions.DisableFormatting));
    }

    private static void AssertOnlyChanged(byte[] source, byte[] updated, string changedPart)
    {
        var before = InertMacroOfficePackage.ReadParts(source);
        var after = InertMacroOfficePackage.ReadParts(updated);
        Assert.Equal(before.Keys.Order(), after.Keys.Order());
        foreach (var (path, bytes) in before.Where(part => part.Key != changedPart))
            Assert.Equal(bytes, after[path]);
    }
}
