using System.IO.Compression;
using System.Xml.Linq;
using CellBridge.Client.PowerPoint;

namespace CellBridge.Client.Tests;

public sealed class PowerPointPackagePerformanceTests
{
    private const int SlideCount = 128;
    private const uint LastSlide = 256;
    private const uint PenultimateSlide = LastSlide + 2;
    private const string Presentation = "ppt/presentation.xml";
    private const string PresentationRelationships = "ppt/_rels/presentation.xml.rels";
    private const string ContentTypes = "[Content_Types].xml";
    private static readonly OfficePackageLimits Limits = new();
    private static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace Rel = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace Ct = "http://schemas.openxmlformats.org/package/2006/content-types";

    [Fact]
    public void Opens128SlidesInPresentationOrderAndResolvesNotes()
    {
        var source = PowerPointPresentation.Open(CreateDeck());
        source.SetSlideNotes(LastSlide, "Last slide notes");
        source.SetSlideNotes(PenultimateSlide, "Earlier notes\nSecond line");

        using var package = source.OpenPackage();
        var slides = package.ListSlides();
        Assert.Equal(Enumerable.Range(1, SlideCount).Select(number => SlideId(number, SlideCount)),
            slides.Select(slide => slide.Id));
        Assert.Equal(Enumerable.Range(0, SlideCount), slides.Select(slide => slide.Position));
        Assert.All(slides.Take(SlideCount - 2), slide => Assert.Null(slide.Notes));
        Assert.Equal("Earlier notes\nSecond line", slides[^2].Notes);
        Assert.Equal("Last slide notes", slides[^1].Notes);
        Assert.Equal(("", false), package.ReadSlideNotesForEditor(slides[0].Id));
        Assert.Equal(("Last slide notes", false), package.ReadSlideNotesForEditor(LastSlide));
    }

    [Fact]
    public void OpeningAllocatesProportionallyToSlideCount()
    {
        using var smaller = new RawOfficeZip.Snapshot(CreateDeck()).Open(Limits, Budget());
        using var larger = new RawOfficeZip.Snapshot(CreateDeck(SlideCount * 4)).Open(Limits, Budget());
        _ = MeasureOpenAllocations(smaller);
        _ = MeasureOpenAllocations(larger);

        var smallBytes = MeasureOpenAllocations(smaller);
        var largeBytes = MeasureOpenAllocations(larger);
        Assert.True(largeBytes < smallBytes * 6,
            $"Opening {SlideCount} slides allocated {smallBytes:N0} bytes. Opening {SlideCount * 4} allocated {largeBytes:N0} bytes.");
    }

    [Fact]
    public void DuplicatePresentationRelationshipIdIsRejected()
    {
        var snapshot = new RawOfficeZip.Snapshot(CreateDeck(slideCount: 4, duplicateRelationshipId: true));

        var error = Assert.Throws<InvalidDataException>(() => new PowerPointPackage(snapshot));
        Assert.Equal($"'{PresentationRelationships}' contains duplicate relationship IDs.", error.Message);
    }

    [Fact]
    public void AddingNotesImmediatelyUpdatesSlideAndPresentationRelationships()
    {
        using var package = new PowerPointPackage(new RawOfficeZip.Snapshot(CreateDeck()));
        Assert.Equal(("", false), package.ReadSlideNotesForEditor(LastSlide));

        package.SetSlideNotes(LastSlide, "First notes");
        Assert.Equal(("First notes", false), package.ReadSlideNotesForEditor(LastSlide));
        package.SetSlideNotes(LastSlide, "Updated notes");
        Assert.Equal(("Updated notes", false), package.ReadSlideNotesForEditor(LastSlide));
        Assert.Equal(("", false), package.ReadSlideNotesForEditor(PenultimateSlide));
        package.SetSlideNotes(PenultimateSlide, "Other slide notes");
        Assert.Equal(("Other slide notes", false), package.ReadSlideNotesForEditor(PenultimateSlide));

        var reopened = PowerPointPresentation.Open(package.Save());
        Assert.Equal("Updated notes", reopened.ReadSlide(LastSlide).Notes);
        Assert.Equal("Other slide notes", reopened.ReadSlide(PenultimateSlide).Notes);
    }

    [Fact]
    public void AddingNotesAfterDeletingSlideReusesItsPresentationRelationshipId()
    {
        const int slideCount = 3;
        using var package = new PowerPointPackage(new RawOfficeZip.Snapshot(CreateDeck(slideCount)));
        Assert.Equal(("", false), package.ReadSlideNotesForEditor(LastSlide));

        package.DeleteSlide(SlideId(1, slideCount));
        package.SetSlideNotes(LastSlide, "First notes");
        Assert.Equal(("First notes", false), package.ReadSlideNotesForEditor(LastSlide));
        Assert.Equal(("", false), package.ReadSlideNotesForEditor(PenultimateSlide));
        package.SetSlideNotes(LastSlide, "Updated notes");
        Assert.Equal(("Updated notes", false), package.ReadSlideNotesForEditor(LastSlide));

        var saved = package.Save();
        using var archive = new ZipArchive(new MemoryStream(saved), ZipArchiveMode.Read);
        var relationship = Assert.Single(ReadPart(archive, PresentationRelationships).Root!
            .Elements(Rel + "Relationship"), element => (string?)element.Attribute("Id") == "rId2");
        Assert.Equal(R.NamespaceName + "/notesMaster", (string?)relationship.Attribute("Type"));
        Assert.Null(archive.GetEntry("ppt/slides/_rels/slide1.xml.rels"));

        var slides = PowerPointPresentation.Open(saved).ListSlides();
        Assert.Equal(new[] { PenultimateSlide, LastSlide }, slides.Select(slide => slide.Id));
        Assert.Equal("Updated notes", slides[^1].Notes);
    }

    [Fact]
    public void OpeningWithTheEditorGraphMatchesTheStandardNotesRoundTrip()
    {
        const string notes = "New notes\nSecond line";
        var source = CreateDeck();
        using var input = new MemoryStream(source);
        var budget = Budget();
        var editorInput = RawOfficeZip.EditorInput.Read(input, Limits.MaxPackageBytes, "Test deck exceeded the size limit.");
        using var zip = new RawOfficeZip(editorInput, Limits, budget);
        var presentation = zip.ReadXml(Presentation, budget);
        var slides = SlideReferences();
        using var standard = new PowerPointPackage(zip, budget, Limits.MaxXmlDepth);
        using var editor = PowerPointPackage.OpenForEditorNotes(zip, budget, Limits.MaxXmlDepth, Presentation,
            new XDocument(presentation), slides);

        Assert.Equal(standard.ReadSlideNotesForEditor(LastSlide), editor.ReadSlideNotesForEditor(LastSlide));
        standard.SetSlideNotes(LastSlide, notes);
        editor.SetSlideNotes(LastSlide, notes);
        Assert.Equal((notes, false), editor.ReadSlideNotesForEditor(LastSlide));
        Assert.Null(presentation.Root!.Element(P + "notesMasterIdLst"));

        using var output = editor.SaveNotesForEditor(Limits);
        var reopened = PowerPointPresentation.Open(output.ToArray());
        Assert.Equal(PowerPointPresentation.Open(standard.Save()).ReadSlide(LastSlide).Notes,
            reopened.ReadSlide(LastSlide).Notes);
    }

    [Fact]
    public void EditorReadsAndEditsExistingNotesUsingTheProvidedGraphWithoutItsZipParts()
    {
        var source = PowerPointPresentation.Open(CreateDeck());
        source.SetSlideNotes(LastSlide, "Existing notes");
        using var bytes = new MemoryStream();
        bytes.Write(source.ToArray());
        XDocument presentation;
        using (var archive = new ZipArchive(bytes, ZipArchiveMode.Update, leaveOpen: true))
        {
            presentation = ReadPart(archive, Presentation);
            archive.GetEntry(Presentation)!.Delete();
            archive.GetEntry(PresentationRelationships)!.Delete();
            archive.GetEntry("_rels/.rels")!.Delete();
        }

        var budget = Budget();
        using var zip = new RawOfficeZip.Snapshot(bytes.ToArray()).Open(Limits, budget);
        using var package = PowerPointPackage.OpenForEditorNotes(zip, budget, Limits.MaxXmlDepth, Presentation,
            new XDocument(presentation), SlideReferences());
        Assert.Equal(("Existing notes", false), package.ReadSlideNotesForEditor(LastSlide));
        package.SetSlideNotes(LastSlide, "Revised notes");
        Assert.Equal(("Revised notes", false), package.ReadSlideNotesForEditor(LastSlide));
    }

    private static long MeasureOpenAllocations(RawOfficeZip zip)
    {
        var budget = Budget();
        var before = GC.GetAllocatedBytesForCurrentThread();
        using var package = new PowerPointPackage(zip, budget, Limits.MaxXmlDepth);
        return GC.GetAllocatedBytesForCurrentThread() - before;
    }

    private static PackageMemoryBudget Budget() => new(Limits.MaxSessionBytes);

    private static uint SlideId(int number, int count) => LastSlide + (uint)(count - number) * 2;

    private static string SlidePath(int number) => FormattableString.Invariant($"ppt/slides/slide{number}.xml");

    private static (uint Id, string Part)[] SlideReferences() => Enumerable.Range(1, SlideCount)
        .Select(number => (SlideId(number, SlideCount), SlidePath(number))).ToArray();

    private static byte[] CreateDeck(int slideCount = SlideCount, bool duplicateRelationshipId = false)
    {
        using var bytes = new MemoryStream();
        bytes.Write(OfficeDocumentTemplates.CreatePowerPointPresentation());
        using (var archive = new ZipArchive(bytes, ZipArchiveMode.Update, leaveOpen: true))
        {
            var presentation = ReadPart(archive, Presentation);
            var slideList = presentation.Root!.Element(P + "sldIdLst")!;
            slideList.Elements().Single().SetAttributeValue("id", SlideId(1, slideCount));
            var relationships = ReadPart(archive, PresentationRelationships);
            var types = ReadPart(archive, ContentTypes);
            var firstSlide = ReadPart(archive, SlidePath(1));
            var slideRelationships = ReadPart(archive, "ppt/slides/_rels/slide1.xml.rels");

            for (var number = 2; number <= slideCount; number++)
            {
                var part = SlidePath(number);
                var relationshipId = FormattableString.Invariant($"rId{number + 4}");
                slideList.Add(new XElement(P + "sldId", new XAttribute("id", SlideId(number, slideCount)),
                    new XAttribute(R + "id", relationshipId)));
                relationships.Root!.AddFirst(new XElement(Rel + "Relationship",
                    new XAttribute("Id", duplicateRelationshipId && number == slideCount ? "rId2" : relationshipId),
                    new XAttribute("Type", R.NamespaceName + "/slide"), new XAttribute("Target", part[4..])));
                types.Root!.Add(new XElement(Ct + "Override", new XAttribute("PartName", "/" + part),
                    new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.presentationml.slide+xml")));
                WritePart(archive, part, firstSlide);
                WritePart(archive, FormattableString.Invariant($"ppt/slides/_rels/slide{number}.xml.rels"), slideRelationships);
            }

            WritePart(archive, Presentation, presentation);
            WritePart(archive, PresentationRelationships, relationships);
            WritePart(archive, ContentTypes, types);
        }
        return bytes.ToArray();
    }

    private static XDocument ReadPart(ZipArchive archive, string path)
    {
        using var stream = archive.GetEntry(path)!.Open();
        return XDocument.Load(stream);
    }

    private static void WritePart(ZipArchive archive, string path, XDocument document)
    {
        archive.GetEntry(path)?.Delete();
        using var stream = archive.CreateEntry(path).Open();
        document.Save(stream);
    }
}
