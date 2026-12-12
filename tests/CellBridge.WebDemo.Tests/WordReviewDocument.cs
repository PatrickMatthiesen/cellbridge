using System.IO.Packaging;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.ExtendedProperties;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace CellBridge.WebDemo.Tests;

internal static class WordReviewDocument
{
    private const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    internal static MemoryStream Create(string bodyXml, string? settingsXml = null, bool hasSignatureOrigin = false)
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new Document(new Body($"""
                <w:body xmlns:w="{WordNamespace}">
                    {bodyXml}
                    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>
                </w:body>
                """));
            document.AddExtendedFilePropertiesPart().Properties = new Properties(new Company("Review test"));
            if (settingsXml is not null)
                main.AddNewPart<DocumentSettingsPart>().Settings = new Settings($"""
                    <w:settings xmlns:w="{WordNamespace}">{settingsXml}</w:settings>
                    """);
        }

        if (hasSignatureOrigin)
        {
            using var package = Package.Open(stream, FileMode.Open, FileAccess.ReadWrite);
            var origin = new Uri("/_xmlsignatures/origin.sigs", UriKind.Relative);
            package.CreatePart(origin, "application/vnd.openxmlformats-package.digital-signature-origin");
            package.CreateRelationship(origin, TargetMode.Internal,
                "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin");
        }

        stream.Position = 0;
        return stream;
    }

    internal static BrowserWordView ReadView(MemoryStream stream)
    {
        stream.Position = 0;
        return BrowserWord.ReadView(stream);
    }

    internal static MemoryStream Review(MemoryStream stream, BrowserReviewAction action, string author = "Browser Editor")
    {
        stream.Position = 0;
        return BrowserWord.Review(stream, action, author);
    }

    internal static string VisibleText(BrowserParagraph paragraph) =>
        string.Concat(paragraph.Runs.Select(run => run.Text));

    internal static Body ReadBody(WordprocessingDocument document) =>
        Assert.IsType<Body>(document.MainDocumentPart?.Document?.Body);

    internal static Comments ReadComments(WordprocessingDocument document) =>
        Assert.IsType<Comments>(document.MainDocumentPart?.WordprocessingCommentsPart?.Comments);
}
