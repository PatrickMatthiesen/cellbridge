using System.Xml;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client;

internal static class OfficeMacroPackage
{
    internal const string ReadOnlyMessage = "Signed packages, XLM, ActiveX and unsupported VBA dependencies are read-only.";

    internal static bool RequiresReadOnly(OpenXmlPart main, RawOfficeZip zip, PackageMemoryBudget budget, int maxXmlDepth,
        XDocument? manifest = null)
    {
        if (OfficeDocumentFormat.ForMainContentType(main.ContentType) is not { MacroEnabled: true })
            throw new InvalidDataException("The macro-enabled package has an unexpected main part type.");
        if (zip.PartPaths.Any(OfficePackageView.IsInterleavedPiece))
            throw new InvalidDataException("Interleaved macro-enabled packages are unsupported.");

        return RequiresReadOnly(zip.PartPaths,
            path => (path == OfficePackageView.ContentTypesPath && manifest is not null
                ? manifest : zip.ReadXml(path, budget, maxXmlDepth)).CreateReader());
    }

    internal static bool RequiresReadOnly(IEnumerable<string> paths, Func<string, XmlReader> open)
    {
        var graph = MacroPackageValidation.ReadGraph(paths, open, CancellationToken.None);
        // A custom project relationship can make an otherwise editable part VBA-owned.
        // Local edits must protect those parts even when no server will validate the output.
        return graph.ReadOnly || graph.Links.Any(link => link.Type is not (
            "http://schemas.microsoft.com/office/2006/relationships/vbaProject" or
            "http://schemas.microsoft.com/office/2006/relationships/wordVbaData"));
    }
}
