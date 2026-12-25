using System.Xml.Linq;

namespace CellBridge.Client.Word;

internal static partial class WordEditingPackage
{
    // Reuse keeps the original main XML tree alive until the candidate has been projected.
    private const int MaxReusableParagraphXmlBytes = 512 * 1024;

    internal static (MemoryStream Package, Func<Action<string?>?, WordEditingView>? Read) PrepareParagraphSave(
        Stream input, WordParagraphProjection[] paragraphs)
    {
        ParagraphReuse? reuse = null;
        var package = WithProjectionDocument(input, document => document.Apply(paragraphs, value => reuse = value), LayoutMode.Paragraph);
        if (reuse is null)
            return (package, null);
        return (package, appendStructure => ReadView(package, appendStructure, reuse));
    }

    private sealed class ParagraphReuse(string partPath, (XElement Block, WordParagraphProjection Projection)?[] entries)
    {
        internal bool Matches(string path, int count) => partPath == path && entries.Length == count;

        internal WordParagraphProjection? At(int index, XElement block)
        {
            // Direct runs in an isolated paragraph depend on the block and the unchanged styles and numbering.
            // Use the parsed, serialized candidate to check the block in case writing normalized its XML.
            return entries[index] is { } entry && XNode.DeepEquals(entry.Block, block) ? entry.Projection : null;
        }
    }
}
