using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesTableTextFormatTests
{
    [Fact]
    public void ProjectsMixedTypographyAndRoundTripsAFormattingPatch()
    {
        using var source = Import((_, frame) => Cell(frame, 0, 0).TextBody = new A.TextBody("""
            <a:txBody xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:bodyPr/>
              <a:lstStyle>
                <a:lvl1pPr algn="ctr"><a:defRPr i="1" sz="1400"><a:latin typeface="Calibri"/></a:defRPr></a:lvl1pPr>
              </a:lstStyle>
              <a:p>
                <a:pPr marL="12700"><a:buNone/><a:defRPr u="dbl" strike="dblStrike"/></a:pPr>
                <a:r><a:rPr b="1" lang="en-US" baseline="15000" u="dbl"><a:solidFill><a:srgbClr val="152D28"/></a:solidFill><a:ea typeface="SimSun"/></a:rPr><a:t>First</a:t></a:r>
                <a:br><a:rPr lang="da-DK"/></a:br>
                <a:r><a:rPr i="0" sz="1800" u="none" strike="noStrike"><a:latin typeface="Cambria"/></a:rPr><a:t>Second</a:t></a:r>
                <a:endParaRPr lang="en-US"/>
              </a:p>
              <a:p><a:pPr algn="r"/><a:r><a:t>Third</a:t></a:r></a:p>
            </a:txBody>
            """));
        var shape = Project(source);
        var before = shape.Table!.Rows[0].Cells[0];
        Assert.Equal("First\nSecond\nThird", before.Text);
        Assert.Equal(new BrowserSlideFormat(true, true, 14, "#152d28", "center", true, "Calibri", true), before.Format);
        Assert.Equal(new BrowserSlideTableParagraph[] { new(0, 12, "center"), new(13, 5, "right") }, before.Paragraphs);
        Assert.Equal(new BrowserSlideTableTextRun[]
        {
            new(0, 5, "#152d28", true),
            new(6, 6, null, null, new(Italic: false, FontSize: 18, Underline: false, FontFamily: "Cambria", Strike: false)),
            new(13, 5, null, null, new(Italic: true, FontSize: 14, FontFamily: "Calibri"))
        }, before.TextRuns);

        var patch = JsonSerializer.Deserialize<BrowserSlideEdit>(
            $$"""
            {"kind":"tableTextFormat","slide":0,"shape":{{shape.Id}},
             "tableFormat":{"fontFamily":"Aptos","fontSize":20.5,"bold":false,"italic":true,
                            "underline":true,"strike":false,"color":"#9E4737","align":"right"}
            }
            """, JsonSerializerOptions.Web)!;
        using var saved = Edit(source, patch);
        var after = Project(saved).Table!.Rows[0].Cells[0];
        Assert.Equal(before.Text, after.Text);
        Assert.Equal(new BrowserSlideFormat(false, true, 20.5, "#9e4737", "right", true, "Aptos", false), after.Format);
        Assert.Null(after.Paragraphs);
        Assert.All(after.TextRuns!, run => Assert.Null(run.Format));
        using var same = Edit(saved, patch);
        Assert.Equal(saved.ToArray(), same.ToArray());

        saved.Position = 0;
        using var document = PresentationDocument.Open(saved, false);
        Assert.Empty(new OpenXmlValidator().Validate(document));
        var body = Cell(Frame(document), 0, 0).TextBody!;
        var first = body.Elements<A.Paragraph>().First();
        Assert.Equal(12700, first.ParagraphProperties!.LeftMargin!.Value);
        Assert.Single(first.ParagraphProperties.Elements<A.NoBullet>());
        Assert.Equal("da-DK", Assert.Single(first.Elements<A.Break>()).RunProperties!.Language!.Value);
        var run = first.Elements<A.Run>().First().RunProperties!;
        Assert.Equal(15000, run.Baseline!.Value);
        Assert.Equal("en-US", run.Language!.Value);
        Assert.Equal("SimSun", Assert.Single(run.Elements<A.EastAsianFont>()).Typeface!.Value);
        Assert.Equal("dbl", run.Underline!.InnerText);
        Assert.Equal("Calibri", Assert.Single(body.ListStyle!.Descendants<A.LatinFont>()).Typeface!.Value);
    }

    [Fact]
    public void FormatsASelectedRangeInATextOnlyIdCollisionAndPreservesTheOtherShapeAndUnselectedField()
    {
        using var source = Import((tree, frame) =>
        {
            frame.NonVisualGraphicFrameProperties!.NonVisualDrawingProperties!.Id =
                Assert.Single(tree.Elements<P.Shape>()).NonVisualShapeProperties!.NonVisualDrawingProperties!.Id!.Value;
            Cell(frame, 1, 0).TextBody = FieldBody();
        });
        var shape = Project(source);
        Assert.True(shape.Table!.TextOnly);
        Assert.True(shape.Table.CanEdit);
        var edit = new BrowserSlideEdit("tableTextFormat", 0, shape.Id, Column: 1, Rows: 2,
            TableFormat: new(FontSize: 19, Align: "center"));
        using var saved = Edit(source, edit);
        var table = Project(saved).Table!;
        Assert.All(table.Rows, row => Assert.Equal(new BrowserSlideFormat(FontSize: 19, Align: "center"), row.Cells[1].Format));
        Assert.True(table.Rows[1].Cells[0].FormatReadOnly);

        source.Position = saved.Position = 0;
        using var original = PresentationDocument.Open(source, false);
        using var updated = PresentationDocument.Open(saved, false);
        var oldSlide = Assert.Single(SlidesTestDeck.OrderedSlides(original)).Slide!;
        var newSlide = Assert.Single(SlidesTestDeck.OrderedSlides(updated)).Slide!;
        for (var row = 0; row < 2; row++)
        {
            var before = Cell(Frame(original), row, 1);
            var after = Cell(Frame(updated), row, 1);
            after.Parent!.ReplaceChild(before.CloneNode(true), after);
        }
        Assert.True(XNode.DeepEquals(XElement.Parse(oldSlide.OuterXml), XElement.Parse(newSlide.OuterXml)));
    }

    [Fact]
    public void RejectsUnsupportedTargetsAndMixedEditFields()
    {
        using var source = Import((_, frame) => Cell(frame, 1, 0).TextBody = FieldBody());
        var shape = Project(source);
        var edit = new BrowserSlideEdit("tableTextFormat", 0, shape.Id, TableFormat: new(FontSize: 19));
        var rejected = new[]
        {
            edit with { TableFormat = null },
            edit with { TableFormat = new() },
            edit with { TableFormat = new(List: "none", Bold: true) },
            edit with { TableFormat = new(FontSize: double.NaN) },
            edit with { TableFormat = new(FontFamily: "+mn-lt") },
            edit with { TableFormat = new(Color: "#ff000080") },
            edit with { TableFormat = new(Align: "middle") },
            edit with { Kind = "tableText", Text = "rejected" },
            edit with { Text = "rejected" },
            edit with { Color = "#123456" },
            edit with { X = 100 },
            edit with { Columns = 3 },
            edit with { Rows = 0 },
            edit with { Column = -1 },
            edit with { Rows = 2 },
            edit with { ExtraProperties = new() { ["address"] = JsonSerializer.SerializeToElement("A1") } }
        };
        foreach (var command in rejected)
            Assert.Throws<InvalidDataException>(() => Edit(source, command));

        using var merged = Edit(source, new("tableMerge", 0, shape.Id, Columns: 2));
        Assert.Throws<InvalidDataException>(() => Edit(merged, edit with { Column = 1 }));
        using var formatted = Edit(merged, edit with { Columns = 2 });
        Assert.Equal(19, Assert.Single(Project(formatted).Table!.Rows[0].Cells).Format!.FontSize);

        using var locked = Import((_, frame) => frame.NonVisualGraphicFrameProperties!.NonVisualGraphicFrameDrawingProperties!
            .GraphicFrameLocks = new A.GraphicFrameLocks { NoDrilldown = true });
        Assert.Throws<InvalidDataException>(() => Edit(locked, edit with { Shape = Project(locked).Id }));
    }

    private static A.TextBody FieldBody() => new(new A.BodyProperties(),
        new A.Paragraph(new A.Field(new A.Text("1")) { Id = "{413CD42E-A233-4328-AD0E-B35B6480FDAB}", Type = "slidenum" }));

    private static MemoryStream Import(Action<P.ShapeTree, P.GraphicFrame> configure)
    {
        using var template = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var inserted = Edit(template, new("tableInsert", 0, Rows: 2, Columns: 2));
        var source = new MemoryStream();
        source.Write(inserted.ToArray());
        source.Position = 0;
        using (var document = PresentationDocument.Open(source, true))
        {
            var frame = Frame(document);
            configure((P.ShapeTree)frame.Parent!, frame);
        }
        source.Position = 0;
        return source;
    }

    private static P.GraphicFrame Frame(PresentationDocument document) =>
        Assert.Single(Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.Descendants<P.GraphicFrame>());

    private static A.TableCell Cell(P.GraphicFrame frame, int row, int column) =>
        Assert.Single(frame.Descendants<A.Table>()).Elements<A.TableRow>().ElementAt(row)
            .Elements<A.TableCell>().ElementAt(column);

    private static BrowserShape Project(Stream source)
    {
        source.Position = 0;
        return Assert.Single(Assert.Single(BrowserSlides.Read(source).Slides).Shapes, shape => shape.Table is not null);
    }

    private static MemoryStream Edit(Stream source, BrowserSlideEdit edit)
    {
        source.Position = 0;
        return BrowserSlides.Author(source, edit);
    }
}
