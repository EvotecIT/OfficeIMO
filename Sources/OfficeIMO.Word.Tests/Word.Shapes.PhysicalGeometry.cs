using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using V = DocumentFormat.OpenXml.Vml;
using WDrawing = DocumentFormat.OpenXml.Wordprocessing.Drawing;
using OfficeIMO.Drawing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void ShapeLengths_VmlAndLineRetainSubPointGeometryAfterSave() {
        using var output = new MemoryStream();
        using (var document = WordDocument.Create()) {
            var shape = document.AddParagraph().AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Emus(2), OfficeLength.Millimeters(2), new WordShapeOptions { Vml = true });
            shape.Left = OfficeLength.Emus(-2);
            shape.Top = OfficeLength.Emus(12701);
            shape.StrokeWidth = OfficeLength.Emus(2);
            var line = document.AddParagraph().AddLine(OfficeLength.Emus(-2), OfficeLength.Zero,
                OfficeLength.Inches(1), OfficeLength.Millimeters(2), strokeWidth: OfficeLength.Emus(2));
            line.StrokeWidth = OfficeLength.Emus(3);
            document.Save(output);
        }
        output.Position = 0;
        using (var package = WordprocessingDocument.Open(output, false)) {
            var rectangle = Assert.Single(package.MainDocumentPart!.Document.Descendants<V.Rectangle>());
            Assert.Equal(2L, VmlStyleEmus(rectangle.Style!.Value!, "width"));
            Assert.Equal(-2L, VmlStyleEmus(rectangle.Style.Value!, "margin-left"));
            Assert.Equal(12701L, VmlStyleEmus(rectangle.Style.Value!, "margin-top"));
            Assert.Equal(2L, VmlEmus(rectangle.StrokeWeight!.Value!));
            var line = Assert.Single(package.MainDocumentPart.Document.Descendants<V.Line>());
            Assert.Equal(-2L, VmlEmus(line.From!.Value!.Split(',')[0]));
            Assert.Equal(914400L, VmlEmus(line.To!.Value!.Split(',')[0]));
            Assert.Equal(72000L, VmlEmus(line.To.Value!.Split(',')[1]));
            Assert.Equal(3L, VmlEmus(line.StrokeWeight!.Value!));
        }
        output.Position = 0;
        using var loaded = WordDocument.Load(output);
        var loadedShape = loaded.Paragraphs[0].Shape!;
        Assert.Equal(OfficeLength.Emus(2), loadedShape.Width);
        Assert.Equal(OfficeLength.Millimeters(2), loadedShape.Height);
        Assert.Equal(OfficeLength.Emus(-2), loadedShape.Left);
        Assert.Equal(OfficeLength.Emus(2), loadedShape.StrokeWidth);
        Assert.Equal(OfficeLength.Emus(3), loaded.Paragraphs[1].Line!.StrokeWidth);
    }

    [Theory]
    [InlineData("inline")]
    [InlineData("anchored")]
    [InlineData("simple")]
    public void ShapeLengths_DrawingMlEditsPersistWithoutChangingGraphicMetadata(string placement) {
        using var output = new MemoryStream();
        using (var document = WordDocument.Create()) {
            var paragraph = document.AddParagraph("Geometry marker");
            bool anchored = placement != "inline";
            var shape = anchored
                ? paragraph.AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Emus(9526), OfficeLength.Emus(19051), new WordShapeOptions { Left = OfficeLength.Emus(3), Top = OfficeLength.Emus(5) })
                : paragraph.AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Emus(9526), OfficeLength.Emus(19051));
            shape.FillColor = OfficeColor.Blue;
            WDrawing Drawing() => WordNodeXml.Read<WDrawing>(shape.ShapeDrawingNode);
            void EditDrawing(Action<WDrawing> edit) => WordNodeXml.Edit(document, shape.ShapeDrawingNode, edit);
            var withoutOutline = Drawing().OuterXml;
            shape.StrokeWidth = null;
            Assert.Equal(withoutOutline, Drawing().OuterXml);
            shape.StrokeWidth = OfficeLength.Emus(7);
            shape.StrokeColor = OfficeColor.Parse("1F4E79");
            EditDrawing(drawing => Assert.Single(drawing.Descendants<A.Outline>()).CapType = A.LineCapValues.Round);
            var outlineWithoutWidth = (A.Outline)Assert.Single(Drawing().Descendants<A.Outline>()).CloneNode(true);
            outlineWithoutWidth.RemoveAttribute("w", string.Empty);
            if (placement == "simple") {
                EditDrawing(drawing => {
                    drawing.Anchor!.SimplePos = true;
                    drawing.Anchor.SimplePosition!.X = 11L;
                    drawing.Anchor.SimplePosition.Y = 13L;
                });
                Assert.Equal(OfficeLength.Emus(11), shape.Left);
                Assert.Equal(OfficeLength.Emus(13), shape.Top);
                shape.Left = OfficeLength.Emus(23);
                Assert.True(Drawing().Anchor!.SimplePos!.Value);
                Assert.Equal(OfficeLength.Emus(23), shape.Left);
                Assert.Equal(OfficeLength.Emus(13), shape.Top);
            }
            EditDrawing(drawing => {
                var editedProperties = drawing.Inline?.DocProperties ?? drawing.Anchor!.GetFirstChild<DW.DocProperties>()!;
                editedProperties.Name = "Geometry shape";
                editedProperties.Description = "Shape description";
                drawing.Descendants<A.Graphic>().Single()
                    .Descendants<DocumentFormat.OpenXml.Office2010.Word.DrawingShape.TextBodyProperties>().Single().Rotation = 120000;
            });
            WDrawing drawing = Drawing();
            var properties = drawing.Inline?.DocProperties ?? drawing.Anchor!.GetFirstChild<DW.DocProperties>()!;
            var nonVisualMetadata = properties.OuterXml;
            string BodyMetadata(WDrawing current) => current.Descendants<A.Graphic>().Single()
                .Descendants<DocumentFormat.OpenXml.Office2010.Word.DrawingShape.TextBodyProperties>().Single().OuterXml;
            var bodyMetadata = BodyMetadata(drawing);
            Assert.Equal(OfficeLength.Emus(9526), shape.Width);
            Assert.Equal(OfficeLength.Emus(19051), shape.Height);
            shape.Left = null;
            Assert.Null(shape.Left);
            if (placement == "simple") Assert.Equal(OfficeLength.Emus(13), shape.Top);
            shape.Top = null;
            Assert.Null(shape.Top);
            Assert.Equal(!anchored, Drawing().Inline != null);
            var beforeInvalid = Drawing().OuterXml;
            Assert.Throws<ArgumentOutOfRangeException>(() => shape.Width = OfficeLength.Emus(-1));
            Assert.Throws<ArgumentOutOfRangeException>(() => shape.Height = OfficeLength.Zero);
            Assert.Throws<OverflowException>(() => shape.Left = OfficeLength.Emus((long)int.MaxValue + 1));
            Assert.Throws<OverflowException>(() => shape.Top = OfficeLength.Emus((long)int.MinValue - 1));
            Assert.Throws<OverflowException>(() => shape.StrokeWidth = OfficeLength.Emus((long)int.MaxValue + 1));
            Assert.Equal(beforeInvalid, Drawing().OuterXml);
            shape.Width = OfficeLength.Inches(1);
            shape.Height = OfficeLength.Inches(0.25);
            drawing = Drawing();
            Assert.Equal(!anchored, drawing.Inline != null);
            var initialFrame = drawing.Inline?.Extent ?? drawing.Anchor!.Extent;
            Assert.Equal(914400L, initialFrame!.Cx!.Value);
            Assert.Equal(228600L, initialFrame.Cy!.Value);
            var initialTransform = drawing.Descendants<A.Graphic>().Single().Descendants<A.Transform2D>().Single();
            Assert.Equal(914400L, initialTransform.Extents!.Cx!.Value);
            Assert.Equal(228600L, initialTransform.Extents.Cy!.Value);
            var metadata = drawing.Descendants<A.Graphic>().Single().OuterXml;
            shape.Left = OfficeLength.Pixels(32);
            shape.Top = OfficeLength.Points(12);
            drawing = Drawing();
            Assert.Equal(metadata, drawing.Descendants<A.Graphic>().Single().OuterXml);
            Assert.Equal(bodyMetadata, BodyMetadata(drawing));
            Assert.Equal(nonVisualMetadata, drawing.Anchor!.GetFirstChild<DW.DocProperties>()!.OuterXml);
            Assert.Single(drawing.Descendants<A.Graphic>());
            Assert.Null(drawing.Inline);
            // Resize after conversion so a stale copy of the graphic cannot pass.
            shape.Width = OfficeLength.Inches(2);
            shape.Height = OfficeLength.Inches(0.5);
            shape.StrokeWidth = null;
            Assert.Null(shape.StrokeWidth);
            drawing = Drawing();
            Assert.Equal(outlineWithoutWidth.OuterXml, Assert.Single(drawing.Descendants<A.Outline>()).OuterXml);
            Assert.Equal(OfficeColor.Parse("1F4E79"), shape.StrokeColor);
            Assert.Equal(OfficeLength.Inches(2), shape.Width);
            Assert.Equal(OfficeLength.Inches(0.5), shape.Height);
            Assert.Equal(OfficeLength.Pixels(32), shape.Left);
            Assert.Equal(OfficeLength.Points(12), shape.Top);
            Assert.Equal(bodyMetadata, BodyMetadata(drawing));
            Assert.Equal(nonVisualMetadata, drawing.Anchor!.GetFirstChild<DW.DocProperties>()!.OuterXml);
            document.Save(output);
        }
        output.Position = 0;
        using (var package = WordprocessingDocument.Open(output, false)) {
            var anchor = Assert.Single(package.MainDocumentPart!.Document.Descendants<DW.Anchor>());
            Assert.Equal(1828800L, anchor.Extent!.Cx!.Value);
            Assert.Equal(457200L, anchor.Extent.Cy!.Value);
            var transform = Assert.Single(anchor.Descendants<A.Transform2D>());
            Assert.Equal(1828800L, transform.Extents!.Cx!.Value);
            Assert.Equal(457200L, transform.Extents.Cy!.Value);
            Assert.Equal(0L, transform.Offset!.X!.Value);
            Assert.Equal(0L, transform.Offset.Y!.Value);
            Assert.Equal("304800", anchor.HorizontalPosition!.PositionOffset!.Text);
            Assert.Equal("152400", anchor.VerticalPosition!.PositionOffset!.Text);
            var outline = Assert.Single(anchor.Descendants<A.Outline>());
            Assert.Null(outline.Width);
            Assert.Equal(A.LineCapValues.Round, outline.CapType!.Value);
            Assert.Equal("1F4E79", Assert.Single(outline.Descendants<A.RgbColorModelHex>()).Val!.Value);
            Assert.Equal(120000, Assert.Single(anchor.Descendants<DocumentFormat.OpenXml.Office2010.Word.DrawingShape.TextBodyProperties>()).Rotation!.Value);
            Assert.Equal("Geometry shape", anchor.GetFirstChild<DW.DocProperties>()!.Name!.Value);
            Assert.Equal("Shape description", anchor.GetFirstChild<DW.DocProperties>()!.Description!.Value);
        }
        output.Position = 0;
        using var loaded = WordDocument.Load(output);
        var saved = Assert.Single(loaded.Shapes);
        Assert.Equal(OfficeLength.Inches(2), saved.Width);
        Assert.Equal(OfficeLength.Inches(0.5), saved.Height);
        Assert.Equal(OfficeLength.Pixels(32), saved.Left);
        Assert.Equal(OfficeLength.Points(12), saved.Top);
        Assert.Equal(OfficeColor.Blue, saved.FillColor);
        Assert.Null(saved.StrokeWidth);
        Assert.Equal(OfficeColor.Parse("1F4E79"), saved.StrokeColor);
        Assert.Equal("Geometry marker", loaded.Paragraphs[0].Text);
        saved.Left = OfficeLength.Emus(-2);
        saved.Top = null;
        Assert.Equal(OfficeLength.Emus(-2), saved.Left);
        Assert.Null(saved.Top);
        using var cleared = new MemoryStream();
        loaded.Save(cleared);
        cleared.Position = 0;
        using (var package = WordprocessingDocument.Open(cleared, false)) {
            var anchor = Assert.Single(package.MainDocumentPart!.Document.Descendants<DW.Anchor>());
            Assert.Equal("-2", anchor.HorizontalPosition!.PositionOffset!.Text);
            Assert.Null(anchor.VerticalPosition!.PositionOffset);
            Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2010).Validate(anchor));
        }
        cleared.Position = 0;
        using var reopened = WordDocument.Load(cleared);
        Assert.Equal(OfficeLength.Emus(-2), Assert.Single(reopened.Shapes).Left);
        Assert.Null(Assert.Single(reopened.Shapes).Top);
        Assert.Equal(OfficeLength.Inches(2), Assert.Single(reopened.Shapes).Width);
        Assert.Null(Assert.Single(reopened.Shapes).StrokeWidth);
        Assert.Equal(OfficeColor.Parse("1F4E79"), Assert.Single(reopened.Shapes).StrokeColor);
    }

    [Fact]
    public void ShapeLengths_NullVmlGeometryRemovesOnlyTheExplicitAttributes() {
        using var document = WordDocument.Create();
        var shape = document.AddParagraph().AddShape(OfficePresetShapeType.RoundRectangle, OfficeLength.Centimeters(1), OfficeLength.Points(12), new WordShapeOptions { StrokeColor = OfficeColor.Black, StrokeWidth = OfficeLength.Points(1), Vml = true });
        Assert.Equal(OfficeColor.White, shape.FillColor);
        Assert.Equal(OfficeColor.Black, shape.StrokeColor);
        Assert.Equal(OfficeLength.Points(1), shape.StrokeWidth);
        shape.Left = OfficeLength.Emus(-2);
        shape.Top = OfficeLength.Emus(3);
        shape.Left = null;
        shape.Top = null;
        shape.StrokeWidth = null;
        using var output = new MemoryStream();
        document.Save(output);
        output.Position = 0;
        using var loaded = WordDocument.Load(output);
        var saved = loaded.Paragraphs[0].Shape!;
        Assert.Null(saved.Left);
        Assert.Null(saved.Top);
        Assert.Null(saved.StrokeWidth);
        Assert.Equal(OfficeLength.Centimeters(1), saved.Width);
        Assert.Equal(OfficeLength.Points(12), saved.Height);
        Assert.Equal(0.25, saved.ArcSize);
    }

    [Fact]
    public void ShapeLengths_VmlFactoryResultsMutateAndRemoveOnlyTheirCreatedSibling() {
        using var output = new MemoryStream();
        using (var document = WordDocument.Create()) {
            var paragraph = document.AddParagraph();
            var rectangle = paragraph.AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(10), OfficeLength.Points(11), new WordShapeOptions { Vml = true });
            var firstEllipse = paragraph.AddShape(OfficePresetShapeType.Ellipse, OfficeLength.Points(20), OfficeLength.Points(21), new WordShapeOptions { Vml = true });
            var ellipse = paragraph.AddShape(OfficePresetShapeType.Ellipse, OfficeLength.Points(30), OfficeLength.Points(31), new WordShapeOptions { StrokeColor = OfficeColor.Red, StrokeWidth = OfficeLength.Points(3), Vml = true });
            var rounded = paragraph.AddShape(OfficePresetShapeType.RoundRectangle, OfficeLength.Points(40), OfficeLength.Points(41), new WordShapeOptions { Vml = true });
            var line = paragraph.AddLine(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(50), OfficeLength.Points(51));
            var polygon = paragraph.AddPolygon("0,0 20,0 10,20");
            Assert.Equal(6, document.Shapes.Count);
            Assert.Equal(OfficeLength.Points(30), ellipse.Width);
            Assert.Equal(OfficeLength.Points(40), rounded.Width);
            ellipse.Width = OfficeLength.Points(32);
            line.StrokeWidth = OfficeLength.Points(5);
            polygon.FillColor = OfficeColor.Blue;
            Assert.Equal(OfficeLength.Points(10), rectangle.Width);
            Assert.Equal(OfficeColor.White, rectangle.FillColor);
            Assert.Null(rectangle.StrokeWidth);
            Assert.Equal(OfficeLength.Points(20), firstEllipse.Width);
            Assert.Null(firstEllipse.StrokeWidth);
            Assert.Equal(OfficeColor.White, rounded.FillColor);
            ellipse.Remove();
            rounded.Remove();
            line.Remove();
            polygon.Remove();
            document.Save(output);
        }
        output.Position = 0;
        using (var package = WordprocessingDocument.Open(output, false)) {
            var xml = package.MainDocumentPart!.Document;
            Assert.Equal(127000L, VmlStyleEmus(Assert.Single(xml.Descendants<V.Rectangle>()).Style!.Value!, "width"));
            Assert.Equal(254000L, VmlStyleEmus(Assert.Single(xml.Descendants<V.Oval>()).Style!.Value!, "width"));
            Assert.Empty(xml.Descendants<V.RoundRectangle>());
            Assert.Empty(xml.Descendants<V.Line>());
            Assert.Empty(xml.Descendants<V.PolyLine>());
        }
        output.Position = 0;
        using var loaded = WordDocument.Load(output);
        Assert.Equal(new[] { OfficeLength.Points(10), OfficeLength.Points(20) }, loaded.Shapes.Select(shape => shape.Width));
    }

    private static long VmlStyleEmus(string style, string name) =>
        VmlEmus(style.Split(';').Single(value => value.StartsWith(name + ":", StringComparison.Ordinal)).Substring(name.Length + 1));

    private static long VmlEmus(string text) =>
        checked((long)decimal.Round(decimal.Parse(text.Substring(0, text.Length - 2), CultureInfo.InvariantCulture) * 12700M));
}
