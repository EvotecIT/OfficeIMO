using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;
using Xunit;
using HeaderFooterValues = DocumentFormat.OpenXml.Wordprocessing.HeaderFooterValues;
using OfficeIMO.Drawing;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_CreatingWordDocumentWithShapes() {
            string filePath = Path.Combine(_directoryWithFiles, "CreateDocumentWithShapes.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Paragraph with shape");
                var shape = paragraph.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(50), new WordShapeOptions { FillColor = Color.Red, Vml = true });
                shape.AltTextTitle = "Rectangle";
                shape.AltText = "My rectangle";
                shape.Hidden = false;
                shape.Stroked = true;
                shape.StrokeColor = Color.Blue;
                shape.StrokeWidth = OfficeIMO.OfficeLength.Points(2);
                shape.Left = OfficeIMO.OfficeLength.Points(10);
                shape.Top = OfficeIMO.OfficeLength.Points(20);
                shape.Rotation = 45;
                shape.Width = OfficeIMO.OfficeLength.Points(120);
                shape.Height = OfficeIMO.OfficeLength.Points(60);

                paragraph.AddShape(OfficePresetShapeType.Ellipse, OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(40), new WordShapeOptions { FillColor = Color.Lime, Vml = true });
                paragraph.AddPolygon("0,0 50,0 50,50 0,50", Color.White, Color.Blue);
                paragraph.AddLine(OfficeIMO.OfficeLength.Points(0), OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(60), Color.Red, OfficeIMO.OfficeLength.Points(2));

                Assert.True(document.Paragraphs.Count == 1);
                Assert.NotNull(paragraph.Shape);
                Assert.Equal("Rectangle", shape.AltTextTitle);
                Assert.Equal("My rectangle", shape.AltText);
                Assert.False(shape.Hidden!.Value);
                Assert.True(shape.Stroked!.Value);
                Assert.Equal(Color.Blue, shape.StrokeColor);
                Assert.Equal(2d, shape.StrokeWidth!.Value.ToPoints(), 1);
                Assert.Equal(120d, shape.Width.ToPoints(), 1);
                Assert.Equal(60d, shape.Height.ToPoints(), 1);
                Assert.Equal(10d, shape.Left!.Value.ToPoints(), 1);
                Assert.Equal(20d, shape.Top!.Value.ToPoints(), 1);
                Assert.Equal(45d, shape.Rotation!.Value, 1);

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreateDocumentWithShapes.docx"))) {
                Assert.True(document.Paragraphs[0].IsShape);
                var loadedShape = document.Paragraphs[0].Shape;
                Assert.NotNull(loadedShape);
                Assert.Equal("Rectangle", loadedShape!.AltTextTitle);
                Assert.Equal("My rectangle", loadedShape.AltText);
                Assert.False(loadedShape.Hidden!.Value);
                Assert.True(loadedShape.Stroked!.Value);
                Assert.Equal(Color.Blue, loadedShape.StrokeColor);
                Assert.Equal(2d, loadedShape.StrokeWidth!.Value.ToPoints(), 1);
                Assert.Equal(120d, loadedShape.Width.ToPoints(), 1);
                Assert.Equal(60d, loadedShape.Height.ToPoints(), 1);
                Assert.Equal(10d, loadedShape.Left!.Value.ToPoints(), 1);
                Assert.Equal(20d, loadedShape.Top!.Value.ToPoints(), 1);
                Assert.Equal(45d, loadedShape.Rotation!.Value, 1);
            }
        }

        [Fact]
        public void Test_AddShapeFromDocument() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentAddShape.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var shape = document.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(40), new WordShapeOptions { FillColor = Color.Lime, StrokeColor = Color.Black, StrokeWidth = OfficeIMO.OfficeLength.Points(2), Vml = true });
                Assert.True(document.Paragraphs[0].IsShape);
                Assert.Equal(Color.Lime, shape.FillColor);
                Assert.Equal(Color.Black, shape.StrokeColor);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.True(document.Paragraphs[0].IsShape);
                var loadedShape = document.Paragraphs[0].Shape;
                Assert.NotNull(loadedShape);
                Assert.Equal(Color.Lime, loadedShape!.FillColor);
                Assert.Equal(Color.Black, loadedShape.StrokeColor);
            }
        }

        [Fact]
        public void Test_AddShapeOnParagraphEnum() {
            string filePath = Path.Combine(_directoryWithFiles, "ParagraphAddShape.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph();
                var shape = paragraph.AddShape(OfficePresetShapeType.Ellipse, OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(30), new WordShapeOptions { FillColor = Color.Cyan, StrokeColor = Color.Red, StrokeWidth = OfficeIMO.OfficeLength.Points(1.5), Vml = true });
                Assert.True(paragraph.IsShape);
                Assert.Equal(Color.Cyan, shape.FillColor);
                Assert.Equal(Color.Red, shape.StrokeColor);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.True(document.Paragraphs[0].IsShape);
                var loadedShape = document.Paragraphs[0].Shape;
                Assert.NotNull(loadedShape);
                Assert.Equal(Color.Cyan, loadedShape!.FillColor);
                Assert.Equal(Color.Red, loadedShape.StrokeColor);
            }
        }

        [Fact]
        public void Test_ShapeCollectionsAndRemoval() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentShapesCollections.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var rect = document.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(50), OfficeIMO.OfficeLength.Points(20), new WordShapeOptions { Vml = true });
                var ellipse = document.AddShape(OfficePresetShapeType.Ellipse, OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(40), new WordShapeOptions { FillColor = Color.Green, StrokeColor = Color.Blue, Vml = true });
                ellipse.FillColor = Color.Yellow;

                Assert.True(document.Shapes.Count == 2);
                Assert.True(document.ParagraphsShapes.Count == 2);
                Assert.True(document.Sections[0].Shapes.Count == 2);
                Assert.True(document.Sections[0].ParagraphsShapes.Count == 2);

                rect.Remove();

                Assert.True(document.Shapes.Count == 1);
                Assert.Equal(Color.Yellow, document.Shapes[0].FillColor);

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.True(document.Shapes.Count == 1);
                Assert.Equal(Color.Yellow, document.Shapes[0].FillColor);
            }
        }

        [Fact]
        public void Test_ShapesInSectionAndHeader() {
            string filePath = Path.Combine(_directoryWithFiles, "SectionHeaderShapes.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var section = document.Sections[0];
                section.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(20), new WordShapeOptions { FillColor = Color.Red, StrokeColor = Color.Black, Vml = true });
                section.AddShape(OfficePresetShapeType.RoundRectangle, OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(15), new WordShapeOptions { FillColor = Color.Yellow, StrokeColor = Color.Black, StrokeWidth = OfficeIMO.OfficeLength.Points(1), ArcSize = 0.3, Vml = true });
                section.AddShape(OfficePresetShapeType.Ellipse, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20));

                _ = section.PageSetup.Header;
                var defaultHeader = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
                defaultHeader.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(15), new WordShapeOptions { FillColor = Color.Blue, StrokeColor = Color.Black, Vml = true });
                defaultHeader.AddShape(OfficePresetShapeType.RoundRectangle, OfficeIMO.OfficeLength.Points(25), OfficeIMO.OfficeLength.Points(15), new WordShapeOptions { FillColor = Color.Green, StrokeColor = Color.Black, StrokeWidth = OfficeIMO.OfficeLength.Points(1), ArcSize = 0.3, Vml = true });
                defaultHeader.AddShape(OfficePresetShapeType.Ellipse, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20));

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var section = document.Sections[0];
                Assert.Equal(3, document.Shapes.Count);
                Assert.Equal(3, section.Shapes.Count);
                var headerDefault = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
                Assert.True(headerDefault.Paragraphs[0].IsShape);
                Assert.True(headerDefault.Paragraphs[1].IsShape);
                Assert.True(headerDefault.Paragraphs[2].IsShape);
            }
        }

        [Fact]
        public void Test_AddRoundedRectangleShape() {
            string filePath = Path.Combine(_directoryWithFiles, "RoundedRectangleShape.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var shape = document.AddShape(OfficePresetShapeType.RoundRectangle, OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(30), new WordShapeOptions { FillColor = Color.Lime, StrokeColor = Color.Black, StrokeWidth = OfficeIMO.OfficeLength.Points(1), ArcSize = 0.3, Vml = true });
                Assert.True(document.Paragraphs[0].IsShape);
                Assert.NotNull(shape.ArcSize);
                Assert.InRange(shape.ArcSize!.Value, 0.29, 0.31);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.True(document.Paragraphs[0].IsShape);
                var loadedShape = document.Paragraphs[0].Shape;
                Assert.NotNull(loadedShape);
                Assert.InRange(loadedShape!.ArcSize!.Value, 0.29, 0.31);
            }
        }
    }
}
