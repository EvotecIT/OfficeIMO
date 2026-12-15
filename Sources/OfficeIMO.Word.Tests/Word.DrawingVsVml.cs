using System.Globalization;
using OfficeIMO.Word;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word.OpenXml;
using Color = OfficeIMO.OfficeColor;
using V = DocumentFormat.OpenXml.Vml;
using Xunit;
using Path = System.IO.Path;
using OfficeIMO.Drawing;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void VmlImageExplicitPointDimensionsAndHeaderStreamRoundTripUnderCommaDecimalCulture() {
            CultureInfo originalCulture = CultureInfo.CurrentCulture;
            try {
                CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("pl-PL");
                string source = Path.Combine(AppContext.BaseDirectory, "Images", "EvotecLogo.png");
                byte[] expected = File.ReadAllBytes(source);
                using var document = WordDocument.Create();
                document.AddParagraph().AddImage(source, OfficeIMO.OfficeLength.Points(24.5D), OfficeIMO.OfficeLength.Points(12.25D), options: new OfficeIMO.Word.WordImageOptions { Vml = true });
                document.AddParagraph().AddImage(source, options: new OfficeIMO.Word.WordImageOptions { Vml = true });
                var header = document.Sections[0].PageSetup.Header;
                WordImage image;
                using (var input = new MemoryStream(expected, writable: false)) {
                    input.Position = 3;
                    image = header.AddParagraph().AddImage(input, OfficeLength.Points(24.5D), OfficeLength.Points(12.25D), new WordImageOptions { FileName = "stream.png", Vml = true, AltText = "Stream image" });
                    Assert.True(input.CanRead);
                    Assert.Equal(3L, input.Position);
                }
                Assert.Equal(expected, image.ToBytes());

                using var serialized = new MemoryStream(document.ToBytes());
                using var reopened = WordDocument.Load(serialized);
                V.Shape[] bodyImages = WordPartXml.Body(reopened).Descendants<V.Shape>().ToArray();
                Assert.Equal(2, bodyImages.Length);
                Assert.Contains("width:24.5pt", bodyImages[0].Style!.Value);
                Assert.Contains("height:12.25pt", bodyImages[0].Style!.Value);
                Assert.DoesNotContain("width:", bodyImages[1].Style!.Value);
                Assert.DoesNotContain("height:", bodyImages[1].Style!.Value);
                WordPartView main = WordPartXml.MainPart(reopened);
                Assert.Equal(2, main.Parts(WordPackageView.ImageRelationshipType).Count());
                WordPartView headerPart = Assert.Single(main.Parts(WordPackageView.HeaderRelationshipType));
                V.ImageData headerImage = Assert.Single(Assert.Single(WordPartXml.Headers(reopened)).Descendants<V.ImageData>());
                string headerImageId = headerImage.RelationshipId!.Value!;
                Assert.Equal(WordPackageView.ImageRelationshipType, headerPart.PartRelationshipType(headerImageId));
                WordPartView ownedPart = headerPart.GetPartById(headerImageId)!;
                Assert.Equal(ownedPart.PartName, Assert.Single(headerPart.Parts(WordPackageView.ImageRelationshipType)).PartName);
                Assert.Equal(expected, ownedPart.ReadBytes());
                WordImage persisted = reopened.Sections[0].PageSetup.Header.Paragraphs.Single(paragraph => paragraph.IsImage).Image!;
                Assert.Equal(expected, persisted.ToBytes());
                Assert.Equal("Stream image", persisted.AltText);
                Assert.Contains("width:24.5pt", persisted.ImageVmlNode.Attribute("style"));
                Assert.Contains("height:12.25pt", persisted.ImageVmlNode.Attribute("style"));
            } finally {
                CultureInfo.CurrentCulture = originalCulture;
            }
        }

        [Fact]
        public void VmlImageFileNameFallsBackToEmbeddedPartWhenTitleIsAbsent() {
            string source = Path.Combine(AppContext.BaseDirectory, "Images", "EvotecLogo.png");
            string output = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");
            try {
                using (WordDocument document = WordDocument.Create(output)) {
                    document.AddImage(source, options: new OfficeIMO.Word.WordImageOptions { Vml = true });
                    document.Save();
                }
                string expected;
                using (WordprocessingDocument native = WordprocessingDocument.Open(output, true)) {
                    V.ImageData image = native.MainDocumentPart!.Document!.Descendants<V.ImageData>().Single();
                    expected = Path.GetFileName(native.MainDocumentPart.GetPartById(image.RelationshipId!.Value!).Uri.ToString());
                    image.Title = null;
                    native.MainDocumentPart.Document.Save();
                }
                using WordDocument reopened = WordDocument.Load(output);
                Assert.Equal(expected, Assert.Single(reopened.Images).FileName);
            } finally { if (File.Exists(output)) File.Delete(output); }
        }

        [Fact]
        public void VmlImageFileNameRoundTripsThroughItsPublicProperty() {
            string source = Path.Combine(AppContext.BaseDirectory, "Images", "EvotecLogo.png");
            string output = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");
            try {
                using (WordDocument document = WordDocument.Create(output)) {
                    document.AddImage(source, options: new OfficeIMO.Word.WordImageOptions { Vml = true });
                    WordImage image = Assert.Single(document.Images);
                    Assert.Equal(Path.GetFileName(source), image.FileName);
                    image.FileName = "renamed.png";
                    Assert.Equal("renamed.png", image.FileName);
                    document.Save();
                }
                using WordDocument reopened = WordDocument.Load(output);
                Assert.Equal("renamed.png", Assert.Single(reopened.Images).FileName);
            } finally { if (File.Exists(output)) File.Delete(output); }
        }

        [Fact]
        public void Test_DrawingVsVmlCounts() {
            string img = Path.Combine(AppContext.BaseDirectory, "Images", "EvotecLogo.png");

            string drawingFile = Path.Combine(_directoryWithFiles, "DrawingCounts.docx");
            using (WordDocument doc = WordDocument.Create(drawingFile)) {
                doc.AddParagraph().AddImage(img);
                doc.AddShape(OfficePresetShapeType.Ellipse, OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(40));
                doc.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(30));
                doc.AddShape(OfficePresetShapeType.RoundRectangle, OfficeIMO.OfficeLength.Points(50), OfficeIMO.OfficeLength.Points(30));
                doc.AddTextBox("Text");
                doc.Save();
            }
            using (WordDocument doc = WordDocument.Load(drawingFile)) {
                Assert.Single(doc.Images);
                Assert.Equal(3, doc.Shapes.Count);
                Assert.Single(doc.TextBoxes);
            }

            string vmlFile = Path.Combine(_directoryWithFiles, "VmlCounts.docx");
            using (WordDocument doc = WordDocument.Create(vmlFile)) {
                doc.AddImage(img, options: new OfficeIMO.Word.WordImageOptions { Vml = true });
                doc.AddShape(OfficePresetShapeType.Ellipse, OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(40), new WordShapeOptions { FillColor = Color.Red, StrokeColor = Color.Blue, Vml = true });
                doc.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(30), new WordShapeOptions { FillColor = Color.Green, StrokeColor = Color.Black, Vml = true });
                doc.AddShape(OfficePresetShapeType.RoundRectangle, OfficeIMO.OfficeLength.Points(50), OfficeIMO.OfficeLength.Points(30), new WordShapeOptions { FillColor = Color.Yellow, StrokeColor = Color.Black, StrokeWidth = OfficeIMO.OfficeLength.Points(1), ArcSize = 0.3, Vml = true });
                doc.AddTextBox("Text", new WordTextBoxOptions { Vml = true });
                doc.Save();
            }
            using (WordDocument doc = WordDocument.Load(vmlFile)) {
                Assert.Single(doc.Images);
                Assert.Equal(3, doc.Shapes.Count);
                Assert.Single(doc.TextBoxes);
            }
        }
    }
}

