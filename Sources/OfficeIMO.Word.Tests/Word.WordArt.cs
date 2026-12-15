using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        private static readonly XNamespace WordArtW = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly XNamespace WordArtA = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private static readonly XNamespace WordArtW14 = "http://schemas.microsoft.com/office/word/2010/wordml";
        private static readonly XNamespace WordArtWps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";

        [Fact]
        public void WordArtWritesTextEffectsAndWarpWordReads() {
            byte[] saved;
            using (var document = WordDocument.Create()) {
                WordTextBox art = document.AddParagraph().AddWordArt("Quarterly", new WordArtOptions {
                    FillColor = OfficeColor.FromRgb(0xC0, 0x00, 0x00),
                    OutlineColor = OfficeColor.FromRgb(0, 0, 0),
                    OutlineWidth = OfficeLength.Points(1),
                    Shadow = true,
                    Warp = WordTextWarp.ArchUp,
                    FontSize = OfficeLength.Points(40),
                    FontFamily = "Arial Black"
                });
                Assert.Equal(WordTextWarp.ArchUp, art.TextWarp);
                saved = document.ToBytes();
            }

            using (var package = WordprocessingDocument.Open(new MemoryStream(saved), false)) {
                XDocument xml = XDocument.Load(package.MainDocumentPart!.GetStream());
                XElement shape = xml.Descendants(WordArtWps + "wsp").First();
                XElement shapeProperties = shape.Element(WordArtWps + "spPr")!;
                Assert.NotNull(shapeProperties.Element(WordArtA + "noFill"));
                Assert.NotNull(shapeProperties.Element(WordArtA + "ln")!.Element(WordArtA + "noFill"));
                XElement body = shape.Element(WordArtWps + "bodyPr")!;
                Assert.Equal("none", (string?)body.Attribute("wrap"));
                Assert.Equal("textArchUp", (string?)body.Element(WordArtA + "prstTxWarp")!.Attribute("prst"));

                XElement runProperties = shape.Descendants(WordArtW + "rPr")
                    .First(properties => properties.Element(WordArtW14 + "textFill") != null);
                Assert.Equal("80", (string?)runProperties.Element(WordArtW + "sz")!.Attribute(WordArtW + "val"));
                Assert.Equal("Arial Black", (string?)runProperties.Element(WordArtW + "rFonts")!.Attribute(WordArtW + "ascii"));
                Assert.Equal("C00000", (string?)runProperties.Element(WordArtW14 + "textFill")!.Descendants(WordArtW14 + "srgbClr").Single().Attribute(WordArtW14 + "val"));
                XElement outline = runProperties.Element(WordArtW14 + "textOutline")!;
                Assert.Equal("12700", (string?)outline.Attribute(WordArtW14 + "w"));
                Assert.NotNull(runProperties.Element(WordArtW14 + "shadow"));
                string[] order = runProperties.Elements().Select(element => element.Name.LocalName).ToArray();
                Assert.True(Array.IndexOf(order, "shadow") < Array.IndexOf(order, "textOutline"));
                Assert.True(Array.IndexOf(order, "textOutline") < Array.IndexOf(order, "textFill"));
            }

            using (var reloaded = WordDocument.Load(new MemoryStream(saved))) {
                WordTextBox art = Assert.Single(reloaded.TextBoxes);
                Assert.Equal(WordTextWarp.ArchUp, art.TextWarp);
                Assert.Contains("Quarterly", art.Paragraphs[0].Text);
                art.TextWarp = WordTextWarp.None;
                Assert.Equal(WordTextWarp.None, art.TextWarp);
            }
        }
    }
}
