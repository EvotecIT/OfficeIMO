using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using OfficeIMO.Drawing;

namespace OfficeIMO.Tests {
    public class WordDrawingIdReservations {
        [Fact]
        public void NewDrawingIdsAreReservedAfterExistingIdsInFootnotes() {
            byte[] fixture;
            using (WordDocument source = WordDocument.Create()) {
                WordPartXml.EditFootnotes(source, footnotes => footnotes.AppendChild(new Footnote(new Paragraph(new Run(new DocumentFormat.OpenXml.Wordprocessing.Drawing(
                    new DW.Inline(new DW.DocProperties { Id = 500U, Name = "Existing drawing" }))))) { Id = 5 }));
                fixture = source.ToBytes();
            }

            using WordDocument document = WordDocument.Load(new MemoryStream(fixture));
            document.AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(20), OfficeLength.Points(20));
            using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
            var main = package.MainDocumentPart!;
            Assert.Equal(500U, Assert.Single(main.FootnotesPart!.Footnotes.Descendants<DW.DocProperties>()).Id!.Value);
            Assert.True(Assert.Single(main.Document.Descendants<DW.DocProperties>()).Id!.Value > 500U);
        }
    }
}
