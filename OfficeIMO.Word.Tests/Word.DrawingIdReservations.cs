using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;

namespace OfficeIMO.Tests {
    public class WordDrawingIdReservations {
        [Fact]
        public void NewDrawingIdsAreReservedAfterExistingIdsInFootnotes() {
            byte[] fixture;
            using (WordDocument source = WordDocument.Create()) {
                FootnotesPart footnotes = source._wordprocessingDocument.MainDocumentPart!.FootnotesPart!;
                footnotes.Footnotes!.AppendChild(new Footnote(new Paragraph(new Run(new DocumentFormat.OpenXml.Wordprocessing.Drawing(
                    new DW.Inline(new DW.DocProperties { Id = 500U, Name = "Existing drawing" }))))) { Id = 5 });
                fixture = source.ToBytes();
            }

            using WordDocument document = WordDocument.Load(new MemoryStream(fixture));
            document.AddShapeDrawing(WordShapeType.Rectangle, OfficeLength.Points(20), OfficeLength.Points(20));
            using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
            var main = package.MainDocumentPart!;
            Assert.Equal(500U, Assert.Single(main.FootnotesPart!.Footnotes.Descendants<DW.DocProperties>()).Id!.Value);
            Assert.True(Assert.Single(main.Document.Descendants<DW.DocProperties>()).Id!.Value > 500U);
        }

#if NET
        [Fact]
        [Trait("Category", "Performance")]
        public void ALargePartWithoutIdsIsReadOnceAcrossReservations() {
            using WordDocument document = WordDocument.Create();
            WordprocessingDocument package = document._wordprocessingDocument;
            WordprocessingCommentsPart comments = package.MainDocumentPart!.WordprocessingCommentsPart
                ?? package.MainDocumentPart.AddNewPart<WordprocessingCommentsPart>();
            var markup = new StringBuilder("<w:comments xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">");
            for (int index = 0; markup.Length < 16 * 1024 * 1024; index++) {
                markup.Append("<w:comment w:id=\"").Append(index).Append("\" w:author=\"A\"><w:p><w:r><w:t>Comment text without drawings</w:t></w:r></w:p></w:comment>");
            }
            markup.Append("</w:comments>");
            using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(markup.ToString()))) comments.FeedData(stream);
            markup.Clear();

            document.AddShapeDrawing(WordShapeType.Rectangle, OfficeLength.Points(20), OfficeLength.Points(20));
            long before = GC.GetAllocatedBytesForCurrentThread();
            for (int index = 0; index < 3; index++) {
                document.AddShapeDrawing(WordShapeType.Rectangle, OfficeLength.Points(20), OfficeLength.Points(20));
            }
            long allocated = GC.GetAllocatedBytesForCurrentThread() - before;

            Assert.False(comments.IsRootElementLoaded);
            Assert.True(allocated < 4 * 1024 * 1024, $"Three more reservations allocated {allocated:N0} bytes.");
        }
#endif
    }
}
