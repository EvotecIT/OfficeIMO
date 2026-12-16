using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Tests paragraph indentation helpers.
    /// </summary>
    public partial class Word {
        /// <summary>
        /// Validates indentation values set in points.
        /// </summary>
        [Fact]
        public void Test_ParagraphIndentationPoints() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentWithIndentationPoints.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Indented paragraph");
                paragraph.IndentStart = global::OfficeIMO.OfficeLength.Points(10D);
                paragraph.IndentEnd = global::OfficeIMO.OfficeLength.Points(5D);
                paragraph.FirstLineIndent = global::OfficeIMO.OfficeLength.Points(15D);
                paragraph.HangingIndent = global::OfficeIMO.OfficeLength.Points(2D);

                Assert.Equal(10, paragraph.IndentStart?.ToPoints());
                Assert.Equal(5, paragraph.IndentEnd?.ToPoints());
                Assert.Equal(15, paragraph.FirstLineIndent?.ToPoints());
                Assert.Equal(2, paragraph.HangingIndent?.ToPoints());

                Assert.Equal(200, checked((int?)(paragraph.IndentStart?.ToTwips())));
                Assert.Equal(100, checked((int?)(paragraph.IndentEnd?.ToTwips())));
                Assert.Equal(300, checked((int?)(paragraph.FirstLineIndent?.ToTwips())));
                Assert.Equal(40, checked((int?)(paragraph.HangingIndent?.ToTwips())));

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var p = document.Paragraphs[0];
                Assert.Equal(10, p.IndentStart?.ToPoints());
                Assert.Equal(5, p.IndentEnd?.ToPoints());
                Assert.Equal(15, p.FirstLineIndent?.ToPoints());
                Assert.Equal(2, p.HangingIndent?.ToPoints());
                Assert.Equal(200, checked((int?)(p.IndentStart?.ToTwips())));
                Assert.Equal(100, checked((int?)(p.IndentEnd?.ToTwips())));
                Assert.Equal(300, checked((int?)(p.FirstLineIndent?.ToTwips())));
                Assert.Equal(40, checked((int?)(p.HangingIndent?.ToTwips())));
            }
        }
    }
}
