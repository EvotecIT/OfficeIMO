using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        /// <summary>
        /// Replaced paragraphs beside pictures, tables and the end of the story: rejecting every revision gives the original
        /// back and accepting every revision gives the edited document, block by block and picture by picture.
        /// </summary>
        [Theory]
        [InlineData("picture_kept_beside_replaced_text")]
        [InlineData("replaced_paragraph_before_kept_table")]
        [InlineData("replaced_last_paragraph_followed_by_new_one")]
        [InlineData("removed_caption_picture_changed_in_kept_paragraph")]
        [InlineData("last_paragraph_replaced_before_removed_ones")]
        public void CompareRedlineRoundTripsReplacedParagraphs(string scenario) {
            string sourcePath = Path.Combine(_directoryWithFiles, $"compare_redline_roundtrip_{scenario}_source.docx");
            string targetPath = Path.Combine(_directoryWithFiles, $"compare_redline_roundtrip_{scenario}_target.docx");
            string logo = Path.Combine(_directoryWithImages, "EvotecLogo.png");
            string photo = Path.Combine(_directoryWithImages, "Kulek.jpg");
            using (WordDocument source = WordDocument.Create(sourcePath))
            using (WordDocument target = WordDocument.Create(targetPath)) {
                switch (scenario) {
                    case "picture_kept_beside_replaced_text":
                        source.AddParagraph("aaa").AddImage(logo, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                        source.AddParagraph("tail");
                        target.AddParagraph("bbb").AddImage(logo, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                        target.AddParagraph("tail");
                        break;
                    case "replaced_paragraph_before_kept_table":
                        source.AddParagraph("aaa");
                        source.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "cell";
                        source.AddParagraph("tail");
                        target.AddParagraph("bbb");
                        target.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "cell";
                        target.AddParagraph("tail");
                        break;
                    case "replaced_last_paragraph_followed_by_new_one":
                        source.AddParagraph("aaa");
                        target.AddParagraph("bbb");
                        target.AddParagraph("ccc");
                        break;
                    case "last_paragraph_replaced_before_removed_ones":
                        source.AddParagraph("Kept");
                        source.AddParagraph("Alpha beta gamma");
                        source.AddParagraph("Delta epsilon zeta");
                        source.AddParagraph("Eta theta iota");
                        target.AddParagraph("Kept");
                        target.AddParagraph("Small fonts are used in footnotes.");
                        break;
                    case "removed_caption_picture_changed_in_kept_paragraph":
                        source.AddParagraph("shared");
                        source.AddParagraph("caption").AddImage(logo, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                        target.AddParagraph("shared").AddImage(photo, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                        break;
                }
                source.Save();
                target.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, $"compare_redline_roundtrip_{scenario}_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });
            string rejectedPath = Path.Combine(_directoryWithFiles, $"compare_redline_roundtrip_{scenario}_rejected.docx");
            string acceptedPath = Path.Combine(_directoryWithFiles, $"compare_redline_roundtrip_{scenario}_accepted.docx");
            File.Copy(outputPath, rejectedPath, true);
            File.Copy(outputPath, acceptedPath, true);
            using (WordDocument rejected = WordDocument.Load(rejectedPath)) {
                rejected.RejectRevisions();
                rejected.Save();
            }
            using (WordDocument accepted = WordDocument.Load(acceptedPath)) {
                accepted.AcceptRevisions();
                accepted.Save();
            }

            Assert.Equal(BodyBlocks(sourcePath), BodyBlocks(rejectedPath));
            Assert.Equal(BodyBlocks(targetPath), BodyBlocks(acceptedPath));
        }

        // Each body paragraph as its text and picture count, and each table as "table".
        private static string[] BodyBlocks(string path) {
            using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(path, false);
            return package.MainDocumentPart!.Document.Body!.ChildElements
                .Where(element => element is Paragraph or Table)
                .Select(element => element is Table ? "table"
                    : string.Concat(element.Descendants<Text>().Select(text => text.Text)) + " +" + element.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Count())
                .ToArray();
        }
    }
}
