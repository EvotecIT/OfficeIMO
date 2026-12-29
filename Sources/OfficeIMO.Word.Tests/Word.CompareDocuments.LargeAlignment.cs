using System.IO;
using System.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Theory]
        [InlineData(3, 1, "original")]
        [InlineData(1, 3, "modified")]
        public void CompareRefusesADocumentPastTheParagraphLimitAndNamesTheLimit(int sourceCells, int targetCells, string refused) {
            string outputPath = Path.Combine(_directoryWithFiles, "compare_paragraph_limit_" + refused + ".docx");
            using WordDocument source = WordDocument.Create();
            using WordDocument target = WordDocument.Create();
            // Paragraphs in table cells count too.
            source.AddTable(1, sourceCells);
            target.AddTable(1, targetCells);

            var exception = Assert.Throws<OfficeLimitExceededException>(() =>
                WordDocumentComparer.Compare(source, target, outputPath, new WordComparisonOptions { MaxParagraphs = 2 }));

            Assert.Equal(nameof(WordComparisonOptions.MaxParagraphs), exception.LimitName);
            Assert.Equal(2, exception.Limit);
            Assert.Contains("The " + refused + " document", exception.Message, StringComparison.Ordinal);
            Assert.Contains("WordComparisonOptions.MaxParagraphs", exception.Message, StringComparison.Ordinal);
            Assert.False(File.Exists(outputPath));
            Assert.NotEmpty(WordDocumentComparer.Compare(source, target, options: new WordComparisonOptions { MaxParagraphs = 100 }).Findings);
        }

        [Fact]
        public void CompareStructureAlignsRepeatedParagraphsBeyondAMillionAlignmentCells() {
            // 1,101 x 1,101 paragraphs is more than a million alignment cells, where a greedy first-match
            // pass pairs the moved paragraph with the last line and reports every repeated line as changed.
            const int repeated = 1_100;
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_large_repeated.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Moved paragraph");
                for (int index = 0; index < repeated; index++) doc.AddParagraph("Repeated line");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_large_repeated.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                for (int index = 0; index < repeated; index++) doc.AddParagraph("Repeated line");
                doc.AddParagraph("Moved paragraph");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            var paragraphChanges = result.Findings
                .Where(finding => finding.Scope == WordComparisonScope.Paragraph && finding.ChangeKind != WordComparisonChangeKind.Modified)
                .ToList();
            Assert.Equal(2, paragraphChanges.Count);
            Assert.Contains(paragraphChanges, finding => finding.ChangeKind == WordComparisonChangeKind.Deleted && finding.SourceText == "Moved paragraph");
            Assert.Contains(paragraphChanges, finding => finding.ChangeKind == WordComparisonChangeKind.Inserted && finding.TargetText == "Moved paragraph");
        }
    }
}
