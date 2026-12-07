using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class CompareDocuments {
        internal static void Example_BasicComparison(string folderPath, bool openWord) {
            Console.WriteLine("[*] Comparing documents");

            string sourcePath = Path.Combine(folderPath, "CompareSource.docx");
            string targetPath = Path.Combine(folderPath, "CompareTarget.docx");

            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Hello");
                doc.Save();
            }

            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("Hello World");
                doc.Save();
            }

            // Lists what changed and writes a copy of the target with the differences as tracked changes.
            string comparedPath = Path.Combine(folderPath, "CompareResult.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath, comparedPath);
            foreach (WordComparisonFinding finding in result.Findings) {
                Console.WriteLine($"{finding.ChangeKind} {finding.Scope} at {finding.Location}: {finding.Message}");
            }

            if (openWord) {
                using WordDocument compared = WordDocument.Load(comparedPath);
                compared.OpenInApplication();
            }
        }
    }
}

