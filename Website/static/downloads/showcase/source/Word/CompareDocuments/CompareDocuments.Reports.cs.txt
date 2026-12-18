using System.Text;
using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class CompareDocuments {
        internal static void Example_ReportAndRedlineWorkflow(string folderPath, bool openWord) {
            Console.WriteLine("[*] Word comparison report workflow");

            string sourcePath = Path.Combine(folderPath, "ComparisonReportWorkflow.Source.docx");
            string targetPath = Path.Combine(folderPath, "ComparisonReportWorkflow.Target.docx");
            string redlinePath = Path.Combine(folderPath, "ComparisonReportWorkflow.Redline.docx");
            string inPlaceRedlinePath = Path.Combine(folderPath, "ComparisonReportWorkflow.InPlaceRedline.docx");

            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Contract comparison").Style = WordParagraphStyle.Heading1;
                document.PageSetup.Header.AddParagraph("Classification: Internal");
                document.PageSetup.Footer.AddParagraph("Contract pack: Draft");
                document.AddParagraph("Service tier: Standard");
                document.AddParagraph("The supplier must respond within 48 hours.");
                WordTable table = document.AddTable(2, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Control";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                table.Rows[1].Cells[0].Paragraphs[0].Text = "Incident response";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "Legal";
                document.AddParagraph("Disclosure footnote").AddFootnote("Source disclosure note.");
                document.AddParagraph("Retention endnote").AddEndnote("Source retention note.");
                document.AddParagraph("Approval status: ").AddText("Manual review required");
                document.AddParagraph("Client field: ").AddField(WordFieldType.DocProperty, parameters: new List<string> { "\"Client\"" });
                document.AddStructuredDocumentTag("Northwind Traders", "Client", "ClientName");
                document.AddParagraph("Review target").AddComment("Confirm this wording before approval.", "Legal Reviewer", "LR");
                document.Save();
            }

            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Contract comparison").Style = WordParagraphStyle.Heading1;
                document.PageSetup.Header.AddParagraph("Classification: Customer");
                document.PageSetup.Footer.AddParagraph("Contract pack: Approved");
                document.AddParagraph("Service tier: Premium");
                document.AddParagraph("The supplier must respond within 24 hours.");
                WordTable table = document.AddTable(3, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Control";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                table.Rows[1].Cells[0].Paragraphs[0].Text = "Incident response";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "Compliance";
                table.Rows[2].Cells[0].Paragraphs[0].Text = "Escalation review";
                table.Rows[2].Cells[1].Paragraphs[0].Text = "Support";
                WordTable auditTable = document.AddTable(1, 2);
                auditTable.Rows[0].Cells[0].Paragraphs[0].Text = "Audit pack";
                auditTable.Rows[0].Cells[1].Paragraphs[0].Text = "Quarterly";
                document.AddParagraph("Disclosure footnote").AddFootnote("Target disclosure note.");
                document.AddParagraph("Retention endnote").AddEndnote("Target retention note.");
                document.AddParagraph("Approval status: ").AddText("Manual review required").Bold();
                document.AddParagraph("Client field: ").AddField(WordFieldType.DocProperty, parameters: new List<string> { "\"Customer\"" });
                document.AddStructuredDocumentTag("Northwind Traders", "Customer", "CustomerName");
                document.AddParagraph("Review target").AddComment("Approved for the premium contract.", "Legal Reviewer", "LR");
                document.Save();
            }

            // Compare documents loaded from streams so the published reports carry no local paths.
            var readOnly = new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly };
            using FileStream sourceStream = File.OpenRead(sourcePath);
            using FileStream targetStream = File.OpenRead(targetPath);
            using WordDocument sourceDocument = WordDocument.Load(sourceStream, readOnly);
            using WordDocument targetDocument = WordDocument.Load(targetStream, readOnly);

            WordComparisonResult result = WordDocumentComparer.Compare(sourceDocument, targetDocument);
            EnsureComparisonFinding(result, WordComparisonScope.Run, "Run formatting changed.");
            EnsureComparisonFinding(result, WordComparisonScope.Field, "Field changed.");
            EnsureComparisonFinding(result, WordComparisonScope.ContentControl, "Content control changed.");
            EnsureComparisonFinding(result, WordComparisonScope.TableCell, "Table cell text changed.");
            EnsureComparisonFinding(result, WordComparisonScope.TableRow, "Table row inserted.");
            EnsureComparisonFinding(result, WordComparisonScope.Table, "Table inserted.");
            EnsureComparisonFinding(result, WordComparisonScope.Paragraph, "Paragraph text changed.");
            File.WriteAllText(Path.Combine(folderPath, "ComparisonReportWorkflow.json"), result.ToJson(), Encoding.UTF8);
            File.WriteAllText(Path.Combine(folderPath, "ComparisonReportWorkflow.md"), result.ToMarkdown(), Encoding.UTF8);
            File.WriteAllText(Path.Combine(folderPath, "ComparisonReportWorkflow.txt"), result.ToTextSummary(), Encoding.UTF8);

            WordDocumentComparer.Compare(
                sourceDocument,
                targetDocument,
                redlinePath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.Report,
                    RevisionAuthor = "OfficeIMO Examples",
                    IncludeSummary = false,
                    RevisionDate = new DateTime(2026, 6, 29, 12, 0, 0, DateTimeKind.Utc),
                    TrackReviewFindings = false,
                    TrackFormattingFindings = false
                });

            WordDocumentComparer.Compare(
                sourceDocument,
                targetDocument,
                inPlaceRedlinePath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Examples",
                    RevisionDate = new DateTime(2026, 6, 29, 12, 0, 0, DateTimeKind.Utc),
                    TrackReviewFindings = false,
                    TrackFormattingFindings = false
                });

            using var redline = WordDocument.Load(redlinePath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            using var savedInPlace = WordDocument.Load(inPlaceRedlinePath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            if (redline.Paragraphs.Count == 0 || savedInPlace.Paragraphs.Count == 0)
                throw new InvalidOperationException("The generated redline is empty.");

            if (openWord) {
                using WordDocument inPlaceRedline = WordDocument.Load(inPlaceRedlinePath);
                inPlaceRedline.Save();
                inPlaceRedline.OpenInApplication();
            }
        }

        private static void EnsureComparisonFinding(WordComparisonResult result, WordComparisonScope scope, string message) {
            foreach (WordComparisonFinding finding in result.Findings) {
                if (finding.Scope == scope && string.Equals(finding.Message, message, StringComparison.Ordinal)) {
                    return;
                }
            }

            throw new InvalidOperationException($"Comparison report example did not produce the expected {scope} finding: {message}");
        }
    }
}
