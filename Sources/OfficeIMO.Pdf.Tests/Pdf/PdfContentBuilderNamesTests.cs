using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf {
    // The content builder methods wrap the PdfDocument Add... operations, so both routes must write the same PDF.
    public class PdfContentBuilderNamesTests {
        private sealed record Region(string Name, int Score);

        [Fact]
        public void ContentBuilder_WritesTheSameDocumentAsTheModelOperations() {
            var regions = new[] { new Region("North", 12), new Region("West", 9) };
            var details = new[] {
                new KeyValuePair<string, string?>("Owner", "Operations"),
                new KeyValuePair<string, string?>("Due", "12 Nov")
            };

            PdfDocument plain = PdfDocument.Create();
            plain.AddHeading("Service review", 2);
            plain.AddParagraph("All scheduled checks passed.");
            plain.AddParagraph(p => { p.AddText("Two follow-ups "); p.AddText("remain open.").Bold(); });
            plain.AddList(new[] { "Rotate certificates", "Renew licences" });
            plain.AddNumberedList(new[] { "Collect", "Review" }, startNumber: 3);
            plain.AddTable(new[] { new[] { "Task", "Owner" }, new[] { "Backups", "Platform" } });
            plain.AddTable(regions);
            plain.AddKeyValueTable(details, includeHeader: true);

            PdfDocument composed = PdfDocument.Create(pdf => pdf.Content(c => c
                .Heading("Service review", 2)
                .Paragraph("All scheduled checks passed.")
                .Paragraph(p => { p.AddText("Two follow-ups "); p.AddText("remain open.").Bold(); })
                .List(new[] { "Rotate certificates", "Renew licences" })
                .NumberedList(new[] { "Collect", "Review" }, startNumber: 3)
                .Table(new[] { new[] { "Task", "Owner" }, new[] { "Backups", "Platform" } })
                .Table(regions)
                .KeyValueTable(details, includeHeader: true)));

            Assert.Equal(Normalize(plain), Normalize(composed));
        }

        [Fact]
        public void ContentBuilder_HeadingMatchesTheNumberedHeadingMethods() {
            PdfDocument numbered = PdfDocument.Create(pdf => pdf.Content(c => c.H1("Summary").H2("Details").H3("Notes")));
            PdfDocument leveled = PdfDocument.Create(pdf => pdf.Content(c => c.Heading("Summary", 1).Heading("Details", 2).Heading("Notes", 3)));

            Assert.Equal(Normalize(numbered), Normalize(leveled));
        }

        // Both documents are written moments apart, so the creation and modification dates and the file identifier differ.
        private static string Normalize(PdfDocument document) {
            string text = System.Text.Encoding.GetEncoding(28591).GetString(document.ToBytes());
            text = System.Text.RegularExpressions.Regex.Replace(text, @"\(D:[0-9+\-Z']+\)", "(D:)");
            text = System.Text.RegularExpressions.Regex.Replace(text, @"<[0-9A-Fa-f]{32}>", "<ID>");
            text = System.Text.RegularExpressions.Regex.Replace(text, @"<xmp:(CreateDate|ModifyDate|MetadataDate)>[^<]*<", "<xmp:$1><");
            text = System.Text.RegularExpressions.Regex.Replace(text, @"/Length \d+", "/Length");
            text = System.Text.RegularExpressions.Regex.Replace(text, @"\d{10} 00000 n", "offset");
            text = System.Text.RegularExpressions.Regex.Replace(text, @"startxref\s+\d+", "startxref");
            return text;
        }
    }
}
