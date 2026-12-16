using OfficeIMO.Pdf;

namespace OfficeIMO.Examples.Pdf {
    internal static class LoremIpsumDemo {
        public static void Example_Pdf_LoremIpsum(string folderPath, bool open = false) {
            string path1 = Path.Combine(folderPath, "Pdf.Lorem.Plain.pdf");
            string path2 = Path.Combine(folderPath, "Pdf.Lorem.Panel.pdf");
            string path3 = Path.Combine(folderPath, "Pdf.Lorem.TwoColumns.pdf");

            string lipsum = "Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. " +
                            "Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris nisi ut aliquip ex ea commodo consequat. " +
                            "Duis aute irure dolor in reprehenderit in voluptate velit esse cillum dolore eu fugiat nulla pariatur. " +
                            "Excepteur sint occaecat cupidatat non proident, sunt in culpa qui officia deserunt mollit anim id est laborum. ";
            // make it long
            string longText = string.Concat(lipsum, lipsum, lipsum, lipsum, lipsum);

            // 1) Plain paragraph
            PdfDocument.Create(pdf => pdf.Content(content => content
                .H1("Lorem Ipsum — Plain Paragraph", OfficeAlignment.Center)
                .Paragraph(p => p.AddText(longText))))
                .Save(path1);

            // 2) Inside panel
            PdfDocument.Create(pdf => pdf.Content(content => content
                .H1("Lorem Ipsum — Panel Paragraph", OfficeAlignment.Center)
                .PanelParagraph(p => p.AddText(longText), new PdfPanelStyle {
                    Background = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.96, 0.96, 0.98),
                    BorderColor = global::OfficeIMO.OfficeColor.FromRgb(210, 210, 210),
                    BorderWidth = global::OfficeIMO.OfficeLength.Points(0.5),
                    Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(6)),
                    MaxWidth = global::OfficeIMO.OfficeLength.Points(380),
                    Alignment = OfficeAlignment.Center
                })))
                .Save(path2);

            // 3) Two columns via Compose Row
            PdfDocument.Create(d => {
                d.Page(p => {
                    p.Size(OfficePageSizes.Letter);
                    p.Margin(global::OfficeIMO.OfficeLength.Points(36));
                    p.DefaultTextStyle(s => s.FontSize(global::OfficeIMO.OfficeLength.Points(11)));
                    p.Content(c => c
                        .Column(col => col.Item().H1("Lorem Ipsum — Two Columns"))
                        .Row(row => {
                            row.PercentColumn(50, col => col.Paragraph(pr => pr.AddText(longText)));
                            row.PercentColumn(50, col => col.Paragraph(pr => pr.AddText(longText)));
                        })
                    );
                });
            }).Save(path3);

            if (open) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = path1, UseShellExecute = true });
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = path2, UseShellExecute = true });
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = path3, UseShellExecute = true });
            }
        }
    }
}

