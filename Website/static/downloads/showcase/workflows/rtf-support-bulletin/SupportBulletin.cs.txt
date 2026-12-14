using OfficeIMO.Rtf;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Creates a compact RTF support bulletin with formatted headings and structured troubleshooting steps.</summary>
internal static class SupportBulletin {
    internal static void Create(string folder) {
        RtfDocument document = RtfDocument.Create();
        document.Properties.Title = "Support bulletin: delayed request notifications";
        document.Properties.Author = "OfficeIMO";
        int navy = document.AddColor(23, 54, 93), line = document.AddColor(191, 203, 219), white = document.AddColor(255, 255, 255);
        Heading("Delayed request notifications", 22);
        document.AddParagraph("Support bulletin SB-014, 14 September 2026");
        Heading("Recognize the symptom");
        document.AddParagraph("A request appears in the portal, but its email acknowledgement arrives later than expected. Check the request record before asking the user to submit it again.");
        Heading("Check in this order");
        foreach (string step in new[] {
            "Confirm the request identifier and submission time.",
            "Check whether the notification is queued, delivered or rejected.",
            "Record the delivery result and route unresolved cases to the messaging owner."
        }) document.AddParagraph(step).List(kind: RtfListKind.Decimal).Indentation(left: OfficeLength.Points(36), firstLine: OfficeLength.Points(-18));
        Heading("Record enough evidence");
        var table = document.AddTable(4, 2); table.Rows[0].RepeatHeader = true;
        string[,] rows = {
            { "Field", "Why it matters" },
            { "Request ID", "Finds the original service record" },
            { "Submission time", "Matches the notification event" },
            { "Delivery result", "Separates delay from rejection" }
        };
        for (int row = 0; row < 4; row++) for (int column = 0; column < 2; column++) table.Rows[row].Cells[column].AddParagraph(rows[row, column]);
        StyleTable(table);
        Heading("Close the loop");
        document.AddParagraph("Tell the user whether the request was received and when to expect the next update. Avoid including personal message content in the support record.");
        File.WriteAllText(Path.Combine(folder, "example.rtf"), document.ToRtf().Value);

        void StyleTable(RtfTable styled) {
            foreach (RtfTableCell cell in styled.Rows.SelectMany(row => row.Cells)) {
                bool header = cell == styled.Rows[0].Cells[0] || cell == styled.Rows[0].Cells[1];
                cell.BackgroundColorIndex = header ? navy : null;
                cell.PaddingTop = cell.PaddingBottom = OfficeLength.Points(3);
                cell.PaddingLeft = cell.PaddingRight = OfficeLength.Points(5.5);
                foreach (RtfTableCellBorder border in new[] { cell.TopBorder, cell.LeftBorder, cell.BottomBorder, cell.RightBorder }) {
                    border.Style = RtfTableCellBorderStyle.Single;
                    border.Width = OfficeLength.Points(0.2);
                    border.ColorIndex = line;
                }
                foreach (RtfRun run in cell.Paragraphs.SelectMany(paragraph => paragraph.Runs).Where(_ => header)) {
                    run.Bold = true;
                    run.ForegroundColorIndex = white;
                }
            }
        }

        void Heading(string text, double size = 14) {
            var paragraph = document.AddParagraph(text);
            paragraph.SpaceBefore = OfficeLength.Points(8);
            paragraph.SpaceAfter = OfficeLength.Points(5);
            foreach (var run in paragraph.Runs) {
                run.FontSize = OfficeLength.Points(size);
                run.Bold = true;
                run.ForegroundColorIndex = navy;
            }
        }
    }
}
