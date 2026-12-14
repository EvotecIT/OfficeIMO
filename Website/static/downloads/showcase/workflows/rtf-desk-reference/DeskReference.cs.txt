using OfficeIMO.Rtf;

namespace OfficeIMO.Examples.Showcase.Workflows {
    /// <summary>Creates an editable RTF desk reference for clear, privacy-conscious service handovers.</summary>
    internal static class DeskReference {
        internal static void Create(string folder) {
            var document = RtfDocument.Create();
            document.Properties.Title = "Service desk handover reference";
            document.Properties.Author = "OfficeIMO";
            int navy = document.AddColor(23, 54, 93), line = document.AddColor(191, 203, 219), white = document.AddColor(255, 255, 255);
            Heading("Service desk handover", 24);
            document.AddParagraph("Quick reference for the service desk");
            Heading("Before you hand over");
            document.AddParagraph("Confirm the request identifier, the current owner and the next action. A handover is complete when the receiving team acknowledges it.");
            Heading("Include these four fields");
            string[][] values = {
                new[] { "Field", "Useful example" },
                new[] { "Request", "SR-2048 / access question" },
                new[] { "State", "Waiting for the owning team" },
                new[] { "Next action", "Confirm the supported access path" },
                new[] { "Next update", "Thursday, 15:00 local time" }
            };
            var table = document.AddTable(values.Length, 2);
            table.Rows[0].RepeatHeader = true;
            for (int row = 0; row < values.Length; row++)
                for (int column = 0; column < 2; column++) table.Rows[row].Cells[column].AddParagraph(values[row][column]);
            StyleTable(table);
            Heading("Avoid");
            foreach (string item in new[] { "Copying credentials or private message content", "Assigning an action without an owner", "Closing the record before the handover is acknowledged" })
                document.AddParagraph(item).List(kind: RtfListKind.Bullet).Indentation(left: OfficeLength.Points(27), firstLine: OfficeLength.Points(-12));
            Heading("Use a clear final message");
            document.AddParagraph("Your request is with the access team. They will confirm the next step by Thursday at 15:00. Use the original request identifier if you need to follow up.");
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
                var paragraph = document.AddParagraph(text); paragraph.SpaceBefore = OfficeLength.Points(11); paragraph.SpaceAfter = OfficeLength.Points(7);
                foreach (var run in paragraph.Runs) { run.FontSize = OfficeLength.Points(size); run.Bold = true; run.ForegroundColorIndex = navy; }
            }
        }
    }
}
