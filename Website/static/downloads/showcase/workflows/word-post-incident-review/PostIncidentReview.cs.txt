using OfficeIMO.Word;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Creates a post-incident review with an evidence timeline and corrective actions.</summary>
internal static class PostIncidentReview {
    internal static void Create(string folder) {
        string[][] timeline = [
            ["Time (UTC)", "Event", "Evidence", "Effect"],
            ["09:10", "Queue change applied", "Change log CH-014", "New acknowledgements wait"],
            ["09:18", "Delay alert raised", "Queue-age monitor", "Operations investigates"],
            ["09:36", "Previous config restored", "Recovery log", "Queue drains"],
            ["09:48", "Service verified", "Delivery checks", "Normal operation resumes"]
        ];

        using WordDocument document = WordDocument.Create(
            Path.Combine(folder, "example.docx"), new WordCreateOptions { Theme = OfficeTheme.Modern });
        document.PageSetup.Size.PageSize = WordPageSize.A4;
        document.Properties.Title = "Post-incident review";
        AddFooter("Post-incident review");

        document.AddParagraph("Post-incident review").Style = WordParagraphStyles.Title;
        document.AddParagraph("Incident INC-042, request acknowledgements, 8 September 2026").Style = WordParagraphStyles.Subtitle;
        document.AddParagraph("A queue configuration change delayed request acknowledgements for 38 minutes. No request records were lost.");

        document.AddParagraph("What happened").Style = WordParagraphStyles.Heading1;
        AddTable(timeline);

        document.AddParagraph("Contributing conditions").Style = WordParagraphStyles.Heading1;
        document.AddParagraph("The change passed a basic send check, but the test did not include a backlog. The monitor detected the delay; the runbook lacked the configuration rollback step.");

        document.AddParagraph("Corrective actions").Style = WordParagraphStyles.Heading1;
        WordList list = document.AddList(WordListStyle.Bulleted);
        list.AddItem("Engineering: add a backlog case to the change check by 18 September.");
        list.AddItem("Operations: rehearse the documented rollback by 25 September.");
        list.AddItem("Service owner: verify both actions in the October review.");
        document.Save();

        void AddTable(string[][] rows) {
            WordTable table = document.AddTable(rows, new WordTableOptions { Style = WordTableStyle.ListTable6ColorfulAccent1 });
            table.WidthPercentage(100);
            foreach (WordParagraph paragraph in table.Paragraphs) {
                paragraph.LineSpacingBefore = OfficeLength.Points(4);
                paragraph.LineSpacingAfter = OfficeLength.Points(4);
            }
        }

        void AddFooter(string text) {
            WordParagraph footer = document.PageSetup.Footer.AddParagraph();
            footer.AddTabStop(OfficeLength.Centimeters(16), WordTabAlignment.Right);
            footer.AddText(text + "\tPage ");
            footer.AddField(WordFieldType.Page);
            footer.AddText(" of ");
            footer.AddField(WordFieldType.NumPages);
        }
    }
}
