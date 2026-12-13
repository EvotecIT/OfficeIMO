using OfficeIMO.Word;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Creates a short policy guide with rules in a table and a checklist.</summary>
internal static class PolicyBrief {
    internal static void Create(string folder) {
        string[][] rules = [
            ["Space", "Book ahead", "Release by"],
            ["Desk", "Same day", "10:00 if unused"],
            ["Meeting room", "Up to 4 weeks", "15 minutes before the start"],
            ["Project room", "Up to 3 months", "Weekly with the Workplace team"]
        ];

        using WordDocument document = WordDocument.Create(
            Path.Combine(folder, "example.docx"), new WordCreateOptions { Theme = OfficeTheme.Modern });
        document.PageSetup.Size.PageSize = WordPageSize.A4;
        document.Properties.Title = "Shared workspace guide";
        AddFooter("Shared workspace guide");

        document.AddParagraph("Shared workspace guide").Style = WordParagraphStyles.Title;
        document.AddParagraph("Version 1.0, next review March 2027").Style = WordParagraphStyles.Subtitle;
        document.AddParagraph("How we reserve shared desks and meeting spaces. It applies to everyone using the office, including visitors and project teams.");

        document.AddParagraph("Reserve the space").Style = WordParagraphStyles.Heading1;
        document.AddParagraph("Book the desk or room you need. Include setup time and release unused bookings so another team can use the space.");

        document.AddParagraph("Rules at a glance").Style = WordParagraphStyles.Heading1;
        AddTable(rules);

        document.AddParagraph("Leave it ready for the next person").Style = WordParagraphStyles.Heading1;
        WordList list = document.AddList(WordListStyle.Bulleted);
        list.AddItem("Remove personal items and dispose of waste.");
        list.AddItem("Return adapters and equipment to the labelled storage area.");
        list.AddItem("Report damaged equipment to the Workplace team.");

        document.AddParagraph("Exceptions").Style = WordParagraphStyles.Heading1;
        document.AddParagraph("Contact the Workplace team for accessible equipment, recurring project space, or a visitor group.");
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
