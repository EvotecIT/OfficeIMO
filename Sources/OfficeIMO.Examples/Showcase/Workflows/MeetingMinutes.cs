using OfficeIMO.Word;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Turns meeting decisions and actions into an editable record.</summary>
internal static class MeetingMinutes {
    internal static void Create(string folder) {
        string[][] actions = [
            ["Action", "Owner", "Due"],
            ["Confirm pilot participants", "Product", "18 September"],
            ["Publish the support guide", "Support", "21 September"],
            ["Exercise recovery", "Operations", "23 September"]
        ];

        using WordDocument document = WordDocument.Create(
            Path.Combine(folder, "example.docx"), new WordCreateOptions { Theme = OfficeTheme.Modern });
        document.PageSetup.Size.PageSize = WordPageSize.A4;
        document.Properties.Title = "Delivery review minutes";
        AddFooter("Delivery review minutes");

        document.AddParagraph("Delivery review minutes").Style = WordParagraphStyles.Title;
        document.AddParagraph("14 September 2026, facilitated by Jordan Lee").Style = WordParagraphStyles.Subtitle;
        document.AddParagraph("Attendees: Product, Engineering, Operations and Support. The team reviewed pilot readiness and agreed who prepares the first week.");

        document.AddParagraph("Decisions").Style = WordParagraphStyles.Heading1;
        WordList list = document.AddList(WordListStyle.Bulleted);
        list.AddItem("Start the pilot with the support team before inviting all departments.");
        list.AddItem("Keep the current escalation route during the first two weeks.");

        document.AddParagraph("Actions to follow up").Style = WordParagraphStyles.Heading1;
        AddTable(actions);

        document.AddParagraph("Next meeting").Style = WordParagraphStyles.Heading1;
        document.AddParagraph("28 September, 10:00: review pilot feedback and decide whether to expand access.");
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
