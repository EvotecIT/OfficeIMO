using OfficeIMO.Word;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Creates a concise project charter with scope, milestones, and acceptance evidence.</summary>
internal static class ProjectCharter {
    internal static void Create(string folder) {
        string[][] milestones = [
            ["Milestone", "Owner", "Due", "Acceptance evidence"],
            ["Discovery", "Product", "2 October", "Reviewed service journey"],
            ["Pilot", "Engineering", "13 November", "Ten completed pilot requests"],
            ["Launch", "Operations", "11 December", "Support and recovery walkthrough"]
        ];

        using WordDocument document = WordDocument.Create(
            Path.Combine(folder, "example.docx"), new WordCreateOptions { Theme = OfficeTheme.Modern });
        document.PageSetup.Size.PageSize = WordPageSize.A4;
        document.Properties.Title = "Project charter";
        AddFooter("Project charter");

        document.AddParagraph("Project charter").Style = WordParagraphStyles.Title;
        document.AddParagraph("Northwind customer portal, version 1.0").Style = WordParagraphStyles.Subtitle;
        document.AddParagraph("Give the delivery team one agreed reference for the outcome, scope, and acceptance decision.");

        document.AddParagraph("Outcome and boundaries").AddBookmark("Scope").Paragraph.Style = WordParagraphStyles.Heading1;
        WordList list = document.AddList(WordListStyle.Bulleted);
        list.AddItem("Provide a single place to submit and track service requests.");
        list.AddItem("Include request history and a clear escalation path.");
        list.AddItem("Keep billing and account administration outside this release.");

        document.AddParagraph("Delivery milestones").Style = WordParagraphStyles.Heading1;
        AddTable(milestones);

        document.AddParagraph("Success measure").Style = WordParagraphStyles.Heading1;
        document.AddParagraph("At least 90% of pilot requests reach the right team without manual reassignment.");

        document.AddParagraph("Sponsor and escalation").Style = WordParagraphStyles.Heading1;
        document.AddParagraph("Maya Ellis, Customer Operations, sponsors the project and resolves scope questions within two working days.");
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
