using OfficeIMO.Word;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Builds a staged onboarding checklist with one table per stage.</summary>
internal static class OnboardingChecklist {
    internal static void Create(string folder) {
        string[][] before = [
            ["Task", "Owner", "Status"],
            ["Equipment and access", "IT", "Ready"],
            ["Welcome schedule", "Manager", "Ready"],
            ["Buddy introduction", "Team buddy", "Planned"]
        ];
        string[][] dayOne = [
            ["Task", "Owner", "Status"],
            ["Workspace and safety tour", "Facilities", "Planned"],
            ["Role and expectations", "Manager", "Planned"],
            ["First service walkthrough", "Team buddy", "Planned"]
        ];
        string[][] weekOne = [
            ["Task", "Owner", "Status"],
            ["Complete a supported task", "Employee", "Planned"],
            ["Review questions and blockers", "Manager", "Planned"]
        ];

        using WordDocument document = WordDocument.Create(
            Path.Combine(folder, "example.docx"), new WordCreateOptions { Theme = OfficeTheme.Modern });
        document.PageSetup.Size.PageSize = WordPageSize.A4;
        document.Properties.Title = "A good first week";
        AddFooter("A good first week");

        document.AddParagraph("A good first week").Style = WordParagraphStyles.Title;
        document.AddParagraph("Onboarding plan for Customer Operations").Style = WordParagraphStyles.Subtitle;
        document.AddParagraph("Welcome to the team, Leon. Morgan Chen is your buddy for the first month. This plan shows who prepares each step and where it stands.");

        document.AddParagraph("Before arrival").Style = WordParagraphStyles.Heading1;
        AddTable(before);

        document.AddParagraph("Day one").Style = WordParagraphStyles.Heading1;
        AddTable(dayOne);

        document.AddParagraph("By the end of week one").Style = WordParagraphStyles.Heading1;
        AddTable(weekOne);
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
