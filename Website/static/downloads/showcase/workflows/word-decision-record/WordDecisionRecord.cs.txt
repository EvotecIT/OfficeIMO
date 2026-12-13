using OfficeIMO.Word;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Records a decision with the options, the outcome and its consequences.</summary>
internal static class WordDecisionRecord {
    internal static void Create(string folder) {
        string[][] options = [
            ["Option", "Strength", "Trade-off"],
            ["Free-form documents", "Flexible for each team", "Hard to compare"],
            ["Shared document template", "Consistent review structure", "Requires an owner"],
            ["Dashboard only", "Always available", "Harder to annotate offline"]
        ];

        using WordDocument document = WordDocument.Create(
            Path.Combine(folder, "example.docx"), new WordCreateOptions { Theme = OfficeTheme.Modern });
        document.PageSetup.Size.PageSize = WordPageSize.A4;
        document.Properties.Title = "Standardize the weekly service report";
        AddFooter("Standardize the weekly service report");

        document.AddParagraph("Standardize the weekly service report").Style = WordParagraphStyles.Title;
        document.AddParagraph("Decision record DR-014, accepted 14 September 2026").Style = WordParagraphStyles.Subtitle;
        document.AddParagraph("Teams prepare separate reports today. Reviewers need consistent measures and a clear place to find the supporting data.");

        document.AddParagraph("Options considered").Style = WordParagraphStyles.Heading1;
        AddTable(options);

        document.AddParagraph("Decision").Style = WordParagraphStyles.Heading1;
        document.AddParagraph("Use a shared document template, with links to the source dashboard for detailed investigation. Operations owns the template.");

        document.AddParagraph("Consequences").Style = WordParagraphStyles.Heading1;
        WordList list = document.AddList(WordListStyle.Bulleted);
        list.AddItem("Every team reports the same five measures from October.");
        list.AddItem("Operations reviews the template once a quarter.");
        list.AddItem("Local commentary stays with the team that wrote it.");

        document.AddParagraph("Revisit when").Style = WordParagraphStyles.Heading1;
        document.AddParagraph("The review audience changes, the reporting measures change, or preparation takes more than one hour per team.");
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
