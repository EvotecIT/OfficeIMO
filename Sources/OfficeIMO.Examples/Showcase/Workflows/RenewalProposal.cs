using OfficeIMO.Word;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Creates a renewal proposal with service commitments, fees and the acceptance steps.</summary>
internal static class RenewalProposal {
    internal static void Create(string folder) {
        string[][] services = [
            ["Service", "Coverage", "Monthly fee", "Review evidence"],
            ["Request desk", "Business hours", "EUR 2,400", "Response-time report"],
            ["Platform care", "Weekly review", "EUR 1,100", "Change and incident log"],
            ["Recovery exercise", "Quarterly", "EUR 600", "Observed restore record"]
        ];

        using WordDocument document = WordDocument.Create(
            Path.Combine(folder, "example.docx"), new WordCreateOptions { Theme = OfficeTheme.Modern });
        document.PageSetup.Size.PageSize = WordPageSize.A4;
        document.Properties.Title = "Managed service renewal";
        AddFooter("Managed service renewal");

        document.AddParagraph("Managed service renewal").Style = WordParagraphStyles.Title;
        document.AddParagraph("Proposal for Northwind, 1 January to 31 December 2027").Style = WordParagraphStyles.Subtitle;
        document.AddParagraph("This proposal keeps the service scope, the price and the acceptance decision together for your renewal review. The total monthly fee is EUR 4,100, excluding tax.");

        document.AddParagraph("Service commitments").Style = WordParagraphStyles.Heading1;
        AddTable(services);

        document.AddParagraph("Term and exclusions").Style = WordParagraphStyles.Heading1;
        document.AddParagraph("The agreement runs for twelve months. Project delivery, emergency cover and third-party licence costs are quoted separately.");

        document.AddParagraph("Next actions").Style = WordParagraphStyles.Heading1;
        WordList list = document.AddList(WordListStyle.Bulleted);
        list.AddItem("Service owner: confirm coverage hours and escalation contacts.");
        list.AddItem("Procurement: review the renewal and notice periods.");
        list.AddItem("Sponsor: accept the proposal or request a revised scope by 30 November.");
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
