using OfficeIMO.Word;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Creates an editable business case with an option table, a native chart and named next actions.</summary>
internal static class BusinessCase {
    internal static void Create(string folder) {
        string[][] options = [
            ["Option", "One-off cost", "Monthly saving", "Trade-off"],
            ["Keep current queues", "EUR 0", "EUR 0", "Manual triage continues"],
            ["Improve the existing form", "EUR 4,800", "EUR 700", "Limited reporting"],
            ["Build a shared intake", "EUR 9,600", "EUR 1,200", "Needs an owning team"]
        ];

        using WordDocument document = WordDocument.Create(
            Path.Combine(folder, "example.docx"), new WordCreateOptions { Theme = OfficeTheme.Modern });
        document.PageSetup.Size.PageSize = WordPageSize.A4;
        document.Properties.Title = "Business case: service intake";
        AddFooter("Business case: service intake");

        document.AddParagraph("Business case: service intake").Style = WordParagraphStyles.Title;
        document.AddParagraph("Northwind investment review, September 2026").Style = WordParagraphStyles.Subtitle;
        document.AddParagraph("Decide whether a shared intake form is worth a six-week pilot. The baseline is 240 requests per month, and 70 of them need manual reassignment.");

        document.AddParagraph("Compare the options").Style = WordParagraphStyles.Heading1;
        AddTable(options);
        document.AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(["Month 3", "Month 6", "Month 9", "Month 12"], [
                new OfficeSeries("Improve the form", [2100, 4200, 6300, 8400]),
                new OfficeSeries("Shared intake", [3600, 7200, 10800, 14400])
            ]), new OfficeChartOptions { Title = "Cumulative saving (EUR)", Height = OfficeLength.Centimeters(6) });

        document.AddParagraph("Recommendation").Style = WordParagraphStyles.Heading1;
        document.AddParagraph("Pilot the existing-form improvement first. At the estimated saving it pays back in about seven months; at half the saving, in about fourteen.");

        document.AddParagraph("Next actions").Style = WordParagraphStyles.Heading1;
        WordList list = document.AddList(WordListStyle.Bulleted);
        list.AddItem("Finance: replace estimates with a full cost model.");
        list.AddItem("Operations: measure triage time before and during the pilot.");
        list.AddItem("Sponsor: review results before committing to a wider rollout.");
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
