using OfficeIMO.Word;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Creates a statement of work with deliverables, acceptance evidence and change control.</summary>
internal static class StatementOfWork {
    internal static void Create(string folder) {
        string[][] deliverables = [
            ["Deliverable", "Owner", "Acceptance evidence", "Target"],
            ["Data mapping", "Analyst", "Five agreed sample records", "Week 1"],
            ["Report generator", "Engineer", "DOCX and PDF from each record", "Week 3"],
            ["Operator handover", "Delivery lead", "Owner completes an unaided run", "Week 4"]
        ];

        using WordDocument document = WordDocument.Create(
            Path.Combine(folder, "example.docx"), new WordCreateOptions { Theme = OfficeTheme.Modern });
        document.PageSetup.Size.PageSize = WordPageSize.A4;
        document.Properties.Title = "Statement of work";
        AddFooter("Statement of work");

        document.AddParagraph("Statement of work").Style = WordParagraphStyles.Title;
        document.AddParagraph("SOW-018, document automation for Northwind").Style = WordParagraphStyles.Subtitle;
        document.AddParagraph("Deliver an editable reporting workflow with a clear boundary between implementation and acceptance.");

        document.AddParagraph("Deliverables and acceptance").Style = WordParagraphStyles.Heading1;
        AddTable(deliverables);

        document.AddParagraph("Scope and change control").Style = WordParagraphStyles.Heading1;
        document.AddParagraph("The work includes one approved data source, one report layout and a repeatable export command. Hosting, new data connectors and production rollout are excluded. Both parties record the effect of a change on cost, dates and acceptance before it starts.");

        document.AddParagraph("Next actions").Style = WordParagraphStyles.Heading1;
        WordList list = document.AddList(WordListStyle.Bulleted);
        list.AddItem("Northwind: approve the sample data and layout.");
        list.AddItem("Delivery lead: record acceptance for each deliverable.");
        list.AddItem("Both parties: agree any scope change before implementation.");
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
