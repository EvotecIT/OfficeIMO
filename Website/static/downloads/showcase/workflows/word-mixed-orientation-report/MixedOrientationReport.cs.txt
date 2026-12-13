using OfficeIMO.Word;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Keeps the narrative portrait and places a wide decision matrix in its own landscape section.</summary>
internal static class MixedOrientationReport {
    internal static void Create(string folder) {
        string[][] evidence = [
            ["Option", "Request ownership", "Data export", "Recovery evidence", "Commercial question"],
            ["Cedar", "Named owner and queue history shown", "CSV and attachment export demonstrated", "Restore exercise supplied", "Confirm support response window"],
            ["Birch", "Queue ownership shown; individual handoff unclear", "CSV shown; attachments untested", "Procedure supplied; exercise pending", "Confirm annual uplift"],
            ["Maple", "Ownership and escalation demonstrated", "Full export due in the pilot", "Restore exercise supplied", "Confirm exit assistance"]
        ];

        using WordDocument document = WordDocument.Create(
            Path.Combine(folder, "example.docx"), new WordCreateOptions { Theme = OfficeTheme.Modern });
        document.PageSetup.Size.PageSize = WordPageSize.A4;
        document.Properties.Title = "Supplier evaluation";

        WordParagraph footer = document.PageSetup.Footer.AddParagraph("Supplier evaluation, page ");
        footer.AddField(WordFieldType.Page);
        footer.AddText(" of ");
        footer.AddField(WordFieldType.NumPages);

        document.AddParagraph("Supplier evaluation").Style = WordParagraphStyles.Title;
        document.AddParagraph("Northwind Procurement, support platform shortlist").Style = WordParagraphStyles.Subtitle;
        document.AddParagraph("Decision to make").Style = WordParagraphStyles.Heading1;
        document.AddParagraph("Choose a support platform for a 25-person operations team. The selected service must support clear ownership, exportable records and a tested recovery process.");
        document.AddParagraph("Evaluation approach").Style = WordParagraphStyles.Heading1;
        WordList approach = document.AddList(WordListStyle.Bulleted);
        approach.AddItem("Demonstrate the same request journey with every supplier.");
        approach.AddItem("Record evidence separately from claims made during the demonstration.");
        approach.AddItem("Keep unresolved questions visible before signing.");
        document.AddParagraph("Recommendation").Style = WordParagraphStyles.Heading1;
        document.AddParagraph("Take Cedar to a controlled pilot. Confirm export completeness and escalation coverage before making a final selection.");

        // The wide table gets its own landscape page; the narrative stays portrait.
        WordSection section = document.AddSection();
        section.PageSetup.Size.PageSize = WordPageSize.A4;
        section.PageSetup.Orientation = OfficePageOrientation.Landscape;
        document.AddParagraph("Evidence comparison").Style = WordParagraphStyles.Heading1;
        document.AddParagraph("What each supplier showed in the demonstration, and what is still open.");
        WordTable table = document.AddTable(evidence, new WordTableOptions { Style = WordTableStyle.ListTable6ColorfulAccent1 });
        table.WidthPercentage(100);
        foreach (WordParagraph paragraph in table.Paragraphs) {
            paragraph.LineSpacingBefore = OfficeLength.Points(4);
            paragraph.LineSpacingAfter = OfficeLength.Points(4);
        }
        document.Save();
    }
}
