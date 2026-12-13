using OfficeIMO.Word;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Builds a research brief whose footnotes keep the evidence behind each claim.</summary>
internal static class ResearchBrief {
    internal static void Create(string folder) {
        using WordDocument document = WordDocument.Create(
            Path.Combine(folder, "example.docx"), new WordCreateOptions { Theme = OfficeTheme.Modern });
        document.PageSetup.Size.PageSize = WordPageSize.A4;
        document.Properties.Title = "Customer research brief";
        AddFooter("Customer research brief");

        document.AddParagraph("Customer research brief").Style = WordParagraphStyles.Title;
        document.AddParagraph("Northwind request portal, September 2026").Style = WordParagraphStyles.Subtitle;
        document.AddParagraph("Where do people lose confidence after submitting a request? We watched ten customers complete the same task.");

        document.AddParagraph("What we observed").Style = WordParagraphStyles.Heading1;
        document.AddParagraph("Seven of ten participants looked for an acknowledgement before leaving the portal.")
            .AddFootNote("Moderated sessions, 1 to 4 September 2026, ten participants, task 2.");
        document.AddParagraph("Four participants reopened their request because the next step was unclear.")
            .AddFootNote("Observation log, sessions 02, 04, 07 and 09.");

        document.AddParagraph("Recommendation").Style = WordParagraphStyles.Heading1;
        document.AddParagraph("Show the request identifier, owning team and next expected update immediately after submission.");
        WordList list = document.AddList(WordListStyle.Bulleted);
        list.AddItem("Prototype a confirmation panel with a visible request identifier.");
        list.AddItem("Test whether participants can explain what happens next.");
        list.AddItem("Measure repeat contact separately from page revisits.");

        document.AddParagraph("Limits and next study").Style = WordParagraphStyles.Heading1;
        document.AddParagraph("A small moderated sample reveals usability problems; it does not establish population-wide rates. A follow-up survey in October measures how often each problem occurs.");
        document.Save();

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
