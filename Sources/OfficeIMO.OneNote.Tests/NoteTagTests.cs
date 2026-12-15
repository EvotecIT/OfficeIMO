using OfficeIMO.OneNote.Html;
using OfficeIMO.OneNote.Markdown;
using OfficeIMO.OneNote.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.OneNote.Tests;

public sealed class NoteTagTests {
    private static readonly OneNoteTagKind[] FixtureKinds = {
        OneNoteTagKind.ToDo, OneNoteTagKind.ToDo, OneNoteTagKind.Important, OneNoteTagKind.Question,
        OneNoteTagKind.Highlight, OneNoteTagKind.RememberForLater, OneNoteTagKind.Definition, OneNoteTagKind.Contact,
        OneNoteTagKind.Address, OneNoteTagKind.PhoneNumber, OneNoteTagKind.WebSiteToVisit, OneNoteTagKind.Idea,
        OneNoteTagKind.Password, OneNoteTagKind.Critical, OneNoteTagKind.ProjectA, OneNoteTagKind.MovieToSee,
        OneNoteTagKind.SourceForArticle, OneNoteTagKind.BookToRead, OneNoteTagKind.SendInEmail
    };

    [Fact]
    public void ReadsBuiltInTagsAndToDoStateOnEachParagraphIncludingTableCells() {
        OneNotePage page = Assert.Single(LoadFixture().Pages);
        OneNoteOutline outline = Assert.Single(page.Outlines);
        OneNoteParagraph[] tagged = outline.Children.OfType<OneNoteParagraph>().Where(paragraph => paragraph.Tags.Count > 0).ToArray();
        OneNoteTableCell cell = outline.Children.OfType<OneNoteOutline>().SelectMany(item => item.Children).OfType<OneNoteTable>().Single().Rows[1].Cells[1];
        OneNoteParagraph[] cellParagraphs = cell.Content.OfType<OneNoteParagraph>().ToArray();

        foreach (OneNoteParagraph[] paragraphs in new[] { tagged, cellParagraphs }) {
            Assert.Equal(FixtureKinds, paragraphs.Select(paragraph => Assert.Single(paragraph.Tags).Kind));
            OneNoteTag todo = paragraphs[0].Tags[0];
            OneNoteTag done = paragraphs[1].Tags[0];
            Assert.Equal(("Todo", "To Do", true, false, "☐"), (Text(paragraphs[0]), todo.Name, todo.IsCheckable, todo.IsCompleted, todo.Symbol));
            Assert.Equal(("Done", true, "☑"), (Text(paragraphs[1]), done.IsCompleted, done.Symbol));
            OneNoteTag important = paragraphs[2].Tags[0];
            Assert.Equal(("Important", false, "⭐"), (important.Name, important.IsCompleted, important.Symbol));
            OneNoteTag remember = paragraphs[5].Tags[0];
            Assert.Equal(((OfficeColor?)OfficeColor.FromRgb(0xFF, 0xFF, 0x00), (OfficeColor?)OfficeColor.FromRgb(0x00, 0x00, 0x00), (string?)null), (remember.HighlightColor, remember.TextColor, remember.Symbol));
            Assert.Equal(OfficeColor.FromRgb(0x00, 0xFF, 0x00), paragraphs[6].Tags[0].HighlightColor);
            Assert.Equal("Phone number", paragraphs[9].Tags[0].Name);
        }
    }

    [Fact]
    public void HtmlCarriesCheckboxesTagAttributesSymbolsAndHighlights() {
        string html = LoadFixture().ToHtml(new OneNoteHtmlExportOptions { HtmlOptions = { DocumentOutput = { Shell = OfficeHtmlShell.Fragment } } });

        Assert.Equal(2, Count(html, "<span class=\"officeimo-onenote-tag\" data-onenote-tag=\"to-do\" data-onenote-tag-name=\"To Do\" data-onenote-tag-checked=\"false\""));
        Assert.Equal(2, Count(html, "<input type=\"checkbox\" disabled aria-label=\"To Do\"></span> Todo"));
        Assert.Equal(2, Count(html, "<input type=\"checkbox\" disabled checked aria-label=\"To Do\"></span> Done"));
        Assert.Equal(2, Count(html, "data-onenote-tag=\"important\" data-onenote-tag-name=\"Important\" data-onenote-tag-shape=\"13\" title=\"Important\" role=\"img\" aria-label=\"Important\">⭐</span> Important"));
        Assert.Equal(2, Count(html, "<mark class=\"officeimo-onenote-tag-highlight\" style=\"background-color:#FFFF00;color:#000000;\">Remember for later</mark>"));
        Assert.Contains("</p><p><span class=\"officeimo-onenote-tag\" data-onenote-tag=\"to-do\" data-onenote-tag-name=\"To Do\" data-onenote-tag-checked=\"true\"", html);
    }

    [Fact]
    public void MarkdownUsesTaskListsAndReadableMarkersAndKeepsCellLinesApart() {
        OneNoteSection section = LoadFixture();
        string markdown = section.ToMarkdown().ToMarkdown();
        string text = OneNoteMarkdownProjection.ToText(Assert.Single(section.Pages));

        Assert.Contains("- [ ] Todo\n- [x] Done\n", markdown.Replace("\r\n", "\n"));
        Assert.Contains("⭐ Important", markdown);
        Assert.Contains("<mark>Remember for later</mark>", markdown);
        string row = Assert.Single(markdown.Split('\n'), line => line.Contains("☐ Todo"));
        Assert.Matches("☐ Todo *<br>☑ Done *<br>⭐ Important *<br>", row);
        Assert.Contains("[ ] Todo", text);
        Assert.Contains("[x] Done", text);
        Assert.Contains("[Remember for later] Remember for later", text);
    }

    [Fact]
    public void SemanticPdfWritesTagsAsTextWhenNoFontCoversTheirSymbol() {
        var options = new OneNotePdfExportOptions();
        options.MarkdownOptions.PdfOptions.TextFallbacks = PdfTextFallbackFeatures.None;

        string text = PdfSectionText(options);

        Assert.Contains("[Important] Important", text);
        Assert.DoesNotContain("⭐", text);
    }

    [Fact]
    public void SemanticPdfKeepsTagSymbolsAFontCovers() {
        var options = new OneNotePdfExportOptions();
        options.MarkdownOptions.PdfOptions.TextFallbacks = PdfTextFallbackFeatures.None;
        options.MarkdownOptions.PdfOptions = new PdfCreateOptions().RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(new[] {
            new PdfEmbeddedFontFallbackCandidate("Noto Emoji", File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Typography", "NotoEmoji-VariableFont_wght.ttf")))
        }));

        string text = PdfSectionText(options);

        Assert.Contains("⭐ Important", text);
        Assert.DoesNotContain("[Important]", text);
    }

    private static string PdfSectionText(OneNotePdfExportOptions options) {
        PdfDocumentConversionResult result = LoadFixture().ConvertToPdfWithEvidence(options, default);
        return PdfDocument.Load(new MemoryStream(result.ToBytes())).ExtractText();
    }

    [Fact]
    public void WrittenTagsReadBackWithKindStateNameAndSymbol() {
        var section = new OneNoteSection { Name = "Tags" };
        var page = new OneNotePage { Title = "Tasks" };
        var outline = new OneNoteOutline();
        outline.Children.Add(Paragraph("Ship it", new OneNoteTag { ActionItemType = 0, Shape = 3, Label = "To Do", IsCheckable = true, IsCompleted = true }));
        outline.Children.Add(Paragraph("Follow up", new OneNoteTag { ActionItemType = 40, Shape = 21, Label = "Follow up" }));
        var table = new OneNoteTable();
        var cell = new OneNoteTableCell();
        cell.Content.Add(Paragraph("First", new OneNoteTag { ActionItemType = 0, Shape = 3, Label = "To Do", IsCheckable = true }));
        cell.Content.Add(Paragraph("Second"));
        var row = new OneNoteTableRow();
        row.Cells.Add(cell);
        table.Rows.Add(row);
        outline.Children.Add(table);
        page.Outlines.Add(outline);
        section.Pages.Add(page);

        OneNoteSection roundTrip = OneNoteSection.Load(new MemoryStream(section.ToBytes()));

        IList<OneNoteElement> children = Assert.Single(Assert.Single(roundTrip.Pages).Outlines).Children;
        OneNoteTag todo = Assert.Single(children[0].Tags);
        Assert.Equal((OneNoteTagKind.ToDo, true, "☑"), (todo.Kind, todo.IsCompleted, todo.Symbol));
        OneNoteTag custom = Assert.Single(children[1].Tags);
        Assert.Equal((OneNoteTagKind.Custom, "Follow up", 21U, false, "\U0001F4A1"), (custom.Kind, custom.Name, custom.Shape, custom.IsCompleted, custom.Symbol));
        OneNoteTableCell readCell = ((OneNoteTable)children[2]).Rows[0].Cells[0];
        Assert.Equal(new[] { "First", "Second" }, readCell.Content.OfType<OneNoteParagraph>().Select(Text));
        Assert.False(Assert.Single(readCell.Content[0].Tags).IsCompleted);

        string html = roundTrip.ToHtml(new OneNoteHtmlExportOptions { HtmlOptions = { DocumentOutput = { Shell = OfficeHtmlShell.Fragment } } });
        Assert.Contains("data-onenote-tag=\"custom\" data-onenote-tag-name=\"Follow up\" data-onenote-tag-shape=\"21\"", html);
        Assert.Contains("<td><p><span class=\"officeimo-onenote-tag\" data-onenote-tag=\"to-do\"", html);
        Assert.Contains("</span> First</p><p>Second</p></td>", html);
        Assert.Contains("| ☐ First<br>Second |", roundTrip.ToMarkdown().ToMarkdown().Replace("  <br>", "<br>"));
    }

    [Fact]
    public void MarkdownReportsCustomTagLabelsThatTheSymbolReplaces() {
        var section = new OneNoteSection { Name = "Tags" };
        var page = new OneNotePage { Title = "Tasks" };
        var outline = new OneNoteOutline();
        outline.Children.Add(Paragraph("Call back", new OneNoteTag { ActionItemType = 40, Shape = 13, Label = "Urgent customer escalation" }));
        page.Outlines.Add(outline);
        section.Pages.Add(page);

        string markdown = section.ToMarkdown(new OneNoteMarkdownExportOptions(), out OfficeConversionReport report).ToMarkdown();

        Assert.Contains("⭐ Call back", markdown);
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "ONENOTE_MARKDOWN_FORMATTING_SIMPLIFIED");
    }

    private static OneNoteParagraph Paragraph(string text, OneNoteTag? tag = null) {
        var paragraph = new OneNoteParagraph();
        paragraph.Runs.Add(new OneNoteTextRun { Text = text });
        if (tag != null) paragraph.Tags.Add(tag);
        return paragraph;
    }

    private static string Text(OneNoteParagraph paragraph) => string.Concat(paragraph.Runs.Select(run => run.Text));

    private static int Count(string value, string fragment) {
        int count = 0;
        for (int index = value.IndexOf(fragment, StringComparison.Ordinal); index >= 0; index = value.IndexOf(fragment, index + fragment.Length, StringComparison.Ordinal)) count++;
        return count;
    }

    private static OneNoteSection LoadFixture() => OneNoteSection.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "tags-and-todo.one"));
}
