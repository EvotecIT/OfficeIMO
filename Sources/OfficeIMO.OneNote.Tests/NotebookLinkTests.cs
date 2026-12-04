using OfficeIMO.OneNote.Html;
using OfficeIMO.OneNote.Markdown;

namespace OfficeIMO.OneNote.Tests;

public sealed class NotebookLinkTests {
    private const string Outside = "onenote:Elsewhere.one#Missing&end";

    [Fact]
    public void LinksBetweenPagesOfAnExportedNotebookPointAtAnchorsWithinTheOutput() {
        OneNoteNotebook notebook = Reload(CreateNotebook());
        OneNoteSection plans = notebook.Sections.Single(section => section.Name == "Plans");
        OneNotePage roadmap = plans.Pages.Single(page => page.Title == "Roadmap");
        string byId = "onenote:#Roadmap&section-id={" + plans.Id!.Value.ToString("D") + "}&page-id={" + roadmap.Id!.Identifier.ToString("D") + "}&end";
        AddLink(notebook.Sections.Single(section => section.Name == "Work").Pages[0], "by id", byId);

        string markdown = notebook.ToMarkdown().ToMarkdown().Replace("\r\n", "\n");
        string html = notebook.ToHtml(new OneNoteHtmlExportOptions { Fragment = true });

        Assert.Contains("<a id=\"onenote-section-1\"></a>\n\n## Plans\n\n<a id=\"onenote-page-1\"></a>\n\n### Roadmap", markdown);
        Assert.Contains("[by title](#onenote-page-1)", markdown);
        Assert.Contains("[by id](#onenote-page-1)", markdown);
        Assert.Contains("[whole section](#onenote-section-1)", markdown);
        Assert.Contains("[outside](" + Outside + ")", markdown);
        Assert.Contains("<h2 id=\"onenote-section-1\">Plans</h2>", html);
        Assert.Contains("<h3 id=\"onenote-page-1\">Roadmap</h3>", html);
        Assert.Equal(2, Count(html, "<a href=\"#onenote-page-1\">"));
        Assert.Contains("<a href=\"#onenote-section-1\">whole section</a>", html);
        Assert.Contains("<a href=\"" + Outside.Replace("&", "&amp;") + "\">outside</a>", html);
        Assert.DoesNotContain("onenote-section-2", html);
    }

    [Fact]
    public void MathSourceThatQuotesALinkIsLeftAsWritten() {
        OneNoteNotebook notebook = CreateNotebook();
        const string quoted = "[by title](onenote:Plans.one#Roadmap&end)";
        notebook.Sections.Single(section => section.Name == "Work").Pages[0].Outlines[0].Children.Add(new OneNoteMath { Latex = quoted });

        string markdown = notebook.ToMarkdown().ToMarkdown();

        Assert.Contains("[by title](#onenote-page-1)", markdown);
        Assert.Contains(quoted, markdown);
    }

    [Fact]
    public void LinksStayAsTheyAreWhenRewritingIsOff() {
        OneNoteNotebook notebook = CreateNotebook();

        string markdown = notebook.ToMarkdown(new OneNoteMarkdownExportOptions { LinkPagesWithinExport = false }).ToMarkdown();

        Assert.Contains("[by title](onenote:Plans.one#Roadmap&end)", markdown);
        Assert.DoesNotContain("<a id=", markdown);
    }

    private static OneNoteNotebook CreateNotebook() {
        var notebook = new OneNoteNotebook { Name = "Team" };
        var plans = new OneNoteSection { Name = "Plans" };
        plans.Pages.Add(new OneNotePage { Title = "Roadmap" });
        var work = new OneNoteSection { Name = "Work" };
        var page = new OneNotePage { Title = "Tasks" };
        work.Pages.Add(page);
        AddLink(page, "by title", "onenote:Plans.one#Roadmap&end");
        AddLink(page, "whole section", "onenote:Plans.one");
        AddLink(page, "outside", Outside);
        notebook.Sections.Add(plans);
        notebook.Sections.Add(work);
        return notebook;
    }

    private static void AddLink(OneNotePage page, string text, string href) {
        if (page.Outlines.Count == 0) page.Outlines.Add(new OneNoteOutline());
        var paragraph = new OneNoteParagraph();
        paragraph.Runs.Add(new OneNoteTextRun { Text = text, Hyperlink = href });
        page.Outlines[0].Children.Add(paragraph);
    }

    private static OneNoteNotebook Reload(OneNoteNotebook notebook) =>
        OneNotePackageReader.Read(new MemoryStream(OneNotePackageWriter.Write(notebook)), "notebook.onepkg");

    private static int Count(string value, string fragment) {
        int count = 0;
        for (int index = value.IndexOf(fragment, StringComparison.Ordinal); index >= 0; index = value.IndexOf(fragment, index + fragment.Length, StringComparison.Ordinal)) count++;
        return count;
    }
}
