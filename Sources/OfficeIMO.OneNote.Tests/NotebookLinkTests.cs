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
        string html = notebook.ToHtml(new OneNoteHtmlExportOptions { HtmlOptions = { DocumentOutput = { Shell = OfficeHtmlShell.Fragment } } });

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
    public void LinksOnIncludedConflictAndVersionPagesAndToConflictPagesPointIntoTheExport() {
        OneNoteNotebook notebook = CreateNotebook();
        OneNotePage roadmap = notebook.Sections.Single(section => section.Name == "Plans").Pages[0];
        OneNotePage tasks = notebook.Sections.Single(section => section.Name == "Work").Pages[0];
        roadmap.ConflictPages.Add(new OneNotePage { Title = "Roadmap draft", IsConflictPage = true });
        var version = new OneNotePage { Title = "Tasks", IsVersionHistoryPage = true };
        AddLink(version, "old link", "onenote:Plans.one#Roadmap&end");
        tasks.VersionHistory.Add(version);
        AddLink(tasks, "to conflict", "onenote:Plans.one#Roadmap%20draft&end");
        var options = new OneNoteMarkdownExportOptions { IncludeConflictPages = true, IncludeVersionHistory = true };

        string markdown = notebook.ToMarkdown(options).ToMarkdown();
        string html = notebook.ToHtml(new OneNoteHtmlExportOptions { HtmlOptions = { DocumentOutput = { Shell = OfficeHtmlShell.Fragment } }, ProjectionOptions = options });

        Assert.Contains("[old link](#onenote-page-1)", markdown);
        Assert.Contains("[to conflict](#onenote-page-2)", markdown);
        Assert.Contains("<a id=\"onenote-page-2\"></a>", markdown);
        Assert.Contains("<a href=\"#onenote-page-1\">old link</a>", html);
        Assert.Contains("<a href=\"#onenote-page-2\">to conflict</a>", html);
        Assert.Contains("id=\"onenote-page-2\"", html);
    }

    [Fact]
    public void APathIntoAnotherNotebookIsNotTakenForASectionOfThisExport() {
        OneNoteNotebook notebook = CreateNotebook();
        const string elsewhere = "onenote:https://example.test/Other/Plans.one#Roadmap&end";
        AddLink(notebook.Sections.Single(section => section.Name == "Work").Pages[0], "elsewhere", elsewhere);

        string markdown = notebook.ToMarkdown().ToMarkdown();

        Assert.Contains("[by title](#onenote-page-1)", markdown);
        Assert.Contains("[elsewhere](" + elsewhere + ")", markdown);
    }

    [Fact]
    public void NativePageLinksResolveByThePageManagementGuid() {
        OneNoteNotebook notebook = Reload(CreateNotebook());
        OneNotePage roadmap = notebook.Sections.Single(section => section.Name == "Plans").Pages.Single(page => page.Title == "Roadmap");
        Guid hyperlinkId = roadmap.PreservationIds.HyperlinkId!.Value;
        Assert.NotEqual(roadmap.Id!.Identifier, hyperlinkId);
        AddLink(notebook.Sections.Single(section => section.Name == "Work").Pages[0], "native",
            "onenote:#Renamed&page-id={" + hyperlinkId.ToString("D") + "}&end");

        string markdown = notebook.ToMarkdown().ToMarkdown();

        Assert.Contains("[native](#onenote-page-1)", markdown);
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
