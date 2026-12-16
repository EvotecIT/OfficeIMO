using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

// Word's automatic hyphenation and kerning were not carried into HTML.
public class HtmlWordToHtmlTypography {
    [Fact]
    public void AutomaticHyphenationHyphenatesTheBodyAndAParagraphCanOptOut() {
        using var document = WordDocument.Create();
        document.Settings.AutoHyphenation = true;
        document.Settings.Language = "en-GB";
        document.AddParagraph("Hyphenated text");
        document.AddParagraph("Unhyphenated text").SuppressAutoHyphens = true;

        var html = new HtmlParser().ParseDocument(document.ToHtml());

        Assert.Equal("en-GB", html.DocumentElement.GetAttribute("lang"));
        Assert.Contains("body{-webkit-hyphens:auto;hyphens:auto}", html.Head!.TextContent, StringComparison.Ordinal);
        var paragraphs = html.QuerySelectorAll("p");
        Assert.Null(paragraphs[0].GetAttribute("style"));
        Assert.Equal("-webkit-hyphens:manual;hyphens:manual", paragraphs[1].GetAttribute("style"));
    }

    [Fact]
    public void TableInsideSuppressedListItemHasItsOwnHyphenation() {
        const string input = "<table><tr><td><ol><li>Outer<table><tr><td><p>Automatic</p><p>Manual</p></td></tr></table></li></ol></td></tr></table>";
        using var document = HtmlConversionDocument.Parse(input).ToWord(new HtmlWordExportOptions());
        document.Settings.AutoHyphenation = true;
        var cell = document.Tables[0].Rows[0].Cells[0];
        cell.Paragraphs.First(p => p.Text == "Outer").SuppressAutoHyphens = true;
        cell.NestedTables[0].Rows[0].Cells[0].Paragraphs.First(p => p.Text == "Manual").SuppressAutoHyphens = true;

        var html = new HtmlParser().ParseDocument(document.ToHtml());
        var table = Assert.Single(html.QuerySelectorAll("li > table"));

        Assert.Contains("hyphens:manual", table.ParentElement!.GetAttribute("style"));
        Assert.Contains("hyphens:auto", table.GetAttribute("style"));
        var paragraphs = table.QuerySelectorAll("p");
        Assert.DoesNotContain("hyphens:manual", paragraphs.First(p => p.TextContent == "Automatic").GetAttribute("style") ?? "");
        Assert.Contains("hyphens:manual", paragraphs.First(p => p.TextContent == "Manual").GetAttribute("style"));
    }

    [Fact]
    public void DocumentWithoutHyphenationWritesNone() {
        using var document = WordDocument.Create();
        document.AddParagraph("Plain text").SuppressAutoHyphens = true;

        string html = document.ToHtml();

        Assert.DoesNotContain("hyphens", html, StringComparison.Ordinal);
    }

    [Fact]
    public void KernedRunIsKernedAgainstAnUnkernedBody() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Plain ");
        WordParagraph kerned = paragraph.AddText("AV kerned");
        kerned.FontSize = OfficeLength.Points(20);
        kerned.KerningMinimumFontSize = OfficeLength.Points(14);
        WordParagraph small = paragraph.AddText(" AV small");
        small.KerningMinimumFontSize = OfficeLength.Points(14);

        var html = new HtmlParser().ParseDocument(document.ToHtml());

        Assert.Equal("font-kerning:none", html.Body!.GetAttribute("style"));
        var spans = html.QuerySelectorAll("p span[style*='font-kerning']");
        var span = Assert.Single(spans);
        Assert.Equal("AV kerned", span.TextContent);
        Assert.Contains("font-kerning:normal", span.GetAttribute("style"), StringComparison.Ordinal);
    }

    [Fact]
    public void EmptyKernedRunLeavesBodyKerningAlone() {
        using var document = WordDocument.Create();
        var empty = document.AddParagraph("");
        empty.FontSize = OfficeLength.Points(20);
        empty.KerningMinimumFontSize = OfficeLength.Points(14);
        document.AddParagraph("Other text");

        var html = new HtmlParser().ParseDocument(document.ToHtml());
        Assert.DoesNotContain("font-kerning", html.Body!.GetAttribute("style") ?? string.Empty, StringComparison.Ordinal);
    }

    [Fact]
    public void TextBoxInsideASuppressedItemUsesTheDocumentHyphenation() {
        using var document = WordDocument.Create();
        document.Settings.AutoHyphenation = true;
        var item = document.AddList(WordListStyle.Bulleted).AddItem("Suppressed");
        item.SuppressAutoHyphens = true;
        item.AddTextBox("Boxed", new WordTextBoxOptions { Wrapping = WordTextWrapping.InLineWithText });

        var html = new HtmlParser().ParseDocument(document.ToHtml());
        Assert.Contains("hyphens:manual", html.QuerySelector("li")!.GetAttribute("style"), StringComparison.Ordinal);
        Assert.Contains("hyphens:auto", html.QuerySelector("li .officeimo-textbox")!.GetAttribute("style"), StringComparison.Ordinal);
    }

    [Fact]
    public void DocumentWithoutKerningLeavesItToTheBrowser() {
        using var document = WordDocument.Create();
        document.AddParagraph("Plain text");

        Assert.DoesNotContain("font-kerning", document.ToHtml(), StringComparison.Ordinal);
    }

    [Fact]
    public void InheritedAndListSuppressionKeepsManualHyphens() {
        using var document = WordDocument.Create();
        document.Settings.AutoHyphenation = true;
        document.Styles["Normal"].SuppressAutoHyphens = true;
        document.AddParagraph("Inherited suppression");
        WordList list = document.AddList(WordListStyle.Bulleted);
        list.AddItem("Listed suppression");
        list.AddItem("Nested automatic", level: 1).SuppressAutoHyphens = false;

        var html = new HtmlParser().ParseDocument(document.ToHtml());

        Assert.Equal("-webkit-hyphens:manual;hyphens:manual", html.QuerySelector("p")!.GetAttribute("style"));
        Assert.Contains("hyphens:manual", html.QuerySelector("li")!.GetAttribute("style") ?? string.Empty, StringComparison.Ordinal);
        Assert.Contains("hyphens:auto", html.QuerySelector("li li")!.GetAttribute("style") ?? string.Empty, StringComparison.Ordinal);
    }

    [Fact]
    public void TableStyleCanTurnOffInheritedKerningForPlainText() {
        using var source = WordDocument.Create();
        source.AddTable(1, 1, WordTableStyle.TableNormal).Rows[0].Cells[0].Paragraphs[0].Text = "AV";
        using var document = WordPackageFixture.Edit(source, package => {
            var styles = WordPackageFixture.Styles(package);
            styles.RemoveAllChildren<DocDefaults>();
            styles.PrependChild(new DocDefaults(new RunPropertiesDefault(new RunPropertiesBaseStyle(
                new Kern { Val = 28U }, new FontSize { Val = "40" }))));
            styles.Append(new Style(new StyleRunProperties(new Kern { Val = 0U })) {
                Type = StyleValues.Table, StyleId = "Unkerned"
            });
            var cell = WordPackageFixture.Body(package).Descendants<TableCell>().Single();
            cell.Descendants<Paragraph>().Single().RemoveAllChildren<ParagraphProperties>();
            cell.Descendants<Run>().Single().RemoveAllChildren<RunProperties>();
        });
        document.Tables[0].StyleId("Unkerned");

        var html = new HtmlParser().ParseDocument(document.ToHtml());

        Assert.Equal("AV", Assert.Single(html.QuerySelectorAll("td span[style*='font-kerning:none']")).TextContent);
    }

    [Fact]
    public void FragmentLeavesTheHostBodyHyphenationAlone() {
        using var document = WordDocument.Create();
        document.Settings.AutoHyphenation = true;
        document.AddParagraph("Hyphenated text");
        var options = new WordHtmlExportOptions();
        options.DocumentOutput.Shell = OfficeHtmlShell.Fragment;
        options.DocumentOutput.DefaultStyles = OfficeHtmlStyleDelivery.Inline;

        Assert.DoesNotContain("hyphens:auto", document.ToHtml(options), StringComparison.Ordinal);
    }

    [Fact]
    public void KernedHeaderRunIsKernedWhenOnlyTheHeaderKerns() {
        using var document = WordDocument.Create();
        // Styles without kerning, as some producers write them.
        foreach (string styleId in document.Styles.Where(style => !style.IsDefault).Select(style => style.StyleId).ToList()) {
            document.Styles.Remove(styleId);
        }
        document.AddParagraph("Body text");
        WordParagraph kerned = document.Sections[0].PageSetup.Header.AddParagraph("AV header");
        kerned.FontSize = OfficeLength.Points(20);
        kerned.KerningMinimumFontSize = OfficeLength.Points(14);

        var html = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions { IncludeHeadersAndFooters = true }));

        Assert.Equal("font-kerning:none", html.Body!.GetAttribute("style"));
        var span = Assert.Single(html.QuerySelectorAll("span[style*='font-kerning']"));
        Assert.Equal("AV header", span.TextContent);
    }

    [Fact]
    public void KernedTextBesideANoteReferenceIsKerned() {
        using var document = WordDocument.Create();
        WordParagraph reference = document.AddParagraph("Body ").AddFootnote("Note").Paragraph;
        reference.Edit(paragraph => {
            Run run = paragraph.Descendants<Run>().Single(candidate => candidate.GetFirstChild<FootnoteReference>() != null);
            run.RemoveAllChildren<RunProperties>();
            run.PrependChild(new RunProperties(new Kern { Val = 28U }, new FontSize { Val = "40" }));
            run.AppendChild(new Text("AV kerned"));
        });

        var html = new HtmlParser().ParseDocument(document.ToHtml());

        var span = Assert.Single(html.QuerySelectorAll("p span[style*='font-kerning']"));
        Assert.Equal("AV kerned", span.TextContent);
        Assert.Contains("font-kerning:normal", span.GetAttribute("style"), StringComparison.Ordinal);
    }
}
