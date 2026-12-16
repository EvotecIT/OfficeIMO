using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

public partial class HtmlWordToHtml {
    // Word spaces a paragraph by its direct formatting, then its paragraph style, then its table style, then the
    // document defaults. The page's paragraph rule carries the document's own spacing, and a paragraph that gets
    // other spacing, a zero included, writes it.
    [Fact]
    public void WordToHtml_ParagraphSpacing_FollowsTheStylesAndDocumentDefaults() {
        using WordDocument document = LoadSpacingDocument();

        string output = document.ToHtml(new WordHtmlExportOptions());

        var html = new HtmlParser().ParseDocument(output);
        string css = string.Concat(html.QuerySelectorAll("style").Select(_ => _.TextContent));
        Assert.Contains("p,body.officeimo-html p{margin-top:0;margin-bottom:6pt}", css, StringComparison.Ordinal);
        Assert.Contains("--office-paragraph-after:6pt", css, StringComparison.Ordinal);
        Assert.DoesNotContain("margin", InlineStyle(FindParagraph(html, "Body")), StringComparison.Ordinal);
        Assert.Contains("margin-bottom:0", InlineStyle(FindParagraph(html, "Tight")), StringComparison.Ordinal);
        string compact = InlineStyle(FindParagraph(html, "Compact"));
        Assert.Contains("margin-top:12pt", compact, StringComparison.Ordinal);
        Assert.Contains("margin-bottom:0", compact, StringComparison.Ordinal);
        Assert.Contains("margin-bottom:0", InlineStyle(FindParagraph(html, "Cell")), StringComparison.Ordinal);
        Assert.DoesNotContain("margin", InlineStyle(FindParagraph(html, "Same")), StringComparison.Ordinal);
    }

    // Word's single line is the font's own line height. The page's body takes the default paragraph style's
    // line spacing in the body font, and a paragraph whose table style spaces it otherwise writes its own.
    [Fact]
    public void WordToHtml_LineSpacing_FollowsTheStylesAndDocumentDefaults() {
        using WordDocument document = LoadSpacingDocument();

        string output = document.ToHtml(new WordHtmlExportOptions());

        var html = new HtmlParser().ParseDocument(output);
        string css = string.Concat(html.QuerySelectorAll("style").Select(_ => _.TextContent));
        Assert.Contains("body,body.officeimo-html{line-height:1.1499}", css, StringComparison.Ordinal);
        Assert.DoesNotContain("line-height", InlineStyle(FindParagraph(html, "Body")), StringComparison.Ordinal);
        Assert.Contains("line-height:2.2998", InlineStyle(FindParagraph(html, "Cell")), StringComparison.Ordinal);
    }

    // The visual themes space body text under the shell's body class, so the page's rules name it too, and come later.
    [Fact]
    public void WordToHtml_ParagraphSpacing_OverridesTheVisualThemesRules() {
        using WordDocument document = LoadSpacingDocument();

        string output = document.ToHtml(new WordHtmlExportOptions { Style = OfficeHtmlStyle.Report });

        var html = new HtmlParser().ParseDocument(output);
        string css = string.Concat(html.QuerySelectorAll("style").Select(_ => _.TextContent));
        int themeRule = css.IndexOf("14px", StringComparison.Ordinal);
        Assert.True(themeRule >= 0, "The theme's paragraph rule is expected in the page.");
        Assert.True(css.IndexOf("p,body.officeimo-html p{margin-top:0;margin-bottom:6pt}", StringComparison.Ordinal) > themeRule);
        Assert.True(css.IndexOf("body,body.officeimo-html{line-height:1.1499}", StringComparison.Ordinal) > themeRule);
    }

    // Most runs name Calibri, so the body carries it, and spaces its lines in Calibri's single line, not the default
    // paragraph style's Times New Roman. A paragraph in Times New Roman then spaces its own.
    [Fact]
    public void WordToHtml_LineSpacing_FollowsTheBodysOwnFont() {
        using WordDocument document = LoadFontDocument(
            ("First", "Calibri"), ("Second", "Calibri"), ("Third", "Calibri"), ("Roman", null));

        string output = document.ToHtml(new WordHtmlExportOptions());

        var html = new HtmlParser().ParseDocument(output);
        string css = string.Concat(html.QuerySelectorAll("style").Select(_ => _.TextContent));
        Assert.Contains("body,body.officeimo-html{line-height:1.1499}", css, StringComparison.Ordinal);
        string body = html.Body?.GetAttribute("style") ?? string.Empty;
        Assert.Contains("Calibri", body, StringComparison.Ordinal);
        Assert.Contains("line-height:1.2207", body, StringComparison.Ordinal);
        Assert.DoesNotContain("line-height", InlineStyle(FindParagraph(html, "First")), StringComparison.Ordinal);
        Assert.Contains("line-height:1.1499", InlineStyle(FindParagraph(html, "Roman")), StringComparison.Ordinal);
    }

    // Word's single line follows the paragraph's own font, so one in a taller font than the body's writes its line height.
    [Fact]
    public void WordToHtml_LineSpacing_FollowsTheParagraphsOwnFont() {
        using WordDocument document = LoadFontDocument(("Most of the text is in the default font", null), ("Calibri", "Calibri"));

        string output = document.ToHtml(new WordHtmlExportOptions());

        var html = new HtmlParser().ParseDocument(output);
        Assert.DoesNotContain("line-height", html.Body?.GetAttribute("style") ?? string.Empty, StringComparison.Ordinal);
        Assert.DoesNotContain("line-height", InlineStyle(FindParagraph(html, "Most of the text is in the default font")), StringComparison.Ordinal);
        Assert.Contains("line-height:1.2207", InlineStyle(FindParagraph(html, "Calibri")), StringComparison.Ordinal);
    }

    // The export-wide font replaces the document's, so lines are measured in it, other than a run's that names its own.
    [Fact]
    public void WordToHtml_LineSpacing_FollowsTheExportFont() {
        using WordDocument document = LoadFontDocument(("Most of the text is in the default font", null), ("Roman", "Times New Roman"));

        string output = document.ToHtml(new WordHtmlExportOptions { FontFamily = "Calibri" });

        var html = new HtmlParser().ParseDocument(output);
        string css = string.Concat(html.QuerySelectorAll("style").Select(_ => _.TextContent));
        Assert.Contains("body,body.officeimo-html{line-height:1.2207}", css, StringComparison.Ordinal);
        Assert.DoesNotContain("line-height", html.Body?.GetAttribute("style") ?? string.Empty, StringComparison.Ordinal);
        Assert.DoesNotContain("line-height", InlineStyle(FindParagraph(html, "Most of the text is in the default font")), StringComparison.Ordinal);
        Assert.Contains("line-height:1.1499", InlineStyle(FindParagraph(html, "Roman")), StringComparison.Ordinal);
    }

    // Without inline fonts, a style class that names a font still shows it over the export font, so lines are measured in it.
    [Fact]
    public void WordToHtml_LineSpacing_FollowsTheStyleClassFonts() {
        var input = new MemoryStream();
        using (WordprocessingDocument package = WordprocessingDocument.Create(input, WordprocessingDocumentType.Document, true)) {
            MainDocumentPart main = package.AddMainDocumentPart();
            main.Document = new Document(new Body(
                new Paragraph(new Run(new Text("Plain"))),
                new Paragraph(new ParagraphProperties(new ParagraphStyleId { Val = "RomanText" }), new Run(new Text("Roman paragraph"))),
                new Paragraph(new Run(new RunProperties(new RunStyle { Val = "RomanChar" }), new Text("Roman run")))));
            RunFonts Roman() => new() { Ascii = "Times New Roman", HighAnsi = "Times New Roman" };
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(
                new DocDefaults(
                    new RunPropertiesDefault(new RunPropertiesBaseStyle(new RunFonts { Ascii = "Arial", HighAnsi = "Arial" })),
                    new ParagraphPropertiesDefault(new ParagraphPropertiesBaseStyle(new SpacingBetweenLines { After = "120" }))),
                new Style(new StyleName { Val = "Normal" }) { Type = StyleValues.Paragraph, StyleId = "Normal", Default = true },
                new Style(new StyleName { Val = "Roman Text" }, new BasedOn { Val = "Normal" }, new StyleRunProperties(Roman())) { Type = StyleValues.Paragraph, StyleId = "RomanText" },
                new Style(new StyleName { Val = "Roman Char" }, new StyleRunProperties(Roman())) { Type = StyleValues.Character, StyleId = "RomanChar" });
        }
        input.Position = 0;
        using WordDocument document = WordDocument.Load(input);

        string output = document.ToHtml(new WordHtmlExportOptions {
            FontFamily = "Calibri",
            IncludeFontStyles = false,
            IncludeParagraphClasses = true,
            IncludeRunClasses = true
        });

        var html = new HtmlParser().ParseDocument(output);
        Assert.DoesNotContain("line-height", InlineStyle(FindParagraph(html, "Plain")), StringComparison.Ordinal);
        Assert.Contains("line-height:1.1499", InlineStyle(FindParagraph(html, "Roman paragraph")), StringComparison.Ordinal);
        Assert.Contains("line-height:1.1499", InlineStyle(FindParagraph(html, "Roman run")), StringComparison.Ordinal);
    }

    // Word spaces a note's paragraphs as any other, so one without paragraph properties is spaced as one that only
    // aligns its text, though the first is written without them.
    [Fact]
    public void WordToHtml_ParagraphSpacing_SpacesNoteParagraphsAlike() {
        var input = new MemoryStream();
        using (WordDocument source = WordDocument.Create()) {
            WordParagraph reference = source.AddParagraph("Hello").AddFootnote("Lead").Paragraph;
            reference.Footnote!.Paragraphs!.Last().AddParagraph("Plain note").AddParagraph("Aligned note");
            source.Save(input);
        }
        input.Position = 0;
        using (WordprocessingDocument package = WordprocessingDocument.Open(input, true)) {
            MainDocumentPart main = package.MainDocumentPart!;
            Styles styles = main.StyleDefinitionsPart!.Styles!;
            DocDefaults defaults = styles.DocDefaults ??= new DocDefaults();
            ParagraphPropertiesDefault paragraphDefaults = defaults.ParagraphPropertiesDefault ??= new ParagraphPropertiesDefault();
            paragraphDefaults.ParagraphPropertiesBaseStyle = new ParagraphPropertiesBaseStyle(new SpacingBetweenLines { After = "120" });
            foreach (Style style in styles.Elements<Style>().Where(_ => _.StyleId?.Value == "Normal")) {
                style.StyleParagraphProperties?.GetFirstChild<SpacingBetweenLines>()?.Remove();
            }
            foreach (Paragraph paragraph in main.FootnotesPart!.Footnotes!.Descendants<Paragraph>()) {
                if (paragraph.InnerText == "Plain note") {
                    paragraph.ParagraphProperties?.Remove();
                    foreach (RunProperties properties in paragraph.Descendants<RunProperties>().ToList()) {
                        properties.Remove();
                    }
                } else if (paragraph.InnerText == "Aligned note") {
                    paragraph.ParagraphProperties = new ParagraphProperties(new Justification { Val = JustificationValues.Left });
                }
            }
        }
        input.Position = 0;
        using WordDocument document = WordDocument.Load(input);

        string output = document.ToHtml(new WordHtmlExportOptions { IncludeFootnotes = true });

        var html = new HtmlParser().ParseDocument(output);
        AngleSharp.Dom.IElement NoteParagraph(string text) =>
            html.QuerySelectorAll("li p").Single(_ => _.TextContent.StartsWith(text, StringComparison.Ordinal));
        Assert.Contains("margin-bottom:6pt", InlineStyle(NoteParagraph("Plain note")), StringComparison.Ordinal);
        Assert.Contains("margin-bottom:6pt", InlineStyle(NoteParagraph("Aligned note")), StringComparison.Ordinal);
    }

    [Fact]
    public void WordToHtml_ParagraphSpacing_LeavesThePageRuleOutWithoutSpacingStyles() {
        using WordDocument document = LoadSpacingDocument();

        string output = document.ToHtml(new WordHtmlExportOptions { IncludeParagraphSpacingStyles = false });

        var html = new HtmlParser().ParseDocument(output);
        string css = string.Concat(html.QuerySelectorAll("style").Select(_ => _.TextContent));
        Assert.DoesNotContain("margin-bottom:6pt", css, StringComparison.Ordinal);
        Assert.DoesNotContain("margin", InlineStyle(FindParagraph(html, "Tight")), StringComparison.Ordinal);
        Assert.DoesNotContain("margin", InlineStyle(FindParagraph(html, "Cell")), StringComparison.Ordinal);
    }

    [Fact]
    public void LineHeightIgnoresDirectFontsThatAreNotEmitted() {
        using var document = LoadFontDocument(("Calibri", "Calibri"));
        var html = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions { IncludeFontStyles = false }));

        Assert.DoesNotContain("line-height", InlineStyle(FindParagraph(html, "Calibri")), StringComparison.Ordinal);
    }

    [Fact]
    public void LineHeightIncludesEveryVisibleRunOfAContentControl() {
        using var source = LoadFontDocument(("Body", null));
        using var document = WordPackageFixture.Edit(source, package => {
            var paragraph = WordPackageFixture.Body(package).Elements<Paragraph>().Single();
            paragraph.Append(new SdtRun(new SdtContentRun(new Run(new Text("First")),
                new Run(new RunProperties(new RunFonts { Ascii = "Comic Sans MS" }), new Text("Second")))));
        });

        var html = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions {
            ContentControlPolicy = WordContentControlExportPolicy.VisibleContent
        }));

        Assert.Contains("line-height:1.3936", InlineStyle(FindParagraph(html, "BodyFirstSecond")), StringComparison.Ordinal);
    }

    [Fact]
    public void LinkedStylesKeepExplicitZeroAndFragmentsLeaveHostSpacingAlone() {
        using var document = LoadSpacingDocument();
        document.Paragraphs[0].SpacingBefore = OfficeLength.Zero;
        var options = new WordHtmlExportOptions {
            DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.Link, StylesheetHref = "site.css" }
        };

        var html = new HtmlParser().ParseDocument(document.ToHtml(options));
        Assert.Contains("margin-top:0", InlineStyle(FindParagraph(html, "Body")), StringComparison.Ordinal);

        options.DocumentOutput.Shell = OfficeHtmlShell.Fragment;
        options.DocumentOutput.DefaultStyles = OfficeHtmlStyleDelivery.Inline;
        string fragment = document.ToHtml(options);
        Assert.DoesNotContain("--office-paragraph-after:6pt", fragment, StringComparison.Ordinal);
        Assert.Contains("margin-bottom:6pt", InlineStyle(FindParagraph(new HtmlParser().ParseDocument(fragment), "Body")), StringComparison.Ordinal);
    }

    [Fact]
    public void FragmentMeasuresItsActualFontAndKeepsWordClassRulesLocal() {
        using var document = LoadSpacingDocument();
        document.Styles["Compact"].Bold = true;
        var options = new WordHtmlExportOptions {
            FontFamily = "Calibri", IncludeFontStyles = false, IncludeParagraphClasses = true,
            DocumentOutput = { Shell = OfficeHtmlShell.Fragment, DefaultStyles = OfficeHtmlStyleDelivery.Inline }
        };

        string fragment = document.ToHtml(options);
        var html = new HtmlParser().ParseDocument(fragment);
        Assert.Contains("line-height:1.2847", InlineStyle(FindParagraph(html, "Body")), StringComparison.Ordinal);
        Assert.DoesNotContain(".Compact {", fragment, StringComparison.Ordinal);
        Assert.Contains("font-weight:bold", InlineStyle(FindParagraph(html, "Compact")), StringComparison.Ordinal);
    }

    [Fact]
    public void ATextBoxInAListKeepsTheSameParagraphMarginsAsAnIndependentStory() {
        using var document = LoadSpacingDocument();
        var item = document.AddList(WordListStyle.Bulleted).AddItem("List");
        item.AddTextBox("Boxed", new WordTextBoxOptions { Wrapping = WordTextWrapping.InLineWithText });

        var html = new HtmlParser().ParseDocument(document.ToHtml());
        var box = html.QuerySelector("li .officeimo-textbox p");
        Assert.NotNull(box);
        Assert.DoesNotContain("li p{margin:0}", html.Head!.TextContent, StringComparison.Ordinal);
        Assert.Contains("margin-bottom:6pt", html.Head.TextContent, StringComparison.Ordinal);
    }

    [Fact]
    public void ExternalStylesheetDoesNotOwnWordParagraphDefaults() {
        using var document = LoadSpacingDocument();
        string folder = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try {
            string path = Path.Combine(folder, "page.html");
            document.SaveAsHtml(path, new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.ExternalFile } });
            var html = new HtmlParser().ParseDocument(File.ReadAllText(path));
            Assert.Contains("margin-bottom:6pt", InlineStyle(FindParagraph(html, "Body")), StringComparison.Ordinal);
            Assert.DoesNotContain("--office-paragraph-after:6pt", File.ReadAllText(Path.ChangeExtension(path, ".css")), StringComparison.Ordinal);
        } finally {
            Directory.Delete(folder, recursive: true);
        }
    }

    private static WordDocument LoadSpacingDocument() {
        var input = new MemoryStream();
        using (WordprocessingDocument package = WordprocessingDocument.Create(input, WordprocessingDocumentType.Document, true)) {
            MainDocumentPart main = package.AddMainDocumentPart();
            main.Document = new Document(new Body(
                SpacingParagraph("Body"),
                SpacingParagraph("Tight", new SpacingBetweenLines { After = "0" }),
                SpacingParagraph("Compact", new ParagraphStyleId { Val = "Compact" }),
                new Table(
                    new TableProperties(new TableStyle { Val = "Grid" }),
                    new TableGrid(new GridColumn { Width = "2000" }),
                    new TableRow(new TableCell(SpacingParagraph("Cell")))),
                // The default style named, so it inherits what the page's rule gives.
                SpacingParagraph("Same", new ParagraphStyleId { Val = "Normal" })));
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(
                new DocDefaults(
                    new RunPropertiesDefault(new RunPropertiesBaseStyle(new RunFonts { Ascii = "Times New Roman", HighAnsi = "Times New Roman" })),
                    new ParagraphPropertiesDefault(new ParagraphPropertiesBaseStyle(new SpacingBetweenLines { After = "120" }))),
                new Style(new StyleName { Val = "Normal" }) { Type = StyleValues.Paragraph, StyleId = "Normal", Default = true },
                new Style(new StyleName { Val = "Compact" }, new BasedOn { Val = "Normal" },
                    new StyleParagraphProperties(new SpacingBetweenLines { Before = "240", After = "0" })) {
                    Type = StyleValues.Paragraph, StyleId = "Compact"
                },
                new Style(new StyleName { Val = "Grid" },
                    new StyleParagraphProperties(new SpacingBetweenLines { After = "0", Line = "480", LineRule = LineSpacingRuleValues.Auto })) {
                    Type = StyleValues.Table, StyleId = "Grid"
                });
        }
        input.Position = 0;
        return WordDocument.Load(input);
    }

    // Times New Roman by default, with each paragraph's run in the font given, or the default where none is.
    private static WordDocument LoadFontDocument(params (string Text, string? Font)[] paragraphs) {
        var input = new MemoryStream();
        using (WordprocessingDocument package = WordprocessingDocument.Create(input, WordprocessingDocumentType.Document, true)) {
            MainDocumentPart main = package.AddMainDocumentPart();
            main.Document = new Document(new Body(paragraphs.Select(_ => {
                var run = new Run(new Text(_.Text));
                if (_.Font != null) {
                    run.PrependChild(new RunProperties(new RunFonts { Ascii = _.Font, HighAnsi = _.Font }));
                }
                return new Paragraph(run);
            })));
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(
                new DocDefaults(
                    new RunPropertiesDefault(new RunPropertiesBaseStyle(new RunFonts { Ascii = "Times New Roman", HighAnsi = "Times New Roman" })),
                    new ParagraphPropertiesDefault(new ParagraphPropertiesBaseStyle(new SpacingBetweenLines { After = "120" }))),
                new Style(new StyleName { Val = "Normal" }) { Type = StyleValues.Paragraph, StyleId = "Normal", Default = true });
        }
        input.Position = 0;
        return WordDocument.Load(input);
    }

    private static Paragraph SpacingParagraph(string text, params OpenXmlElement[] properties) =>
        new(new ParagraphProperties(properties), new Run(new Text(text)));

    private static AngleSharp.Dom.IElement FindParagraph(AngleSharp.Dom.IDocument html, string text) =>
        html.QuerySelectorAll("p").Single(_ => _.TextContent == text);

    private static string InlineStyle(AngleSharp.Dom.IElement element) => element.GetAttribute("style") ?? string.Empty;
}
