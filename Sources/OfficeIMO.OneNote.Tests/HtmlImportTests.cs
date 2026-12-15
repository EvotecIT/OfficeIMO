using OfficeIMO.Html;
using OfficeIMO.OneNote.Html;
using OfficeIMO.OneNote.Markdown;

namespace OfficeIMO.OneNote.Tests;

public sealed class HtmlImportTests {
    [Fact]
    public void GenericHtml_PreservesTextInsideOrdinaryContainers() {
        HtmlToOneNoteSectionResult result = HtmlConversionDocument.Parse("<div>Hello from a generic container</div>")
            .ConvertToOneNoteSectionWithEvidence();

        OneNoteParagraph paragraph = Assert.Single(Assert.Single(Assert.Single(result.Value.Pages).Outlines).Children.OfType<OneNoteParagraph>());
        Assert.Equal("Hello from a generic container", string.Concat(paragraph.Runs.Select(run => run.Text)));
    }

    [Fact]
    public void RejectedOversizedParagraphDoesNotConsumeShapeBudget() {
        var options = new HtmlOneNoteExportOptions {
            Limits = new HtmlImportLimits {
                MaxMetadataCharacters = 5,
                MaxShapes = 1
            }
        };

        HtmlToOneNoteSectionResult result = HtmlConversionDocument.Parse("<p>too long</p><p>valid</p>")
            .ConvertToOneNoteSectionWithEvidence(options);

        OneNoteOutline outline = Assert.Single(Assert.Single(result.Value.Pages).Outlines);
        OneNoteParagraph paragraph = Assert.Single(outline.Children.OfType<OneNoteParagraph>());
        Assert.Equal("valid", string.Concat(paragraph.Runs.Select(run => run.Text)));
        Assert.Contains(result.Report.Diagnostics,
            diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.SemanticMetadataLimitExceeded);
        Assert.DoesNotContain(result.Report.Diagnostics,
            diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.TargetLimitExceeded);
    }

    [Fact]
    public void EmptyTableDoesNotConsumeShapeBudget() {
        HtmlImportLimits limits = new HtmlImportLimits();
        limits.MaxShapes = 1;

        HtmlToOneNoteSectionResult result = HtmlConversionDocument.Parse("<table></table><p>valid</p>")
            .ConvertToOneNoteSectionWithEvidence(new HtmlOneNoteExportOptions { Limits = limits });

        OneNoteOutline outline = Assert.Single(Assert.Single(result.Value.Pages).Outlines);
        OneNoteParagraph paragraph = Assert.Single(outline.Children.OfType<OneNoteParagraph>());
        Assert.Equal("valid", string.Concat(paragraph.Runs.Select(run => run.Text)));
        Assert.Empty(outline.Children.OfType<OneNoteTable>());
        Assert.DoesNotContain(result.Report.Diagnostics,
            diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.TargetLimitExceeded);
    }

    [Fact]
    public void EmptyTableDoesNotConsumeTableBudget() {
        HtmlImportLimits limits = new HtmlImportLimits();
        limits.MaxShapes = 1;
        limits.MaxTables = 1;

        HtmlToOneNoteSectionResult result = HtmlConversionDocument.Parse("<table></table><table><tr><td></td></tr></table>")
            .ConvertToOneNoteSectionWithEvidence(new HtmlOneNoteExportOptions { Limits = limits });

        OneNoteOutline outline = Assert.Single(Assert.Single(result.Value.Pages).Outlines);
        Assert.Single(outline.Children.OfType<OneNoteTable>());
        Assert.Equal(1, result.Tables);
        Assert.DoesNotContain(result.Report.Diagnostics,
            diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.TargetLimitExceeded);
    }

    [Fact]
    public void HtmlImportKeepsRunFontSizesWithinTheRangeOneNoteStores() {
        const string html = """<p><span style="font-size:200pt">big</span> <span style="font-size:2pt">small</span> <span style="font-size:1e999pt">huge</span></p>""";

        HtmlToOneNoteSectionResult result = HtmlConversionDocument.Parse(html).ConvertToOneNoteSectionWithEvidence();

        Assert.True(result.Succeeded);
        OneNoteTextRun[] runs = result.Value.Pages.SelectMany(page => page.Outlines).SelectMany(outline => outline.Children)
            .OfType<OneNoteParagraph>().SelectMany(paragraph => paragraph.Runs).ToArray();
        Assert.Equal(144D, Assert.Single(runs, run => run.Text == "big").Style.FontSizePoints);
        Assert.Equal(6D, Assert.Single(runs, run => run.Text == "small").Style.FontSizePoints);
        double? huge = Assert.Single(runs, run => run.Text == "huge").Style.FontSizePoints;
        Assert.True(huge is null or (>= 6D and <= 144D), $"font size {huge}");
        Assert.NotEmpty(result.Value.ToBytes());
    }

    [Fact]
    public void HtmlImportBuildsTypedPagesRunsListsTablesAndImages() {
        const string html = """
            <section aria-label="Project">
              <h2>Project</h2>
              <p>Hello <strong>team</strong>.</p>
              <ul><li>First</li><li>Second</li></ul>
              <table><tr><th>Owner</th><td>Ada</td></tr></table>
              <img alt="dot" src="data:image/png;base64,AQID">
            </section>
            """;

        HtmlToOneNoteSectionResult result = HtmlConversionDocument.Parse(html).ConvertToOneNoteSectionWithEvidence();

        Assert.True(result.Succeeded);
        Assert.Equal(1, result.Pages);
        Assert.Equal(1, result.Tables);
        Assert.Equal(1, result.Images);
        Assert.Equal("Project", result.Value.Pages[0].Title);
        OneNoteOutline outline = Assert.Single(result.Value.Pages[0].Outlines);
        Assert.Contains(outline.Children.OfType<OneNoteParagraph>(), paragraph => paragraph.Runs.Any(run => run.Style.Bold == true && run.Text == "team"));
        Assert.Equal(2, outline.Children.OfType<OneNoteParagraph>().Count(paragraph => paragraph.List != null));
    }

    [Fact]
    public void OneNoteHtmlExportExposesTheSharedTextResultContract() {
        var section = new OneNoteSection { Name = "Notes" };
        section.Pages.Add(new OneNotePage { Title = "Page" });

        HtmlTextConversionResult result = section.ConvertToHtmlWithEvidence();

        Assert.True(result.Succeeded);
        Assert.Contains("Page", result.Value);
    }

    [Fact]
    public void OneNoteHtmlExportGroupsConsecutiveListItemsIntoOneList() {
        var section = new OneNoteSection { Name = "Lists" };
        var page = new OneNotePage { Title = "Page" };
        foreach (string text in new[] { "First", "Second" }) {
            var paragraph = new OneNoteParagraph {
                List = new OneNoteListInfo { Ordered = true, Level = 0 }
            };
            paragraph.Runs.Add(new OneNoteTextRun { Text = text });
            page.DirectContent.Add(paragraph);
        }
        section.Pages.Add(page);

        string html = section.ConvertToHtmlWithEvidence().Value;

        Assert.Equal(1, html.Split(new[] { "<ol data-level=\"0\">" }, StringSplitOptions.None).Length - 1);
        Assert.Equal(2, html.Split(new[] { "<li>" }, StringSplitOptions.None).Length - 1);
        Assert.Contains("<ol data-level=\"0\"><li>First</li><li>Second</li></ol>", html, StringComparison.Ordinal);
    }

    [Fact]
    public void OneNoteHtmlExportNestsConsecutiveListLevelsUnderTheirParentItem() {
        var section = new OneNoteSection { Name = "Nested lists" };
        var page = new OneNotePage { Title = "Page" };
        foreach ((string text, int level, bool ordered) in new[] {
            ("Parent", 0, false),
            ("Child one", 1, true),
            ("Child two", 1, true),
            ("Sibling", 0, false)
        }) {
            var paragraph = new OneNoteParagraph {
                List = new OneNoteListInfo { Ordered = ordered, Level = level }
            };
            paragraph.Runs.Add(new OneNoteTextRun { Text = text });
            page.DirectContent.Add(paragraph);
        }
        section.Pages.Add(page);

        string html = section.ConvertToHtmlWithEvidence().Value;

        Assert.Contains(
            "<ul data-level=\"0\"><li>Parent<ol data-level=\"1\"><li>Child one</li><li>Child two</li></ol></li><li>Sibling</li></ul>",
            html,
            StringComparison.Ordinal);
    }

    [Fact]
    public void OneNoteHtmlExportAppliesContentDepthLimitToNestedLists() {
        var section = new OneNoteSection { Name = "Bounded lists" };
        var page = new OneNotePage { Title = "Page" };
        foreach ((string text, int level) in new[] { ("Parent", 0), ("Child", 1), ("Deep", 2), ("Sibling", 0) }) {
            var paragraph = new OneNoteParagraph {
                List = new OneNoteListInfo { Ordered = false, Level = level }
            };
            paragraph.Runs.Add(new OneNoteTextRun { Text = text });
            page.DirectContent.Add(paragraph);
        }
        section.Pages.Add(page);

        string html = section.ConvertToHtmlWithEvidence(
            new OneNoteMarkdownExportOptions { MaxContentDepth = 1 }).Value;

        Assert.Contains("Parent", html, StringComparison.Ordinal);
        Assert.Contains("Sibling", html, StringComparison.Ordinal);
        Assert.DoesNotContain("Child", html, StringComparison.Ordinal);
        Assert.DoesNotContain("Deep", html, StringComparison.Ordinal);
    }

    [Fact]
    public void OneNoteSemanticHtmlPreservesOrderedListOrdinals() {
        var section = new OneNoteSection { Name = "Ordinals" };
        var page = new OneNotePage { Title = "Page" };
        foreach ((string text, bool restart, int? displayIndex) in new[] {
                     ("Four", true, (int?)4), ("Five", false, (int?)null), ("Nine", true, (int?)9) }) {
            var paragraph = new OneNoteParagraph {
                List = new OneNoteListInfo { Ordered = true, Level = 0, Restart = restart, DisplayIndex = displayIndex }
            };
            paragraph.Runs.Add(new OneNoteTextRun { Text = text });
            page.DirectContent.Add(paragraph);
        }
        section.Pages.Add(page);

        string html = section.ConvertToHtmlWithEvidence().Value;
        Assert.Contains("<ol data-level=\"0\" start=\"4\"><li>Four</li><li>Five</li><li value=\"9\">Nine</li></ol>", html, StringComparison.Ordinal);

        OneNoteParagraph[] imported = Assert.Single(Assert.Single(HtmlConversionDocument.Parse(
                    html, HtmlLoadOptions.CreateTrustedProfile()).ConvertToOneNoteSectionWithEvidence().RequireValue().Pages).Outlines)
            .Children.OfType<OneNoteParagraph>().Where(item => item.List != null).ToArray();
        Assert.Equal(new int?[] { 4, null, 9 }, imported.Select(item => item.List?.DisplayIndex));
        Assert.Equal(new bool?[] { true, false, true }, imported.Select(item => item.List?.Restart));
    }

    [Fact]
    public void OneNoteSemanticHtmlRoundTripPreservesArgbAlpha() {
        var section = new OneNoteSection { Name = "Alpha" };
        var page = new OneNotePage { Title = "Page" };
        var paragraph = new OneNoteParagraph();
        paragraph.Runs.Add(new OneNoteTextRun {
            Text = "Styled",
            Style = {
                Color = OfficeColor.FromRgba(0x33, 0x66, 0x99, 0x80),
                HighlightColor = OfficeColor.FromRgba(0xFF, 0xF2, 0xCC, 0x40)
            }
        });
        paragraph.Runs.Add(new OneNoteTextRun {
            Text = "Transparent",
            Style = { Color = OfficeColor.FromRgba(0x33, 0x66, 0x99, 0x00) }
        });
        var table = new OneNoteTable();
        var row = new OneNoteTableRow();
        var cell = new OneNoteTableCell { ShadingColor = OfficeColor.FromRgba(0x11, 0x22, 0x33, 0xA0) };
        cell.Content.Add(new OneNoteParagraph { Runs = { new OneNoteTextRun { Text = "Cell" } } });
        row.Cells.Add(cell);
        table.Rows.Add(row);
        page.DirectContent.Add(paragraph);
        page.DirectContent.Add(table);
        section.Pages.Add(page);

        string html = section.ConvertToHtmlWithEvidence().Value;
        Assert.Contains("#33669980", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("#FFF2CC40", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("#112233A0", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("#33669900", html, StringComparison.OrdinalIgnoreCase);

        OneNoteSection imported = HtmlConversionDocument.Parse(
                html, HtmlLoadOptions.CreateTrustedProfile())
            .ConvertToOneNoteSectionWithEvidence()
            .RequireValue();
        OneNoteOutline outline = Assert.Single(Assert.Single(imported.Pages).Outlines);
        OneNoteTextRun run = Assert.Single(
            outline.Children.OfType<OneNoteParagraph>().SelectMany(item => item.Runs),
            item => item.Text == "Styled");
        OneNoteTableCell importedCell = Assert.Single(Assert.Single(
            outline.Children.OfType<OneNoteTable>().Single().Rows).Cells);

        Assert.Equal(OfficeColor.FromRgba(0x33, 0x66, 0x99, 0x80), run.Style.Color);
        Assert.Equal(OfficeColor.FromRgba(0xFF, 0xF2, 0xCC, 0x40), run.Style.HighlightColor);
        OneNoteTextRun transparent = Assert.Single(
            outline.Children.OfType<OneNoteParagraph>().SelectMany(item => item.Runs),
            item => item.Text == "Transparent");
        Assert.Equal(OfficeColor.FromRgba(0x33, 0x66, 0x99, 0x00), transparent.Style.Color);
        Assert.Equal(OfficeColor.FromRgba(0x11, 0x22, 0x33, 0xA0), importedCell.ShadingColor);
    }

    [Fact]
    public void OneNoteHtmlExportClosesParagraphBeforeRenderingChildBlocks() {
        var section = new OneNoteSection { Name = "Structure" };
        var page = new OneNotePage { Title = "Page" };
        var parent = new OneNoteParagraph();
        parent.Runs.Add(new OneNoteTextRun { Text = "Parent" });
        var child = new OneNoteParagraph();
        child.Runs.Add(new OneNoteTextRun { Text = "Child" });
        parent.Children.Add(child);
        page.DirectContent.Add(parent);
        section.Pages.Add(page);

        string html = section.ConvertToHtmlWithEvidence().Value;

        Assert.Contains("<p>Parent</p><p>Child</p>", html, StringComparison.Ordinal);
        Assert.DoesNotContain("<p>Parent<p>", html, StringComparison.Ordinal);
    }

    [Fact]
    public void OneNoteHtmlRoundTripReconstructsStructuredInlineMath() {
        var section = new OneNoteSection { Name = "Math" };
        var page = new OneNotePage { Title = "Page" };
        var paragraph = new OneNoteParagraph();
        OfficeIMO.Drawing.OfficeMathExpression expected = OfficeIMO.Drawing.OfficeMath.Fraction(
            OfficeIMO.Drawing.OfficeMath.Identifier("x"),
            OfficeIMO.Drawing.OfficeMath.Number("2"));
        paragraph.AddMath(expected);
        page.DirectContent.Add(paragraph);
        section.Pages.Add(page);

        string html = section.ConvertToHtmlWithEvidence().Value;
        HtmlToOneNoteSectionResult imported = HtmlConversionDocument.Parse(html).ConvertToOneNoteSectionWithEvidence();

        OneNoteTextRun run = Assert.Single(Assert.Single(imported.Value.Pages).Outlines
            .SelectMany(outline => outline.Children)
            .OfType<OneNoteParagraph>()
            .SelectMany(item => item.Runs), item => item.MathExpression != null);
        Assert.True(run.Style.IsMath);
        Assert.Equal(expected, run.MathExpression);
    }
}
