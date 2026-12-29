using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Html;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Html;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests;

public class HtmlOfficeAdaptersPowerPointTables {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PowerPointSemanticTableFontsFollowTheSourceAndTheDefaultStyles(bool styled) {
        using var presentation = PowerPointDocument.Create();
        presentation.ThemeLatinFonts("Source Major", "Source Minor");
        var slide = presentation.AddSlide();
        var table = slide.AddTable(1, 4, new PowerPointTableOptions { Left = OfficeLength.Points(20), Top = OfficeLength.Points(30), Width = OfficeLength.Points(480), Height = OfficeLength.Points(60) });
        table.StyleId = null;
        table.ApplyStyle(PowerPointTableStylePreset.Plain);
        string[] labels = { "Default", "Theme linked", "Explicit", "Master inherited" };
        const int drawing = OfficeXmlNamespaces.DrawingML;
        for (int column = 0; column < labels.Length; column++) {
            var cell = table.GetCell(0, column);
            cell.Text = labels[column];
            PowerPointTextRun run = cell.Runs[0];
            run.PropertiesElement.Remove();
            var element = run.Element;
            element.InsertBefore(element.CreateElement(drawing, "rPr"), element.FirstChild);
        }
        table.GetCell(0, 1).Runs[0].FontFamily = "+mj-lt";
        table.GetCell(0, 2).Runs[0].FontFamily = "Explicit Family";
        var master = PowerPointThemeScope.For(slide.PartRef).Master;
        const int pml = OfficeXmlNamespaces.PresentationML;
        var otherStyle = master.Root.Child(pml, "txStyles").Child(pml, "otherStyle");
        // Level 0 resolves the master's Level 1 and default paragraph properties and then those of the presentation
        // before the theme fallback.
        var presentationDefaults = presentation.PresentationPartRef.Root.Child(pml, "defaultTextStyle");
        foreach (var style in new[] { otherStyle, presentationDefaults }) {
            foreach (string level in new[] { "lvl1pPr", "defPPr" }) {
                var defaults = style.Child(drawing, level).Child(drawing, "defRPr");
                defaults.RemoveChildren(drawing, "latin");
                defaults.RemoveChildren(drawing, "ea");
                defaults.RemoveChildren(drawing, "cs");
            }
        }
        otherStyle.RemoveChildren(drawing, "lvl2pPr");
        var inherited = new A.Level2ParagraphProperties(new A.DefaultRunProperties(new A.LatinFont { Typeface = "Master Family" }));
        InsertFixtureMarkup(otherStyle.Tree!, otherStyle.Node, otherStyle.Child(drawing, "lvl3pPr").Node, inherited);
        master.MarkEdited();
        presentation.PresentationPartRef.MarkEdited();
        table.GetCell(0, 3).Paragraphs[0].Level = 1;

        string html = presentation.ToHtml(styled ? null : new PowerPointHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } });
        var parsed = HtmlConversionDocument.Parse(html);
        var computed = HtmlComputedStyleEngine.Compute(parsed);
        var cells = parsed.Document.QuerySelectorAll(".officeimo-slide td").ToArray();
        Assert.Equal(4, cells.Length);
        if (styled) {
            Assert.Equal(computed[parsed.Document.Body!].GetValue("font-family"), computed[cells[0]].GetValue("font-family"));
        } else {
            Assert.Empty(parsed.Document.Head!.QuerySelectorAll("style"));
            Assert.Contains("Source Minor", computed[cells[0]].GetValue("font-family"));
        }
        Assert.Null(cells[0].QuerySelector("[data-officeimo-powerpoint-font-family]"));
        string[] expectedFamilies = { "Source Major", "Explicit Family", "Master Family" };
        for (int column = 1; column < cells.Length; column++) {
            var run = Assert.Single(cells[column].QuerySelectorAll("[data-officeimo-powerpoint-run]"));
            Assert.Equal(expectedFamilies[column - 1], run.GetAttribute("data-officeimo-powerpoint-font-family"));
            Assert.Contains(expectedFamilies[column - 1], computed[run].GetValue("font-family"));
        }
        Assert.DoesNotContain("+mj-lt", html);
    }

    [Fact]
    public void PowerPointMasterInventoryIsCollapsedAndRetainsTemplateMetadata() {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        slide.AddTable(1, 1).GetCell(0, 0).Text = "Slide content";
        var inventory = PowerPointTemplate.Inspect(presentation);
        var html = HtmlConversionDocument.Parse(presentation.ToHtml());

        var details = Assert.Single(html.Document.QuerySelectorAll("details.officeimo-masters"));
        Assert.False(details.HasAttribute("open"));
        Assert.Equal("Presentation masters and layouts", details.QuerySelector("summary")!.TextContent);
        var masters = details.QuerySelectorAll("[data-officeimo-feature='slide-master']");
        Assert.NotEmpty(masters);
        Assert.Equal(inventory.Masters.Count, masters.Count);
        Assert.Equal(inventory.Masters.Sum(master => master.Layouts.Count),
            details.QuerySelectorAll("[data-officeimo-feature='slide-layout']").Count);
        Assert.Contains("Slide content", html.Document.QuerySelector(".officeimo-slide")!.TextContent);
        Assert.Null(details.QuerySelector(".officeimo-slide"));
    }

    [Fact]
    public void PowerPointHtml_ImportsRoleTableAsEditableGrid() {
        const string html = """
            <main>
              <h1>Water service levels</h1>
              <div role="table" aria-label="Service levels">
                <div role="rowgroup">
                  <div role="row"><div role="columnheader">Term</div><div role="columnheader">Definition</div></div>
                  <div role="row"><div role="cell">Basic water service level</div><div role="cell">Collection time is at most 30 minutes.</div></div>
                </div>
              </div>
            </main>
            """;

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html)
            .ConvertToPowerPointWithEvidence(new HtmlPowerPointExportOptions { Mode = HtmlImportMode.Generic });
        using PowerPointDocument presentation = result.RequireValue();
        PowerPointTable table = Assert.Single(presentation.Slides.SelectMany(slide => slide.Tables));
        Assert.Equal(presentation.SlideSize.Width.ToPoints() - 128D, table.Width.ToPoints(), 3);
        Assert.Equal("Term", table.GetCell(0, 0).Text);
        Assert.Equal("Definition", table.GetCell(0, 1).Text);
        Assert.Equal("Basic water service level", table.GetCell(1, 0).Text);
        Assert.Equal("Collection time is at most 30 minutes.", table.GetCell(1, 1).Text);
    }

    [Fact]
    public void PowerPointHtml_KeepsTallGenericRoleTableRowsVisible() {
        const string html = """
            <main>
              <p>Introductory text before the definitions.</p>
              <div role="table">
                <div role="row"><div role="columnheader">Term</div><div role="columnheader">Definition</div></div>
                <div role="row"><div role="cell">Safely managed</div><div role="cell">Drinking water from an improved source accessible on premises, available when needed, and free from fecal and priority chemical contamination.</div></div>
                <div role="row"><div role="cell">Basic</div><div role="cell">Drinking water from an improved source, provided collection time is not more than 30 minutes round trip, including getting in line and waiting.</div></div>
                <div role="row"><div role="cell">Limited</div><div role="cell">Drinking water from an improved source with collection time exceeding 30 minutes round trip, including getting in line and waiting.</div></div>
                <div role="row"><div role="cell">Unimproved</div><div role="cell">Drinking water from an unprotected dug well or unprotected spring.</div></div>
                <div role="row"><div role="cell">Surface water</div><div role="cell">Drinking water directly from a river, dam, lake, pond, stream, canal, or irrigation canal.</div></div>
              </div>
            </main>
            """;

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html)
            .ConvertToPowerPointWithEvidence(new HtmlPowerPointExportOptions { Mode = HtmlImportMode.Generic });
        using PowerPointDocument presentation = result.RequireValue();
        PowerPointTable[] tables = presentation.Slides.SelectMany(slide => slide.Tables).ToArray();
        Assert.NotEmpty(tables);
        Assert.All(tables, table => {
            Assert.Equal("Term", table.GetCell(0, 0).Text);
            Assert.Equal("Definition", table.GetCell(0, 1).Text);
            Assert.True(table.Top.ToPoints() >= 30D);
            Assert.True(table.Top.ToPoints() + table.Height.ToPoints() <= presentation.SlideSize.Height.ToPoints() - 30D);
        });
        Assert.Equal(new[] { "Safely managed", "Basic", "Limited", "Unimproved", "Surface water" },
            tables.SelectMany(table => Enumerable.Range(1, table.RowCount - 1).Select(row => table.GetCell(row, 0).Text)));
    }

    [Fact]
    public void PowerPointHtml_SizesUnevenRowsAndAuthoredWidthForGenericTable() {
        string definition = string.Join(" ", Enumerable.Repeat("A longer explanation wraps within a narrow cell.", 4));
        string html = "<div role='table' data-officeimo-width='300'>"
            + "<div role='row'><div role='cell'>Short</div><div role='cell'>Value</div></div>"
            + "<div role='row'><div role='cell'>Long</div><div role='cell'>" + definition + "</div></div></div>";

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html)
            .ConvertToPowerPointWithEvidence(new HtmlPowerPointExportOptions { Mode = HtmlImportMode.Generic });
        using PowerPointDocument presentation = result.RequireValue();
        PowerPointTable table = Assert.Single(presentation.Slides.SelectMany(slide => slide.Tables));

        Assert.Equal(300D, table.Width.ToPoints(), 3);
        Assert.True((table.GetRowHeight(1)).ToPoints() > (table.GetRowHeight(0)).ToPoints());
        Assert.True(table.Top.ToPoints() + (table.GetRowHeight(0)).ToPoints() + (table.GetRowHeight(1)).ToPoints()
            <= presentation.SlideSize.Height.ToPoints() - 30D);
        Assert.Equal(definition, table.GetCell(1, 1).Text);
    }

    [Fact]
    public void PowerPointHtml_MeasuresLargeStyledTableRunsBeforePlacingRows() {
        string text = string.Join(" ", Enumerable.Repeat("Large styled cell text wraps across the table.", 3));
        string plainHtml = "<table><tr><td>Label</td><td>" + text + "</td></tr></table>";
        string styledHtml = "<table><tr><td>Label</td><td><span style='font-size:36px'>"
            + text + "</span></td></tr></table>";

        using PowerPointDocument plain = OfficeIMO.Html.HtmlConversionDocument.Parse(plainHtml)
            .ConvertToPowerPointWithEvidence(new HtmlPowerPointExportOptions { Mode = HtmlImportMode.Generic }).RequireValue();
        using PowerPointDocument styled = OfficeIMO.Html.HtmlConversionDocument.Parse(styledHtml)
            .ConvertToPowerPointWithEvidence(new HtmlPowerPointExportOptions { Mode = HtmlImportMode.Generic }).RequireValue();
        PowerPointTable plainTable = Assert.Single(plain.Slides.SelectMany(slide => slide.Tables));
        PowerPointTable styledTable = Assert.Single(styled.Slides.SelectMany(slide => slide.Tables));

        Assert.True((styledTable.GetRowHeight(0)).ToPoints() > (plainTable.GetRowHeight(0)).ToPoints());
        Assert.True(styledTable.GetCell(0, 1).Runs[0].FontSize?.ToPoints() >= 27D);
    }

    [Fact]
    public void PowerPointHtml_PaginatesTallTableAsEditableRowGroups() {
        string rows = string.Concat(Enumerable.Range(0, 15).Select(index =>
            "<div role='row'><div role='cell'>Term " + index + "</div><div role='cell'>"
            + string.Join(" ", Enumerable.Repeat("A long but editable definition.", 4)) + "</div></div>"));
        string html = "<div role='table'>" + rows + "</div>";

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html)
            .ConvertToPowerPointWithEvidence(new HtmlPowerPointExportOptions { Mode = HtmlImportMode.Generic });
        using PowerPointDocument presentation = result.RequireValue();

        PowerPointTable[] tables = presentation.Slides.SelectMany(slide => slide.Tables).ToArray();
        Assert.InRange(tables.Length, 2, 15);
        Assert.Equal(15, tables.Sum(table => table.RowCount));
        Assert.Equal("Term 14", tables.Last().GetCell(tables.Last().RowCount - 1, 0).Text);
        Assert.Contains(result.Report.NativeDiagnostics, diagnostic =>
            diagnostic.Code == HtmlConversionDiagnosticCodes.ContentApproximated
            && diagnostic.Detail?.Contains("projection=paginatedNativeTable", StringComparison.Ordinal) == true);
        Assert.All(tables, table =>
            Assert.True(table.Top.ToPoints() + table.Height.ToPoints() <= presentation.SlideSize.Height.ToPoints() - 30D));
    }

    [Fact]
    public void PowerPointHtml_KeepsTallCaptionAndRepeatsNativeTableHeader() {
        string rows = string.Concat(Enumerable.Range(1, 15).Select(index =>
            $"<tr><td>Contaminant {index}</td><td>{index} mg/L</td></tr>"));
        string html = "<table><caption>List of National Secondary Drinking Water Regulations</caption>"
            + "<thead><tr><th>Contaminant</th><th>Secondary Standard</th></tr></thead>"
            + "<tbody>" + rows + "</tbody></table>";

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html)
            .ConvertToPowerPointWithEvidence(new HtmlPowerPointExportOptions { Mode = HtmlImportMode.Generic });
        using PowerPointDocument presentation = result.RequireValue();
        PowerPointSlide[] tableSlides = presentation.Slides.Where(slide => slide.Tables.Any()).ToArray();
        Assert.InRange(tableSlides.Length, 2, 5);
        Assert.Contains(tableSlides[0].TextBoxes, box =>
            box.Text == "List of National Secondary Drinking Water Regulations");
        Assert.Equal(16, tableSlides.Sum(slide => slide.Tables.Single().RowCount) - tableSlides.Length + 1);
        Assert.All(tableSlides, slide => {
            PowerPointTable table = Assert.Single(slide.Tables);
            Assert.Equal("Contaminant", table.GetCell(0, 0).Text);
            Assert.Equal("Secondary Standard", table.GetCell(0, 1).Text);
            Assert.True(table.Top.ToPoints() + table.Height.ToPoints() <= presentation.SlideSize.Height.ToPoints() - 30D);
        });
        PowerPointTable lastTable = tableSlides.Last().Tables.Single();
        Assert.Equal("Contaminant 15", lastTable.GetCell(lastTable.RowCount - 1, 0).Text);

        using var stream = new MemoryStream();
        presentation.Save(stream);
        using PowerPointDocument reopened = PowerPointDocument.Load(new MemoryStream(stream.ToArray()));
        Assert.Equal(tableSlides.Length, reopened.Slides.Sum(slide => slide.Tables.Count()));
        PowerPointTable reopenedLast = reopened.Slides.Last(slide => slide.Tables.Any()).Tables.Single();
        Assert.Equal("Contaminant 15", reopenedLast.GetCell(reopenedLast.RowCount - 1, 0).Text);
    }

    [Fact]
    public void PowerPointHtml_TableLimitOmitsRemainingRowsWithoutDroppingLaterContent() {
        string rows = string.Concat(Enumerable.Range(1, 20).Select(index =>
            $"<tr><td>Term {index}</td><td>Standard {index}</td></tr>"));
        string html = "<table><tr><th>Term</th><th>Standard</th></tr>" + rows
            + "</table><p>Content after the limited table</p>";
        HtmlImportLimits limits = new HtmlImportLimits();
        limits.MaxTables = 1;

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html)
            .ConvertToPowerPointWithEvidence(new HtmlPowerPointExportOptions { Mode = HtmlImportMode.Generic, Limits = limits });
        using PowerPointDocument presentation = result.RequireValue();

        Assert.Single(presentation.Slides.SelectMany(slide => slide.Tables));
        Assert.Contains(presentation.Slides.SelectMany(slide => slide.TextBoxes), box =>
            box.Text == "Content after the limited table");
        Assert.Contains(result.Report.NativeDiagnostics, diagnostic =>
            diagnostic.Code == HtmlConversionDiagnosticCodes.TargetLimitExceeded
            && diagnostic.Detail?.Contains("firstOmittedRow=", StringComparison.Ordinal) == true);
    }

    [Fact]
    public void PowerPointHtml_TableLimitDoesNotAppendAnEmptyContinuationSlide() {
        string rows = string.Concat(Enumerable.Range(1, 20).Select(index =>
            $"<tr><td>Term {index}</td><td>Standard {index}</td></tr>"));
        HtmlImportLimits limits = new HtmlImportLimits();
        limits.MaxTables = 1;

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(
                "<table><tr><th>Term</th><th>Standard</th></tr>" + rows + "</table>")
            .ConvertToPowerPointWithEvidence(new HtmlPowerPointExportOptions { Mode = HtmlImportMode.Generic, Limits = limits });
        using PowerPointDocument presentation = result.RequireValue();

        Assert.Single(presentation.Slides);
        Assert.Single(presentation.Slides[0].Tables);
        Assert.Contains(result.Report.NativeDiagnostics, diagnostic =>
            diagnostic.Code == HtmlConversionDiagnosticCodes.TargetLimitExceeded
            && diagnostic.Detail?.Contains("firstOmittedRow=", StringComparison.Ordinal) == true);
    }

    [Fact]
    public void PowerPointHtml_PagedTablesKeepColumnSpansAndLinkedCellRuns() {
        string rows = string.Concat(Enumerable.Range(1, 20).Select(index =>
            index == 20
                ? "<tr><td>Term 20</td><td><a href='https://example.test/standard'>Final standard</a></td></tr>"
                : $"<tr><td>Term {index}</td><td>Standard {index}</td></tr>"));
        string html = "<table><tr><th colspan='2'>Standards</th></tr>" + rows + "</table>";

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html)
            .ConvertToPowerPointWithEvidence(new HtmlPowerPointExportOptions { Mode = HtmlImportMode.Generic });
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = result.RequireValue()) presentation.Save(stream);
        using PowerPointDocument reopened = PowerPointDocument.Load(new MemoryStream(stream.ToArray()));
        PowerPointTable[] tables = reopened.Slides.SelectMany(slide => slide.Tables).ToArray();

        Assert.True(tables.Length > 1);
        Assert.All(tables, table => Assert.Equal((1, 2), table.GetCell(0, 0).Merge));
        PowerPointTable lastTable = tables.Last();
        Assert.Equal("Term 20", lastTable.GetCell(lastTable.RowCount - 1, 0).Text);
        Assert.Contains(lastTable.GetCell(lastTable.RowCount - 1, 1).Runs, run =>
            run.Text == "Final standard" && run.Hyperlink?.OriginalString == "https://example.test/standard");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PowerPointHtml_DoesNotStrandTableHeaderBeforeFirstDataRow(bool includeCaption) {
        string longValue = string.Join(" ", Enumerable.Repeat("Long description that wraps within the table cell.", 6));
        string rows = "<tr><td>First data row</td><td>" + longValue + "</td></tr>"
            + string.Concat(Enumerable.Range(2, 14).Select(index =>
                $"<tr><td>Term {index}</td><td>Standard {index}</td></tr>"));
        string caption = includeCaption ? "<caption>Water quality standards</caption>" : string.Empty;
        string html = "<p data-officeimo-height='320'>Prior content</p><table>" + caption
            + "<tr><th>Term</th><th>Standard</th></tr>" + rows + "</table>";

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html)
            .ConvertToPowerPointWithEvidence(new HtmlPowerPointExportOptions { Mode = HtmlImportMode.Generic });
        using PowerPointDocument presentation = result.RequireValue();
        PowerPointSlide firstTableSlide = presentation.Slides.First(slide => slide.Tables.Any());
        PowerPointTable firstTable = Assert.Single(firstTableSlide.Tables);

        Assert.True(firstTable.RowCount >= 2);
        Assert.Equal("Term", firstTable.GetCell(0, 0).Text);
        Assert.Equal("First data row", firstTable.GetCell(1, 0).Text);
        if (includeCaption) {
            Assert.Contains(firstTableSlide.TextBoxes, box => box.Text == "Water quality standards");
        }
    }

    [Fact]
    public void PowerPointHtml_PreservesRoleTableSpansAndLaterCells() {
        const string html = """
            <div role="table" aria-label="Spanned levels">
              <div role="row"><div role="columnheader" aria-colspan="2">Service</div><div role="columnheader">Definition</div></div>
              <div role="row"><div role="cell" aria-rowspan="2">Basic</div><div role="cell">30 minutes</div><div role="cell">Improved source</div></div>
              <div role="row"><div role="cell">Limited</div><div role="cell">Over 30 minutes</div></div>
            </div>
            """;

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html)
            .ConvertToPowerPointWithEvidence(new HtmlPowerPointExportOptions { Mode = HtmlImportMode.Generic });
        using PowerPointDocument presentation = result.RequireValue();
        PowerPointTable table = Assert.Single(presentation.Slides.SelectMany(slide => slide.Tables));
        Assert.Equal(2, result.MergedRanges);
        Assert.Equal((1, 2), table.GetCell(0, 0).Merge);
        Assert.Equal((2, 1), table.GetCell(1, 0).Merge);
        Assert.Equal("Definition", table.GetCell(0, 2).Text);
        Assert.Equal("Limited", table.GetCell(2, 1).Text);
        Assert.Equal("Over 30 minutes", table.GetCell(2, 2).Text);
    }

    [Fact]
    public void PowerPointHtml_RoundTripsMergedTableCells() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointTable table = slide.AddTable(3, 3, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(70), Top = global::OfficeIMO.OfficeLength.Points(90), Width = global::OfficeIMO.OfficeLength.Points(360), Height = global::OfficeIMO.OfficeLength.Points(150) });
        table.GetCell(0, 0).Text = "Merged heading";
        table.GetCell(2, 0).Text = "Tail";
        table.MergeCells(0, 0, 1, 1);
        table.MergeCells(2, 1, 2, 2);

        string html = presentation.ToHtml();
        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;
        PowerPointTable importedTable = Assert.Single(Assert.Single(imported.Slides).Tables);

        var parsed = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html);
        Assert.NotNull(parsed.QuerySelector("td[rowspan='2'][colspan='2']"));
        Assert.Contains("Merged heading", html, StringComparison.Ordinal);
        Assert.NotNull(parsed.QuerySelector("td[colspan='2']:not([rowspan])"));
        Assert.Equal(2, result.MergedRanges);
        Assert.Equal((2, 2), importedTable.GetCell(0, 0).Merge);
        Assert.True(importedTable.GetCell(0, 1).IsMergedCell);
        Assert.Equal((1, 2), importedTable.GetCell(2, 1).Merge);
        Assert.Empty(result.Report.Diagnostics);
    }

    [Fact]
    public void PowerPointHtml_ImportsGenericSpansAndDataAttributeGeometry() {
        const string html = """
            <section class="officeimo-slide">
              <table data-officeimo-left="123" data-officeimo-top="234" data-officeimo-width="345" data-officeimo-height="156">
                <tbody>
                  <tr><th rowspan="2" colspan="2">Group</th><th>Value</th></tr>
                  <tr><td>42</td></tr>
                </tbody>
              </table>
            </section>
            """;

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument presentation = result.Value;
        PowerPointTable table = Assert.Single(Assert.Single(presentation.Slides).Tables);

        Assert.Equal(1, result.MergedRanges);
        Assert.Equal((2, 2), table.GetCell(0, 0).Merge);
        Assert.Equal("42", table.GetCell(1, 2).Text);
        Assert.Equal(123D, table.Left.ToPoints(), 3);
        Assert.Equal(234D, table.Top.ToPoints(), 3);
        Assert.Equal(345D, table.Width.ToPoints(), 3);
        Assert.Equal(156D, table.Height.ToPoints(), 3);
        Assert.Empty(result.Report.Diagnostics);
    }

    [Fact]
    public void PowerPointHtml_TableCellLimitRejectsOversizedSpanWithoutAllocation() {
        const string html = """
            <section class="officeimo-slide">
              <table><tr><td rowspan="50000" colspan="50000">Value</td></tr></table>
            </section>
            """;

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence(new HtmlPowerPointExportOptions { Limits = { MaxTableCells = 4 } });
        using PowerPointDocument presentation = result.Value;

        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.TargetLimitExceeded);
        Assert.Equal((1, 1), Assert.Single(Assert.Single(presentation.Slides).Tables).GetCell(0, 0).Merge);
    }

    [Fact]
    public void PowerPointHtml_SemanticFormattingUsesTheBoundedNativeTableGrid() {
        const string html = """
            <table>
              <tr><td>First</td><td colspan="999999999999"><strong>Second</strong></td></tr>
            </table>
            """;

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence(
            new HtmlPowerPointExportOptions { Mode = HtmlImportMode.Generic, Limits = { MaxTableCells = 4 } });
        using PowerPointDocument presentation = result.Value;
        PowerPointTable table = Assert.Single(Assert.Single(presentation.Slides).Tables);

        Assert.Equal("First", table.GetCell(0, 0).Text);
        Assert.Equal("Second", table.GetCell(0, 1).Text);
        Assert.True(table.GetCell(0, 1).Runs[0].Bold);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.TableSpanInvalid);
    }

    [Fact]
    public void PowerPointHtml_ExportsApplicableNativeTableStyleTypography() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        const string styleId = "{9A53DA13-207B-4877-931D-000000000240}";
        var stylesPart = presentation.EnsureTableStylesPart();
        var styles = stylesPart.Root;
        styles.RemoveChildren(OfficeXmlNamespaces.DrawingML, "tblStyle");
        InsertFixtureMarkup(styles.Tree!, styles.Node, OfficeXmlTree.NoNode, new A.TableStyleEntry(
            $@"<a:tblStyle xmlns:a=""http://schemas.openxmlformats.org/drawingml/2006/main"" styleId=""{styleId}"" styleName=""HTML typography"">
  <a:wholeTbl><a:tcTxStyle i=""on""><a:font><a:latin typeface=""Consolas"" /></a:font><a:srgbClr val=""112233"" /></a:tcTxStyle></a:wholeTbl>
  <a:firstRow><a:tcTxStyle b=""on""><a:font><a:latin typeface=""Arial"" /></a:font><a:srgbClr val=""AABBCC"" /></a:tcTxStyle></a:firstRow>
</a:tblStyle>"));
        stylesPart.MarkEdited();

        PowerPointTable table = slide.AddTable(2, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(30), Width = global::OfficeIMO.OfficeLength.Points(220), Height = global::OfficeIMO.OfficeLength.Points(100) });
        table.StyleId = styleId;
        table.FirstRow = true;
        table.GetCell(0, 0).Text = "Header";
        table.GetCell(1, 0).Text = "Body";

        using var source = new MemoryStream(presentation.ToBytes(), writable: false);
        using PowerPointDocument readOnly = PowerPointDocument.Load(source,
            new PowerPointLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
        byte[] sourceTable = readOnly.Slides[0].Tables.Single().TableNode.OuterXml();
        var stylesPartAfterLoad = readOnly.PresentationPartRef.RelatedPart(PowerPointDocument.TableStylesRelationshipType);
        byte[] sourceStyles = stylesPartAfterLoad.Root.OuterXml();
        string html = readOnly.ToHtml();

        Assert.Contains("font-weight:700", html, StringComparison.Ordinal);
        Assert.Contains("font-family:&#39;Arial&#39;", html, StringComparison.Ordinal);
        Assert.Contains("color:#AABBCC", html, StringComparison.Ordinal);
        Assert.Contains("font-style:italic", html, StringComparison.Ordinal);
        Assert.Contains("font-family:&#39;Consolas&#39;", html, StringComparison.Ordinal);
        Assert.Contains("color:#112233", html, StringComparison.Ordinal);
        Assert.Equal(sourceTable, readOnly.Slides[0].Tables.Single().TableNode.OuterXml());
        Assert.Equal(sourceStyles, stylesPartAfterLoad.Root.OuterXml());
    }

    [Fact]
    public void PowerPointHtml_VisualReviewKeepsLargeReadOnlyTablesWithoutAStylePart() {
        using var presentation = PowerPointDocument.Create();
        presentation.ThemeColor(OfficeColorRole.Accent1, OfficeColor.Parse("123456"));
        presentation.ThemeColor(OfficeColorRole.Background, OfficeColor.Parse("FFFFFF"));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointTable table = slide.AddTable(2, 1, new PowerPointTableOptions { Left = OfficeLength.Points(20), Top = OfficeLength.Points(30), Width = OfficeLength.Points(220), Height = OfficeLength.Points(100) });
        table.StyleId = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";
        table.FirstRow = true;
        table.BandedRows = false;
        table.GetCell(0, 0).Text = "Header";
        table.GetCell(1, 0).Text = "Body";
        var template = table.TableNode.Children(OfficeXmlNamespaces.DrawingML, "tr").Last();
        // The snapshot skips this table; its HTML metadata must still read the source style.
        for (int row = 2; row < 4097; row++) table.TableNode.Append(template.Clone());
        table.GetCell(4096, 0).NoFill = true;
        RemoveFixtureTableStyles(presentation);
        byte[] package = presentation.ToBytes();

        using var source = new MemoryStream(package, writable: false);
        using PowerPointDocument readOnly = PowerPointDocument.Load(source,
            new PowerPointLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
        var readOnlyPart = readOnly.PresentationPartRef;
        Assert.True(readOnlyPart.RelatedPart(PowerPointDocument.TableStylesRelationshipType).IsNone);
        byte[] sourceTable = readOnly.Slides[0].Tables.Single().TableNode.OuterXml();
        string[] sourceRelationships = readOnlyPart.InternalRelationships().Select(part => part.Id).OrderBy(id => id).ToArray();

        string html = readOnly.ToHtml(new PowerPointHtmlExportOptions { ExportProfile = PowerPointHtmlExportProfile.VisualReview, Style = OfficeIMO.OfficeHtmlStyle.Report }, out OfficeConversionReport report);

        var parsed = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html);
        var cells = parsed.QuerySelectorAll("td");
        Assert.Equal(4097, cells.Length);
        Assert.Equal("Header", cells[0].TextContent);
        Assert.Contains("background-color:#123456", cells[0].GetAttribute("style"));
        Assert.Contains("border-bottom:3pt solid #FFFFFF", cells[0].GetAttribute("style")!, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("background-color:#00000000", cells[cells.Length - 1].GetAttribute("style"));
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Message.Contains("4097 rows", StringComparison.Ordinal));
        Assert.True(readOnlyPart.RelatedPart(PowerPointDocument.TableStylesRelationshipType).IsNone);
        Assert.Equal(sourceTable, readOnly.Slides[0].Tables.Single().TableNode.OuterXml());
        Assert.Equal(sourceRelationships, readOnlyPart.InternalRelationships().Select(part => part.Id).OrderBy(id => id).ToArray());
        Assert.Equal(package, source.ToArray());
    }

    internal static void InsertFixtureMarkup(OfficeXmlTree tree, int parent, int before, DocumentFormat.OpenXml.OpenXmlElement element) {
        byte[] markup = Encoding.UTF8.GetBytes(element.OuterXml);
        OfficeXmlTree source = OfficeXmlTree.Parse(markup, markup.Length, tree.Namespaces);
        tree.InsertBefore(parent, tree.ImportFragment(source, source.Root), before);
    }

    internal static void RemoveFixtureTableStyles(PowerPointDocument presentation) {
        var part = presentation.PresentationPartRef;
        string id = Assert.Single(part.InternalRelationships(PowerPointDocument.TableStylesRelationshipType)).Id;
        part.RemoveRelationshipIfUnused(id, default, deleteDetachedGraph: true);
    }
}
