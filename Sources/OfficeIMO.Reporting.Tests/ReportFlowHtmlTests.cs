using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed class ReportFlowHtmlTests {
    [Theory]
    [InlineData(ReportOutputs.FlowHtml, 0)]
    [InlineData(ReportOutputs.FlowHtml | ReportOutputs.Pdf, 1)]
    public void NestedRdlTablesKeepTheEvaluatedEnclosingScope(ReportOutputs outputs, int pageCount) {
        string fixture = File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "Fixtures", "RegionalSales.rdlc"));
        fixture = fixture.Replace("</Fields>",
            "<Field Name=\"InternalNote\"><DataField>InternalNote</DataField></Field></Fields>");
        using var source = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(fixture));
        using var records = new DataTable();
        records.Columns.Add("Region", typeof(string));
        records.Columns.Add("Amount", typeof(decimal));
        records.Columns.Add("InternalNote", typeof(string));
        records.Rows.Add("North", 10m, "unplaced");
        records.Rows.Add("South", 7.5m, "unplaced");
        records.Rows.Add("North", 27.5m, "unplaced");
        var result = RdlReport.Load(source).Compile(outputs).Prepare(new ReportRunOptions {
            Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Sales"] = records }
        }).Run();

        using var stream = new MemoryStream();
        var conversion = result.SaveAsFlowHtml(stream);
        Assert.True(stream.CanWrite);
        Assert.Equal(pageCount, result.PageCount);
        Assert.True(conversion.HasLoss);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "REPORT_FLOW_LAYOUT");
        stream.Position = 0;
        XElement report = XDocument.Load(stream).Root!.Element("body")!.Element("main")!;
        XElement mainTable = Assert.Single(report.Descendants("table"), table => (string?)table.Attribute("aria-label") == "Regional");
        XElement[] rows = mainTable.Element("tbody")!.Elements("tr").ToArray();
        Assert.Equal(new[] { "North", "37.5", "South", "7.5" }, rows.Select(row => row.Element("td")!.Value));
        Assert.Equal(new[] { "37.5", "7.5" }, mainTable.Descendants("table").Select(table => table.Value));
        Assert.Contains("Grand total 45.0", report.Value);
        Assert.DoesNotContain("unplaced", report.Value);
    }

    [Theory]
    [InlineData(false, 0)]
    [InlineData(true, 2)]
    public void FlowKeepsAuthoredGroupsAndOmitsPageFieldsWithoutReevaluatingDetail(bool paginate, int expectedPages) {
        using var rows = new DataTable();
        rows.Columns.Add("Region", typeof(string));
        rows.Columns.Add("Amount", typeof(decimal));
        rows.Rows.Add("South", DBNull.Value);
        rows.Rows.Add("Discarded", 200m);
        rows.Rows.Add("North", 1.5m);
        var records = new ReportRecordExecution((row, _, _) => (string)row["Region"] != "Discarded",
            new ReportRecordGroup("Region", StringComparer.Ordinal), new[] {
                new ReportRecordSummary(1, "Amount", true), new ReportRecordSummary(2, "Amount", false)
            });
        var dataset = new ReportDataset("Sales", new Dictionary<string, string> {
            ["Region"] = "Region", ["Amount"] = "Amount"
        }, Execution: records);
        var detail = new Expression("Amount", scope => ReportScope.Field(scope.Rows[0], "Amount"));
        var pageNumber = new Expression("Page", scope => $"Page {scope.PageNumber} of {scope.PageCount}", dependsOnPage: true);
        var footer = new ReportPositionedBandItem(new ReportRectangle(0, 0, 190, 10), new[] {
            new ReportTextItem(new ReportRectangle(0, 0, 130, 10),
                new[] { new Expression("Footer", _ => "Printed 12/04/2026"), new Expression("Separator", _ => " "), pageNumber },
                8, flowRunCount: 1)
        });
        var group = new ReportPositionedGroupItem("Sales",
            new[] { Band(new Expression("Region", scope => scope.GroupKey)) },
            Band(detail, "Amount"),
            new[] { Band(new Expression("Subtotal", scope => string.Format(scope.Culture, "Subtotal {0}", scope.GroupSummary(1)))) },
            betweenGroups: ReportPageBreak.BeforeBand);
        var pageBands = new ReportPageBands(new[] { Band(new Expression("Title", _ => "<Report>")) },
            new[] { Band(new Expression("Repeat", _ => "Repeated header")) },
            new[] { footer, Band(new Expression("Footer", _ => "Footer note")) },
            RequiresPageScope: true, FooterRequiresPageCount: true);
        var total = Band(new Expression("Total", scope => string.Format(scope.Culture, "Total {0}", scope.RecordSummary("Sales", 2)))).AtDesignTop(30);
        var section = new ReportSection(200, 80, 5, 5, 5, 5, 40, new ReportItem[] { group, total }, pageBands);
        var output = ReportOutputs.FlowHtml | (paginate ? ReportOutputs.Pdf : 0);
        var result = new ReportDefinition("Groups", new[] { dataset }, new[] { section }, CultureInfo.InvariantCulture)
            .Compile(output).Prepare(new ReportRunOptions { MaxPages = paginate ? 2 : 1, Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Sales"] = rows } }).Run();

        using var stream = new MemoryStream();
        var conversion = result.SaveAsFlowHtml(stream);
        Assert.Equal(expectedPages, result.PageCount);
        Assert.Equal(2, detail.Evaluations);
        Assert.Equal(expectedPages, pageNumber.Evaluations);
        stream.Position = 0;
        XElement document = XDocument.Load(stream).Root!.Element("body")!;
        XElement content = document.Element("main")!;
        Assert.Equal(new[] { "<Report>", "North", "1.5", "Subtotal 1.5", "South", "", "Subtotal 0", "Total 1.5", "Printed 12/04/2026", "Footer note" },
            content.Descendants().Where(text => text.Name == "p" || text.Name == "dd").Select(text => text.Value));
        Assert.Equal(new[] { "Amount", "Amount" }, content.Descendants("dt").Select(label => label.Value));
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "REPORT_FLOW_PAGE_FIELDS"
            && diagnostic.Location == "Section 1" && diagnostic.LossKind == OfficeConversionLossKind.Omission);
        Assert.Contains(document.Element("aside")!.Descendants("li"), item => (string?)item.Attribute("data-code") == "REPORT_FLOW_PAGE_FIELDS");
    }

    [Fact]
    public void FooterOnlyGroupsKeepTheirAuthoredPageBreak() {
        using var rows = new DataTable();
        rows.Columns.Add("Region", typeof(string));
        rows.Rows.Add("South");
        rows.Rows.Add("North");
        var records = new ReportRecordExecution(null, new ReportRecordGroup("Region", StringComparer.Ordinal), []);
        var dataset = new ReportDataset("Sales", new Dictionary<string, string> { ["Region"] = "Region" }, Execution: records);
        var suppressed = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 10), [],
            suppressedByDefault: true);
        var group = new ReportPositionedGroupItem("Sales", [], [suppressed, suppressed],
            [suppressed, Band(new Expression("Region", scope => scope.GroupKey))], ReportPageBreak.BeforeBand);
        var section = new ReportSection(200, 80, 5, 5, 5, 5, group.Rectangle.Height, [group]);
        var output = new ReportDefinition("Groups", [dataset], [section], CultureInfo.InvariantCulture)
            .Compile(ReportOutputs.Pdf).Prepare(new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Sales"] = rows } }).Run();

        Assert.Collection(output.Pages,
            page => Assert.Equal("North", Assert.IsType<PlacedReportText>(Assert.Single(page.Items)).Value),
            page => Assert.Equal("South", Assert.IsType<PlacedReportText>(Assert.Single(page.Items)).Value));
    }

    [Fact]
    public void InvalidLaterPicturePreservesAnExistingFlowDocument() {
        var text = Band(new Expression("Caption", _ => "Caption"));
        var image = new ReportImageItem(new ReportRectangle(0, 0, 10, 10), new byte[] { 137, 80, 78, 71 });
        var sections = new[] {
            new ReportSection(200, 80, 5, 5, 5, 5, 10, new[] { text }),
            new ReportSection(200, 80, 5, 5, 5, 5, 10, new[] { image })
        };
        var result = new ReportDefinition("Images", Array.Empty<ReportDataset>(), sections, CultureInfo.InvariantCulture)
            .Compile(ReportOutputs.FlowHtml).Prepare(new ReportRunOptions()).Run();
        string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))).FullName;
        try {
            string path = Path.Combine(directory, "report.html");
            File.WriteAllText(path, "Existing report");
            var error = Assert.Throws<ReportException>(() => result.SaveAsFlowHtml(path));
            Assert.Equal("REPORT_FLOW_IMAGE", error.Code);
            Assert.Equal("Section 2", error.Location);
            Assert.Equal("Existing report", File.ReadAllText(path));
            Assert.Equal(path, Assert.Single(Directory.GetFiles(directory)));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void FlowKeepsEvaluatedHighlightColorsAndOmitsMaskedText() {
        var amount = new ReportTextItem(new ReportRectangle(0, 0, 70, 10), new[] { new Expression("Amount", _ => "-42") },
            8, applyAppearance: (_, appearance) => appearance with { TextRgb = 0xff0000, BackgroundRgb = 0xffffcc });
        var masked = new ReportTextItem(new ReportRectangle(90, 0, 70, 10), new[] { new Expression("Private", _ => "Masked amount") },
            8, applyAppearance: (_, appearance) => appearance with { TextRgb = 0xffffff, BackgroundRgb = 0xffffff }, flowLabel: "Balance");
        var band = new ReportPositionedBandItem(new ReportRectangle(0, 0, 190, 10), new[] { amount, masked });
        var result = Definition(band).Compile(ReportOutputs.FlowHtml).Prepare(new ReportRunOptions()).Run();
        using var stream = new MemoryStream();
        var conversion = result.SaveAsFlowHtml(stream);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "REPORT_FLOW_MASKED_TEXT");
        stream.Position = 0;
        XElement content = XDocument.Load(stream).Root!.Element("body")!.Element("main")!;
        XElement value = Assert.Single(content.Descendants("p"));
        Assert.Equal("-42", value.Value);
        Assert.Equal("color:#FF0000;background-color:#FFFFCC;", (string?)value.Attribute("style"));
        Assert.DoesNotContain("Masked amount", content.Value);
        Assert.Equal("Balance", Assert.Single(content.Descendants("dt")).Value);
    }

    [Fact]
    public void RepeatedPicturesAreChargedToTheFlowWorkBudget() {
        byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
        using var rows = new DataTable();
        rows.Columns.Add("Id", typeof(int));
        rows.Rows.Add(1);
        var dataset = new ReportDataset("Pictures", new Dictionary<string, string> { ["Id"] = "Id" });
        var picture = new ReportImageItem(new ReportRectangle(0, 0, 10, 10), png);
        var band = new ReportPositionedBandItem(new ReportRectangle(0, 0, 190, 10), new[] { picture }, "Pictures");
        var definition = new ReportDefinition("Pictures", new[] { dataset },
            new[] { new ReportSection(200, 80, 5, 5, 5, 5, 10, new[] { band }) }, CultureInfo.InvariantCulture);
        var plan = definition.Compile(ReportOutputs.FlowHtml);
        var options = new ReportRunOptions { MaxWork = 150, Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Pictures"] = rows } };
        using var valid = new MemoryStream();
        plan.Prepare(options).Run().SaveAsFlowHtml(valid);
        valid.Position = 0;
        var source = Assert.Single(XDocument.Load(valid).Descendants("img")).Attribute("src")!.Value;
        Assert.Equal(png, Convert.FromBase64String(source.Substring("data:image/png;base64,".Length)));

        rows.Rows.Add(2);
        var error = Assert.Throws<ReportException>(() => plan.Prepare(options).Run());
        Assert.Equal("REPORT_WORK_LIMIT", error.Code);
    }

    [Fact]
    public void RepeatedNestedTableLabelsAreChargedToTheFlowWorkBudget() {
        string tableName = new('T', 8192);
        string fixture = File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "Fixtures", "RegionalSales.rdlc"));
        using var source = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(fixture.Replace("GroupSummary", tableName)));
        using var records = new DataTable();
        records.Columns.Add("Region", typeof(string));
        records.Columns.Add("Amount", typeof(decimal));
        records.Rows.Add("North", 10m);
        var plan = RdlReport.Load(source).Compile(ReportOutputs.FlowHtml);
        var options = new ReportRunOptions { MaxWork = 12000, Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Sales"] = records } };
        using var valid = new MemoryStream();
        plan.Prepare(options).Run().SaveAsFlowHtml(valid);
        valid.Position = 0;
        var nested = Assert.Single(XDocument.Load(valid).Descendants("table"), table => table.Ancestors("table").Any());
        Assert.Equal(tableName, (string?)nested.Attribute("aria-label"));

        records.Rows.Add("South", 20m);
        var error = Assert.Throws<ReportException>(() => plan.Prepare(options).Run());
        Assert.Equal("REPORT_WORK_LIMIT", error.Code);
    }

    [Fact]
    public void RepeatedDetailLabelsAreChargedToTheFlowWorkBudget() {
        string label = new('F', 8192);
        using var records = new DataTable();
        records.Columns.Add("Id", typeof(int));
        records.Rows.Add(1);
        var dataset = new ReportDataset("Rows", new Dictionary<string, string> { ["Id"] = "Id" });
        var detail = new ReportTextItem(new ReportRectangle(0, 0, 130, 10),
            new[] { new Expression("Id", scope => ReportScope.Field(scope.Rows[0], "Id")) }, 8, flowLabel: label);
        var band = new ReportPositionedBandItem(new ReportRectangle(0, 0, 190, 10), new[] { detail }, "Rows");
        var definition = new ReportDefinition("Details", new[] { dataset },
            new[] { new ReportSection(200, 80, 5, 5, 5, 5, 10, new[] { band }) }, CultureInfo.InvariantCulture);
        var plan = definition.Compile(ReportOutputs.FlowHtml);
        var options = new ReportRunOptions { MaxWork = 12000, Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Rows"] = records } };
        using var valid = new MemoryStream();
        plan.Prepare(options).Run().SaveAsFlowHtml(valid);
        valid.Position = 0;
        Assert.Equal(label, Assert.Single(XDocument.Load(valid).Descendants("dt")).Value);

        records.Rows.Add(2);
        var error = Assert.Throws<ReportException>(() => plan.Prepare(options).Run());
        Assert.Equal("REPORT_WORK_LIMIT", error.Code);
    }

    [Fact]
    public void FlowOnlyRejectsAmbiguousOverlappingBodyBands() {
        var definition = Definition(Band(new Expression("First", _ => "First")), Band(new Expression("Second", _ => "Second")));
        var error = Assert.Throws<ReportException>(() =>
            definition.Compile(ReportOutputs.FlowHtml).Prepare(new ReportRunOptions()).Run());
        Assert.Equal("REPORT_OVERLAPPING_BANDS", error.Code);
    }

    private static ReportDefinition Definition(params ReportItem[] items) =>
        new("Positioned", Array.Empty<ReportDataset>(),
            new[] { new ReportSection(200, 80, 5, 5, 5, 5, 10, items) }, CultureInfo.InvariantCulture);

    private static ReportPositionedBandItem Band(ReportExpression value, string? flowLabel = null) =>
        new(new ReportRectangle(0, 0, 190, 10), new[] {
            new ReportTextItem(new ReportRectangle(0, 0, 130, 10), new[] { value }, 8, flowLabel: flowLabel)
        });

    private sealed class Expression(string name, Func<ReportScope, object?> evaluate, bool dependsOnPage = false) : ReportExpression(name) {
        internal override bool DependsOnPage => dependsOnPage;
        internal int Evaluations { get; private set; }

        internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) {
            Evaluations++;
            return evaluate(scope);
        }
    }
}
