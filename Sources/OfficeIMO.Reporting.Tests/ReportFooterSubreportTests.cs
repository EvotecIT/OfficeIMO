using System.Data;
using System.Globalization;
using OfficeIMO.Excel;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed class ReportFooterSubreportTests {
    [Fact]
    public void PreparedFooterChildUsesTheLastSelectedAndSortedRowAndKeepsItsOwnLayout() {
        using var parent = ParentRows();
        DataTable? resolved = null;
        int calls = 0;
        var options = new ReportRunOptions {
            Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Parent"] = parent },
            SubreportResolver = (request, _) => {
                calls++;
                Assert.Equal(30, request.Parameters["Document"]);
                resolved = request.CreateDataTable();
                resolved.Rows.Add("Linked detail");
                return resolved;
            }
        };

        var prepared = Definition().Compile(ReportOutputs.Pdf | ReportOutputs.LayoutXlsx).Prepare(options);
        Assert.Equal(1, calls);
        using var child = Assert.IsType<DataTable>(resolved);
        parent.Clear();
        child.Clear();
        child.Rows.Add("Changed after preparation");

        for (int run = 0; run < 2; run++) {
            var result = prepared.Run();
            Assert.Collection(result.Pages,
                page => Assert.Empty(page.Items),
                page => {
                    var text = Assert.Single(page.Items.OfType<PlacedReportText>());
                    Assert.Equal("30: Linked detail", text.Value);
                    Assert.Equal(new ReportRectangle(25, 9, 72, 14), text.Rectangle);
                    var background = Assert.Single(page.Items.OfType<PlacedReportFilledBox>());
                    Assert.Equal(new ReportRectangle(23, 8, 76, 16), background.Rectangle);
                });
            using var output = new MemoryStream();
            result.SaveAsPdf(output);
            output.Position = 0;
            using var pdf = PdfDocument.Load(output);
            Assert.Equal("30: Linked detail", pdf.ExtractText().Trim());
        }
        using var xlsx = new MemoryStream();
        prepared.Run().SaveAsLayoutXlsx(xlsx, OfficeConversionLossPolicy.Allow);
        xlsx.Position = 0;
        using var workbook = ExcelDocument.Load(xlsx);
        Assert.Equal(2, workbook.Sheets.Count);
        var sheet = workbook.Sheets[1];
        Assert.Equal("30: Linked detail", sheet.Cell(3, 3).GetValue<string>());
        Assert.Equal("EEEEEE", sheet.Cell(2, 2).GetStyle().FillColorHex);
        Assert.Null(sheet.Cell(3, 1).GetStyle().FillColorHex);
        Assert.Null(sheet.Cell(3, 5).GetStyle().FillColorHex);
        Assert.Equal(1, calls);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SuppressedFooterChildNeedsNoResolverAndDoesNotGrowTheParentBand(bool suppressChild) {
        using var parent = ParentRows();
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Parent"] = parent } };
        var result = Definition(suppressChild: suppressChild, suppressParent: !suppressChild)
            .Compile(ReportOutputs.Pdf).Prepare(options).Run();

        Assert.Empty(Assert.Single(result.Pages).Items);
    }

    [Fact]
    public void PositionedChildContentOutsideItsAuthoredWidthFailsPreparation() {
        using var parent = ParentRows();
        using var child = ChildRows();
        var options = new ReportRunOptions {
            Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Parent"] = parent },
            SubreportResolver = (_, _) => child
        };

        var error = Assert.Throws<ReportException>(() => Definition(childWidth: 70).Compile(ReportOutputs.Pdf).Prepare(options));

        Assert.Equal("REPORT_SUBREPORT_OVERFLOW", error.Code);
        Assert.Equal("FooterChild", error.Location);
    }

    [Fact]
    public void ChildWithPageDependentAppearanceFailsBeforeCallingTheResolver() {
        using var parent = ParentRows();
        var options = new ReportRunOptions {
            Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Parent"] = parent },
            SubreportResolver = (_, _) => throw new InvalidOperationException("The child resolver must not run.")
        };

        var error = Assert.Throws<ReportException>(() => Definition(pageDependentChild: true)
            .Compile(ReportOutputs.Pdf).Prepare(options));

        Assert.Equal("REPORT_SUBREPORT_LAYOUT_UNSUPPORTED", error.Code);
        Assert.Equal("FooterChild", error.Location);
    }

    [Fact]
    public void ResolverRowsMustMatchThePublishedChildColumnType() {
        using var parent = ParentRows();
        using var child = new DataTable();
        child.Columns.Add("Label", typeof(int));
        child.Rows.Add(42);
        var options = new ReportRunOptions {
            Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Parent"] = parent },
            SubreportResolver = (_, _) => child
        };

        var error = Assert.Throws<ReportException>(() => Definition().Compile(ReportOutputs.Pdf).Prepare(options));

        Assert.Equal("REPORT_BINDING_TYPE", error.Code);
        Assert.Contains("Label", error.Message);
    }

    [Fact]
    public void ChildProjectionCannotDependOnADifferentColumnNameCasing() {
        var error = Assert.Throws<ReportException>(() => Definition(childColumn: "label"));

        Assert.Equal("REPORT_SUBREPORT_SCHEMA", error.Code);
        Assert.Equal("FooterChild", error.Location);
    }

    [Fact]
    public void FooterLinkCannotSuppressAnInvocationUsingTheDefaultPageScope() {
        var error = Assert.Throws<ReportException>(() => Definition(pageDependentLink: true));

        Assert.Equal("REPORT_SUBREPORT_LAYOUT_UNSUPPORTED", error.Code);
        Assert.Equal("FooterChild", error.Location);
    }

    private static ReportDefinition Definition(bool suppressChild = false, bool suppressParent = false, double childWidth = 76,
        bool pageDependentChild = false, string childColumn = "Label", bool pageDependentLink = false) {
        var parentDataset = new ReportDataset("Parent", new Dictionary<string, string> { ["Number"] = "Number" },
            new Dictionary<string, Type> { ["Number"] = typeof(int) },
            new ReportRecordExecution((row, _, _) => (int)row["Number"] < 50, null, [],
                sorts: [new ReportRecordSort("Number", Descending: false)]));
        var childInput = new ReportDataset("ChildInput", new Dictionary<string, string> { ["Label"] = "Label" },
            new Dictionary<string, Type> { ["Label"] = typeof(string) });
        var childDataset = new ReportDataset("RenderedChild", new Dictionary<string, string> { ["Row.Label"] = childColumn },
            new Dictionary<string, Type> { ["Row.Label"] = typeof(string) });
        var parameter = new ReportParameter("Document", typeof(int));
        var site = new ReportSubreportSite(ReportBandKind.ReportFooter, "ReportFooter", 2, "FooterChild");
        var childItem = new ReportSubreportItem(new ReportRectangle(18, 3, childWidth, 3), site);
        var links = new ReportLinkedDataPlan([], [new ReportLinkedChild(site,
            new ReportLinkedChildDefinition("Child", "Footer summary", childInput, [parameter]),
            [new ReportSubreportLink("Number", "Document", "Test", "Number", ReportLinkValueKind.Field)],
            new Expression("SuppressChild", scope => suppressChild || (pageDependentLink && scope.PageNumber == 1),
                dependsOnPage: pageDependentLink))], parentDataset);
        var caption = new ReportTextItem(new ReportRectangle(2, 1, 72, 14),
            [new Expression("Document", scope => scope.Parameter<int>("Document")), new Expression("Separator", _ => ": "),
                new Expression("Label", scope => scope.CurrentRecordField("Row.Label"))], 8);
        var childBand = new ReportPositionedBandItem(new ReportRectangle(0, 0, 76, 16), [caption], childDataset.Name) {
            BackgroundRgb = 0xeeeeee,
            Background = pageDependentChild ? new Expression("Page color", scope => scope.PageNumber, dependsOnPage: true) : null
        };
        var culture = CultureInfo.InvariantCulture;
        var childDefinition = new ReportDefinition("Positioned child", [childDataset],
            [new ReportSection(200, 200, 10, 10, 10, 10, 16, [childBand])], culture, parameters: [parameter]);
        var details = new ReportPositionedBandItem(new ReportRectangle(0, 0, 130, 24), [], parentDataset.Name);
        var footer = new ReportPositionedBandItem(new ReportRectangle(0, 24, 130, 6), [childItem],
            suppressedByDefault: suppressParent, lastRecordDataset: parentDataset.Name);
        return new ReportDefinition("Linked footer", [parentDataset],
            [new ReportSection(140, 64, 5, 5, 5, 5, 30, [details, footer])], culture) {
            PositionedSubreports = new ReportPositionedSubreports(links, [(childItem, childDefinition)], [footer])
        };
    }

    private static DataTable ParentRows() {
        var table = new DataTable();
        table.Columns.Add("Number", typeof(int));
        table.Rows.Add(30);
        table.Rows.Add(10);
        table.Rows.Add(60);
        return table;
    }

    private static DataTable ChildRows() {
        var table = new DataTable();
        table.Columns.Add("Label", typeof(string));
        table.Rows.Add("Linked detail");
        return table;
    }

    private sealed class Expression(string source, Func<ReportScope, object?> evaluate, bool dependsOnPage = false) : ReportExpression(source) {
        internal override bool DependsOnPage => dependsOnPage;
        internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) => evaluate(scope);
    }
}
