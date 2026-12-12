using System.Data;
using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed class RunningSumTests {
    [Fact]
    public void KeyChangesAccumulateSelectedRowsAcrossPagesAndRestartForANewRun() {
        var plan = CreatePlan();
        using var rows = CreateInput();
        rows.Rows.Add(10, 1.25m, true);
        rows.Rows.Add(20, 500m, false);
        rows.Rows.Add(10, 99m, true);
        rows.Rows.Add(20, 2.50m, true);
        rows.Rows.Add(10, -0.75m, true);

        Assert.Equal((2, "1.25 1.25 3.75 3.00"), Render(plan, rows));

        using var secondInput = CreateInput();
        secondInput.Rows.Add(10, 8m, true);
        Assert.Equal((1, "8.00"), Render(plan, secondInput));
    }

    [Theory]
    [InlineData("0.00001", "0")]
    [InlineData("922337203685477.5808", "-1")]
    [InlineData("922337203685477.5807", "0.0001")]
    [InlineData("-922337203685477.5808", "-0.0001")]
    public void KeyChangesProtectIndividualCurrencyAmountsAndIntermediateBalances(string first, string second) {
        using var rows = CreateInput();
        rows.Rows.Add(10, decimal.Parse(first, CultureInfo.InvariantCulture), true);
        rows.Rows.Add(20, decimal.Parse(second, CultureInfo.InvariantCulture), true);
        rows.Rows.Add(30, -1m, true);
        var options = new ReportRunOptions();
        options.SetData("Orders", rows);
        var failure = Assert.Throws<ReportException>(() => CreatePlan().Prepare(options).Run());
        Assert.Equal("REPORT_RUNNING_SUM_RANGE", failure.Code);
        Assert.Equal("#Total", failure.Location);
    }

    [Fact]
    public void KeyChangesIgnoreAmountsOutsideTheSelectedContributions() {
        using var rows = CreateInput();
        rows.Rows.Add(10, 0.0001m, true);
        rows.Rows.Add(10, 0.00001m, true);
        rows.Rows.Add(20, decimal.MaxValue, false);
        rows.Rows.Add(20, -0.0002m, true);
        var options = new ReportRunOptions();
        options.SetData("Orders", rows);
        var result = CreatePlan().Prepare(options).Run();
        Assert.Equal(new[] { 0.0001m, 0.0001m, -0.0001m }, result.Pages.SelectMany(page => page.Items)
            .OfType<PlacedReportText>().Select(item => Assert.IsType<decimal>(item.ScalarValue)));
    }

    private static ReportPlan CreatePlan() {
        var fields = new Dictionary<string, string>(StringComparer.Ordinal) {
            ["Order"] = "Order", ["Amount"] = "Amount", ["Include"] = "Include"
        };
        var types = new Dictionary<string, Type>(StringComparer.Ordinal) {
            ["Order"] = typeof(int), ["Amount"] = typeof(decimal), ["Include"] = typeof(bool)
        };
        var execution = new ReportRecordExecution((row, _, _) => (bool)row["Include"], null, []);
        var source = new ReportDataset("Orders", fields, types, execution);
        var value = ReportRunningSum.OnIntegerChange("#Total", "Orders", "Amount", "Order");
        var text = new ReportTextItem(new ReportRectangle(0, 0, 70, 14), new[] { value }, 10, numberFormat: "F2");
        var detail = new ReportPositionedBandItem(new ReportRectangle(0, 0, 70, 24), new[] { text }, "Orders");
        var section = new ReportSection(200, 64, 5, 5, 5, 5, 24, new[] { detail });
        return new ReportDefinition("RunningSum", new[] { source }, new[] { section }, CultureInfo.InvariantCulture)
            .Compile(ReportOutputs.Pdf);
    }

    private static DataTable CreateInput() {
        var table = new DataTable();
        table.Columns.Add("Order", typeof(int));
        table.Columns.Add("Amount", typeof(decimal));
        table.Columns.Add("Include", typeof(bool));
        return table;
    }

    private static (int Pages, string Text) Render(ReportPlan plan, DataTable data) {
        var options = new ReportRunOptions();
        options.SetData("Orders", data);
        var result = plan.Prepare(options).Run();
        using var output = new MemoryStream();
        result.SaveAsPdf(output);
        output.Position = 0;
        using var pdf = PdfDocument.Load(output);
        return (result.PageCount, Regex.Replace(pdf.ExtractText(), @"\s+", " ").Trim());
    }
}
