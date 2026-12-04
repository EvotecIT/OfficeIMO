using System.Data;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Exchange;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed class LinkedDetailTests {
    [Fact]
    public void DetailExchangePreservesRowLinksAndSuppressionBeforeResolvingChildren() {
        var parentDataset = Dataset("Entries", ("Parent.Line", typeof(int)), ("Parent.Language", typeof(int)),
            ("Parent.Count", typeof(int)));
        var child = new ReportLinkedChildDefinition("Child", "Serials", Dataset("Records", ("Serial", typeof(string))),
            new[] { new ReportParameter("Line", typeof(double)), new ReportParameter("Language", typeof(string)) });
        var formula = CrystalDetailLinkExpression.ReadExchange("Language",
            "Switch({Parent.Language} = 9, 'DE', True, 'EN')", parentDataset, suppress: false);
        var condition = CrystalDetailLinkExpression.ReadExchange("Visibility", "{Parent.Count}=0", parentDataset, suppress: true);
        var site = new ReportSubreportSite(ReportBandKind.Detail, "Details", 1, "Serials1");
        var plan = new ReportLinkedDataPlan(Array.Empty<ReportParameter>(), new[] {
            new ReportLinkedChild(site, child, new[] {
                new ReportSubreportLink("Parent.Line", "Line", "Crystal", "Parent.Line", ReportLinkValueKind.Field),
                new ReportSubreportLink("Language", "Language", "Crystal", "@Language", ReportLinkValueKind.Formula, formula),
            }, condition),
        }, parentDataset);
        var exchange = ReportLinkedDataExchange.Write(plan);
        var restored = CrystalReportImport.ReadLinkedDataExchange(exchange);
        using var rows = new DataTable();
        rows.Columns.Add("Parent.Line", typeof(int));
        rows.Columns.Add("Parent.Language", typeof(int));
        rows.Columns.Add("Parent.Count", typeof(int));
        rows.Rows.Add(10, 3, 1);
        rows.Rows.Add(11, 9, 0);
        rows.Rows.Add(12, 9, 2);
        var options = new ReportRunOptions { Data = { ["Entries"] = rows } };
        using var childRows = new DataTable();
        childRows.Columns.Add("Serial", typeof(string));
        var requests = new List<(int? Row, double Line, string Language)>();
        DataTable Resolve(ReportSubreportDataRequest request, CancellationToken token) {
            requests.Add((request.DetailRowIndex, (double)request.Parameters["Line"], (string)request.Parameters["Language"]));
            return childRows;
        }

        var results = restored.ResolveDetailRows(options, Resolve, default);
        try {
            Assert.Equal(new[] { ((int?)0, 10d, "EN"), ((int?)2, 12d, "DE") }, requests);
        } finally {
            foreach (var result in results) result.Dispose();
        }

        rows.Rows[2]["Parent.Language"] = DBNull.Value;
        requests.Clear();
        var invalid = Assert.Throws<ReportException>(() => restored.ResolveDetailRows(options, Resolve, default));
        Assert.Equal("CRYSTAL_SUBREPORT_LINK_VALUE", invalid.Code);
        Assert.Empty(requests);
    }

    private static ReportDataset Dataset(string name, params (string Field, Type Type)[] fields) =>
        new(name, fields.ToDictionary(field => field.Field, field => field.Field, StringComparer.Ordinal),
            fields.ToDictionary(field => field.Field, field => field.Type, StringComparer.Ordinal));
}
