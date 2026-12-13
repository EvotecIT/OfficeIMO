using System.Data;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Serialization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed class LinkedDetailTests {
    [Fact]
    public void DetailExchangePreservesRowLinksAndSuppressionBeforeResolvingChildren() {
        var parentDataset = Dataset("Entries", ("Parent.Line", typeof(int)), ("Parent.Language", typeof(int)),
            ("Parent.Count", typeof(int)));
        var child = new ReportLinkedChildDefinition("Child", "Serials", Dataset("Records", ("Serial", typeof(string))),
            new[] { new ReportParameter("Line", typeof(double)), new ReportParameter("Language", typeof(string)),
                new ReportParameter("Basis", typeof(string)) });
        var formula = CrystalLinkedRowExpression.ReadExchange("Language",
            "Switch({Parent.Language} = 9, 'DE', True, 'EN')", parentDataset, ReportBandKind.Detail, suppress: false);
        var condition = CrystalLinkedRowExpression.ReadExchange("Visibility", "{Parent.Count}=0", parentDataset,
            ReportBandKind.Detail, suppress: true);
        var site = new ReportSubreportSite(ReportBandKind.Detail, "Details", 1, "Serials1");
        var basis = new ReportParameter("Basis", typeof(string), choices: [new("Due", "Due date")]);
        var plan = new ReportLinkedDataPlan(new[] { basis }, new[] {
            new ReportLinkedChild(site, child, new[] {
                new ReportSubreportLink("Parent.Line", "Line", "Crystal", "Parent.Line", ReportLinkValueKind.Field),
                new ReportSubreportLink("Language", "Language", "Crystal", "@Language", ReportLinkValueKind.Formula, formula),
                new ReportSubreportLink("Basis", "Basis", "Crystal", "?Basis", ReportLinkValueKind.Parameter),
            }, condition),
        }, parentDataset);
        var exchange = ReportLinkedDataSerializer.Write(plan);
        var unconditional = exchange.Replace("{Parent.Count}=0", "False");
        Assert.NotEqual(exchange, unconditional);
        CrystalReportImport.ReadLinkedDataExchange(unconditional);
        var restored = CrystalReportImport.ReadLinkedDataExchange(exchange);
        string wrongChoiceType = exchange.Replace("\"value\":\"Due\"", "\"value\":7");
        Assert.NotEqual(exchange, wrongChoiceType);
        Assert.Equal("REPORT_EXCHANGE_INVALID", Assert.Throws<ReportException>(() => CrystalReportImport.ReadLinkedDataExchange(wrongChoiceType)).Code);
        const string countField = "\"name\":\"Parent.Count\",\"column\":\"Parent.Count\",\"type\":";
        string wrongVisibilityType = exchange.Replace(countField + "\"int32\"", countField + "\"string\"");
        Assert.NotEqual(exchange, wrongVisibilityType);
        Assert.Equal("REPORT_EXCHANGE_INVALID", Assert.Throws<ReportException>(() =>
            CrystalReportImport.ReadLinkedDataExchange(wrongVisibilityType)).Code);
        using var rows = new DataTable();
        rows.Columns.Add("Parent.Line", typeof(int));
        rows.Columns.Add("Parent.Language", typeof(int));
        rows.Columns.Add("Parent.Count", typeof(int));
        rows.Rows.Add(10, 3, 1);
        rows.Rows.Add(11, 9, 0);
        rows.Rows.Add(12, 9, 2);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Entries"] = rows } };
        options.Parameters.Set("Basis", "Due");
        using var childRows = new DataTable();
        childRows.Columns.Add("Serial", typeof(string));
        var requests = new List<(int? Row, double Line, string Language, string Basis)>();
        DataTable Resolve(ReportSubreportRequest request, CancellationToken token) {
            requests.Add((request.DetailRowIndex, (double)request.Parameters["Line"], (string)request.Parameters["Language"],
                (string)request.Parameters["Basis"]));
            return childRows;
        }

        var results = restored.ResolveDetailRows(options, Resolve, default);
        try {
            Assert.Equal(new[] { ((int?)0, 10d, "EN", "Due"), ((int?)2, 12d, "DE", "Due") }, requests);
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
