using System.Data;
using System.Globalization;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Json;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed class ReportDataExportTests {
    private const string CustomerText = "Łódź <&> \"North\"\r\nReceipt 🧾";
    private const string ShipDate = "2026-12-04T08:15:00.0000000Z";

    [Fact]
    public void JsonAndXmlPreserveSelectedRowsGroupRangesAndExactSummaryValues() {
        using var orders = new DataTable();
        orders.Columns.Add("Region", typeof(string));
        orders.Columns.Add("Amount", typeof(decimal));
        orders.Columns.Add("Note", typeof(string));
        orders.Columns.Add("ShipDate", typeof(DateTime)).DateTimeMode = DataSetDateTime.Utc;
        orders.Columns.Add("Marker", typeof(object));
        orders.Rows.Add("South", 2.50m, string.Empty, DBNull.Value, false);
        orders.Rows.Add("North", 1234567890123456.73m, CustomerText, new DateTime(2026, 12, 4, 8, 15, 0, DateTimeKind.Utc), ulong.MaxValue);
        orders.Rows.Add("West", 800m, "Filtered", DBNull.Value, DBNull.Value);
        orders.Rows.Add("North", .25m, DBNull.Value, DBNull.Value, BitConverter.Int64BitsToDouble(long.MinValue));
        using var empty = new DataTable();
        empty.Columns.Add("Code", typeof(int));

        var ordering = new ReportRecordExecution((row, _, _) => (string)row["Region"] != "West",
            new ReportRecordGroup("Region", StringComparer.Ordinal),
            [new ReportRecordSummary(9, "Amount", true), new ReportRecordSummary(3, "Amount", false)]);
        var definition = new ReportDefinition("Data Export", [Dataset("Sales", orders, ordering), Dataset("Empty", empty)],
            [], CultureInfo.GetCultureInfo("pl-PL"));
        var prepared = definition.Compile(ReportOutputs.DataJson | ReportOutputs.DataXml).Prepare(new ReportRunOptions {
            Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Sales"] = orders, ["Empty"] = empty }
        });
        orders.Rows[1]["Amount"] = 1m;

        var result = prepared.Run();
        using var jsonOutput = new MemoryStream();
        using var xmlOutput = new MemoryStream();
        result.SaveAsDataJson(jsonOutput);
        result.SaveAsDataXml(xmlOutput);

        Assert.True(jsonOutput.CanWrite && xmlOutput.CanWrite);
        Assert.Equal(0, result.PageCount);
        string json = Encoding.UTF8.GetString(jsonOutput.ToArray());
        Assert.Contains("\"type\":\"double\",\"value\":-0}", json);
        AssertJson(JsonData.Parse(json));
        xmlOutput.Position = 0;
        AssertXml(XDocument.Load(xmlOutput).Root!);
    }

    [Fact]
    public void AnXmlEncodingFailurePreservesTheExistingFile() {
        using var input = new DataTable();
        input.Columns.Add("Text", typeof(string));
        input.Rows.Add("contains\0nul");
        var definition = new ReportDefinition("Text", [Dataset("Text", input)], [], CultureInfo.InvariantCulture);
        var result = definition.Compile(ReportOutputs.DataXml).Prepare(new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Text"] = input } }).Run();
        string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-report-data-" + Guid.NewGuid().ToString("N"))).FullName;
        try {
            string path = Path.Combine(directory, "report.xml");
            File.WriteAllText(path, "Previous report");

            var failure = Assert.Throws<ReportException>(() => result.SaveAsDataXml(path));
            Assert.Equal("REPORT_DATA_XML_CHARACTER", failure.Code);
            Assert.Equal("Previous report", File.ReadAllText(path));
            Assert.Equal(path, Assert.Single(Directory.GetFileSystemEntries(directory)));

            var error = Assert.Throws<ReportException>(() => result.SaveAsDataJson(path));
            Assert.Equal("REPORT_OUTPUT_NOT_PREPARED", error.Code);
            Assert.Equal("Previous report", File.ReadAllText(path));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    private static ReportDataset Dataset(string name, DataTable table, ReportRecordExecution? execution = null) =>
        new(name, table.Columns.Cast<DataColumn>().ToDictionary(column => column.ColumnName, column => column.ColumnName), Execution: execution);

    private static void AssertJson(JsonData root) {
        Assert.Equal(0m, Exact(root, "schemaVersion"));
        var datasets = Property(root, "datasets").Items;
        Assert.Equal(new[] { "Sales", "Empty" }, datasets.Select(dataset => Property(dataset, "name").GetString()));
        Assert.Empty(Property(datasets[1], "rows").Items);
        var sales = datasets[0];
        Assert.Equal(new[] { "string", "decimal", "string", "dateTime", "object" },
            Property(sales, "columns").Items.Select(column => Property(column, "type").GetString()));
        var rows = Property(sales, "rows").Items;
        Assert.Equal(new[] { "North", "North", "South" }, rows.Select(row => row.Items[0].GetString()));
        Assert.Equal(1234567890123456.73m, Exact(rows[0].Items[1]));
        Assert.Equal(CustomerText, rows[0].Items[2].GetString());
        Assert.Equal(ShipDate, rows[0].Items[3].GetString());
        Assert.Equal("uint64", Property(rows[0].Items[4], "type").GetString());
        Assert.Equal((decimal)ulong.MaxValue, Exact(rows[0].Items[4], "value"));
        Assert.Equal(JsonDataKind.Null, rows[1].Items[2].Kind);
        Assert.Equal(string.Empty, rows[2].Items[2].GetString());
        Assert.False(Property(rows[2].Items[4], "value").GetBoolean());

        Assert.Equal("Region", Property(sales, "groupField").GetString());
        var groups = Property(sales, "groups").Items;
        Assert.Equal(new[] { ("North", 0m, 2m), ("South", 2m, 1m) }, groups.Select(group =>
            (Property(group, "key").GetString(), Exact(group, "startRow"), Exact(group, "rowCount"))));
        AssertJsonSummary(groups[0], 9, 1234567890123456.98m);
        AssertJsonSummary(groups[1], 9, 2.50m);
        AssertJsonSummary(sales, 3, 1234567890123459.48m);
    }

    private static void AssertXml(XElement root) {
        Assert.Equal("ReportData", root.Name.LocalName);
        Assert.Equal("0", (string?)root.Attribute("schemaVersion"));
        var datasets = root.Elements("Dataset").ToArray();
        Assert.Equal(new[] { "Sales", "Empty" }, datasets.Select(dataset => (string?)dataset.Attribute("name")));
        Assert.Empty(datasets[1].Element("Rows")!.Elements());
        var sales = datasets[0];
        Assert.Equal(new[] { "string", "decimal", "string", "dateTime", "object" },
            sales.Element("Columns")!.Elements().Select(column => (string?)column.Attribute("type")));
        var rows = sales.Element("Rows")!.Elements().Select(row => row.Elements("Value").ToArray()).ToArray();
        Assert.Equal(new[] { "North", "North", "South" }, rows.Select(row => row[0].Value));
        Assert.Equal(1234567890123456.73m, (decimal)rows[0][1]);
        Assert.Equal(CustomerText, rows[0][2].Value);
        Assert.Equal(ShipDate, rows[0][3].Value);
        Assert.Equal("uint64", (string?)rows[0][4].Attribute("type"));
        Assert.Equal(ulong.MaxValue, (ulong)rows[0][4]);
        Assert.True((bool)rows[1][2].Attribute("null")!);
        Assert.Equal("double", (string?)rows[1][4].Attribute("type"));
        Assert.Equal("-0", rows[1][4].Value);
        Assert.Null(rows[2][2].Attribute("null"));
        Assert.Equal(string.Empty, rows[2][2].Value);
        Assert.False((bool)rows[2][4]);

        Assert.Equal("Region", (string?)sales.Attribute("groupField"));
        var groups = sales.Element("Groups")!.Elements().ToArray();
        Assert.Equal(new[] { ("North", 0, 2), ("South", 2, 1) }, groups.Select(group =>
            (group.Attribute("key")!.Value, (int)group.Attribute("startRow")!, (int)group.Attribute("rowCount")!)));
        AssertXmlSummary(groups[0], 9, 1234567890123456.98m);
        AssertXmlSummary(groups[1], 9, 2.50m);
        AssertXmlSummary(sales, 3, 1234567890123459.48m);
    }

    private static void AssertJsonSummary(JsonData owner, int index, decimal amount) {
        var summary = Assert.Single(Property(owner, "summaries").Items);
        Assert.Equal(index, Exact(summary, "index"));
        Assert.Equal("Amount", Property(summary, "field").GetString());
        Assert.Equal("sum", Property(summary, "operation").GetString());
        Assert.Equal("decimal", Property(summary, "type").GetString());
        Assert.Equal(amount, Exact(summary, "value"));
    }

    private static void AssertXmlSummary(XElement owner, int index, decimal amount) {
        var summary = Assert.Single(owner.Element("Summaries")!.Elements("Summary"));
        Assert.Equal(index, (int)summary.Attribute("index")!);
        Assert.Equal("Amount", (string?)summary.Attribute("field"));
        Assert.Equal("sum", (string?)summary.Attribute("operation"));
        Assert.Equal("decimal", (string?)summary.Attribute("type"));
        Assert.Equal(amount, (decimal)summary);
    }

    private static JsonData Property(JsonData node, string key) {
        Assert.True(node.TryGetProperty(key, out var value), $"Missing JSON property '{key}'.");
        return value!;
    }

    private static decimal Exact(JsonData value, string? key = null) {
        Assert.True((key is null ? value : Property(value, key)).TryGetDecimal(out var result));
        return result;
    }
}
