using System.Data;
using System.Globalization;
using System.Text;
using OfficeIMO.Reporting.Csv;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed class CsvReportTests {
    [Fact]
    public void CsvExportsNamedSelectedSnapshotWithInvariantValuesAndQuotedText() {
        using var orders = new DataTable();
        orders.Columns.Add("Name", typeof(string));
        orders.Columns.Add("Value", typeof(decimal));
        orders.Columns.Add("Date", typeof(DateTime)).DateTimeMode = DataSetDateTime.Utc;
        orders.Rows.Add("ACME, \"Łódź\"\r\nNorth", 1234567890123456.75m,
            new DateTime(2026, 12, 4, 8, 15, 0, DateTimeKind.Utc).AddMilliseconds(123));
        orders.Rows.Add("Excluded", 90m, DBNull.Value);
        orders.Rows.Add("South", 0.125m, DBNull.Value);
        using var other = new DataTable();
        other.Columns.Add("Label", typeof(string));
        other.Rows.Add("Other dataset");

        var execution = new ReportRecordExecution((row, _, _) => (string)row["Customer"] != "Excluded", null, []);
        var reports = new[] {
            new ReportDataset("Orders", new Dictionary<string, string>(StringComparer.Ordinal) {
                ["Customer"] = "Name", ["Amount"] = "Value", ["ShipDate"] = "Date"
            }, Execution: execution),
            new ReportDataset("Other", new Dictionary<string, string>(StringComparer.Ordinal) { ["Label"] = "Label" })
        };
        var definition = new ReportDefinition("CSV details", reports, [], CultureInfo.GetCultureInfo("pl-PL"));
        var plan = definition.Compile(ReportOutputs.Csv);
        var inputs = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Orders"] = orders, ["Other"] = other } };
        var prepared = plan.Prepare(inputs);
        orders.Rows[0]["Value"] = 1m;
        var result = prepared.Run();

        const string expected = "Customer,Amount,ShipDate\r\n"
            + "\"ACME, \"\"Łódź\"\"\r\nNorth\",1234567890123456.75,2026-12-04T08:15:00.1230000Z\r\n"
            + "South,0.125,\r\n";
        using var stream = new MemoryStream();
        result.SaveAsCsv("Orders", stream);
        Assert.True(stream.CanWrite);
        Assert.Equal(Encoding.UTF8.GetBytes(expected), stream.ToArray());

        string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-report-csv-" + Guid.NewGuid().ToString("N"))).FullName;
        try {
            string path = Path.Combine(directory, "orders.csv");
            File.WriteAllText(path, "Previous report");
            var error = Assert.Throws<ReportException>(() => result.SaveAsCsv("orders", path));
            Assert.Equal("REPORT_DATASET_MISSING", error.Code);
            Assert.Equal("Previous report", File.ReadAllText(path));

            result.SaveAsCsv("Orders", path);
            Assert.Equal(Encoding.UTF8.GetBytes(expected), File.ReadAllBytes(path));
            Assert.Equal(path, Assert.Single(Directory.GetFileSystemEntries(directory)));

            orders.Rows[0]["Name"] = "Invalid " + '\ud800';
            var invalid = plan.Prepare(inputs).Run();
            Assert.Throws<EncoderFallbackException>(() => invalid.SaveAsCsv("Orders", path));
            Assert.Equal(Encoding.UTF8.GetBytes(expected), File.ReadAllBytes(path));
            Assert.Equal(path, Assert.Single(Directory.GetFileSystemEntries(directory)));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void CsvNeutralizesFormulaLikeTextAndKeepsNegativeNumbers() {
        using var rows = new DataTable();
        rows.Columns.Add("Note", typeof(string));
        rows.Columns.Add("Amount", typeof(decimal));
        rows.Rows.Add("=HYPERLINK(\"http://example.test\")", -5m);
        rows.Rows.Add("-12", -0.5m);
        rows.Rows.Add("Plain", 7m);
        var dataset = new ReportDataset("Notes", new Dictionary<string, string>(StringComparer.Ordinal) {
            ["Note"] = "Note", ["Amount"] = "Amount"
        });
        var definition = new ReportDefinition("CSV notes", [dataset], [], CultureInfo.InvariantCulture);
        var result = definition.Compile(ReportOutputs.Csv).Prepare(new ReportRunOptions {
            Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Notes"] = rows }
        }).Run();

        using var stream = new MemoryStream();
        result.SaveAsCsv("Notes", stream);

        Assert.Equal("Note,Amount\r\n\"'=HYPERLINK(\"\"http://example.test\"\")\",-5\r\n'-12,-0.5\r\nPlain,7\r\n",
            Encoding.UTF8.GetString(stream.ToArray()));
    }
}
