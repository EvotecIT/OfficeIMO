using System.Data;
using System.Data.Common;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ApprovedDatabaseSelectionKeepsRowsNeededByReadTimeText(bool print) {
        using var source = GlobalTextReport(print, basic: false);
        var report = CrystalReport.Load(source);
        using var rows = report.CreateDataTable("Records");
        AddTextRows(rows);
        var data = new ReportData();
        data.Parameters.Set("LanguageCode", 11d);
        var connection = new ReportTestConnection(rows);
        ReportQuery? proposal = null;
        var database = new ReportDatabase(new Dictionary<string, string> { ["Items"] = "Inventory" }, (query, _) => {
            proposal = query;
            return Approved(connection);
        }, uniqueOrderField: "Items.Code");

        var bound = await report.WithDatabaseAsync(database, data);
        Assert.NotNull(proposal);
        if (print) {
            Assert.Contains(" WHERE \"Items\".\"Code\" <> @p0 ", proposal.CommandText);
            Assert.Equal(("@p0", DbType.Int32, (object)2), Values(Assert.Single(proposal.Parameters)));
        } else {
            Assert.DoesNotContain(" WHERE ", proposal.CommandText);
            Assert.Empty(proposal.Parameters);
        }
        Assert.EndsWith(" ORDER BY \"Items\".\"Code\"", proposal.CommandText);
        Assert.True(connection.Released);
        string[] expected = print ? ["D", "DC", "DCA"] : ["ABCD", "ABC", "A"];
        var result = bound.Evaluate(ReportOutputs.Pdf, null, default);
        Assert.Equal(expected, result.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>().Select(item => item.Value));
        using var table = bound.ToDataTable();
        Assert.Equal(new[] { 4, 3, 1 }, table.Rows.Cast<DataRow>().Select(row => (int)row[0]));
    }

    [Fact]
    public async Task ApprovedDatabaseReadKeepsAnIndependentSnapshotAndRechecksSelection() {
        using var source = DatabaseReport(join: true);
        var report = CrystalReport.Load(source);
        using var rows = report.CreateDataTable("Records");
        rows.Rows.Add(9, "Below", 9);
        rows.Rows.Add(11, "Selected", 11);
        rows.Rows.Add(12, "Unmatched", DBNull.Value);
        var data = new ReportData();
        data.Parameters.Set("LanguageCode", 11d);
        var connection = new ReportTestConnection(rows);
        var tables = new Dictionary<string, string> { ["Items"] = "sales.Items", ["Lookup"] = "Labels" };
        ReportQuery? proposal = null;
        int approvals = 0;
        var database = new ReportDatabase(tables, (query, _) => {
            approvals++;
            proposal = query;
            return Approved(connection);
        }, [new ReportDatabaseJoin("Items.Code", "Lookup.RefId", leftOuter: true)], uniqueOrderField: "Items.Code");
        tables.Clear();

        Assert.Equal(0, approvals);
        var bound = await report.WithDatabaseAsync(database, data);
        Assert.NotNull(proposal);
        Assert.Equal("Records", proposal.Dataset);
        Assert.Equal("SELECT \"Items\".\"Code\" AS \"Items.Code\", \"Items\".\"Label\" AS \"Items.Label\", "
            + "\"Lookup\".\"RefId\" AS \"Lookup.RefId\" FROM \"sales\".\"Items\" AS \"Items\" "
            + "LEFT JOIN \"Labels\" AS \"Lookup\" ON \"Items\".\"Code\" = \"Lookup\".\"RefId\" "
            + "WHERE \"Items\".\"Code\" >= @p0 ORDER BY \"Items\".\"Code\"", proposal.CommandText);
        Assert.Equal(("@p0", DbType.Int32, (object)11), Values(Assert.Single(proposal.Parameters)));
        Assert.Equal(proposal.CommandText, connection.Statement);
        Assert.Equal(Values(proposal.Parameters.Single()), Assert.Single(connection.Inputs));
        Assert.True(connection.Released);
        data.Parameters.Set("LanguageCode", 9d);
        rows.Clear();
        using var first = bound.ToDataTable();
        Assert.Equal(new[] { "Selected", "Unmatched" }, first.Rows.Cast<DataRow>().Select(row => row["Items.Label"]));
        Assert.Equal(DBNull.Value, first.Rows[1]["Lookup.RefId"]);
        first.Clear();
        Assert.Equal(1, bound.CountPages());
        using var another = bound.ToDataTable();
        Assert.Equal(2, another.Rows.Count);
        Assert.Equal(1, approvals);
        Assert.Equal(1, connection.Opens);
        Assert.Equal(1, connection.Commands);
        Assert.False(connection.Cancelled);
    }

    [Fact]
    public async Task DatabaseReadValidatesBeforeApprovalAndFailsClosedOnLimitsOrProviderErrors() {
        using var source = DatabaseReport("{Items.Label} = 'Ready'");
        var report = CrystalReport.Load(source);
        var tables = new Dictionary<string, string> { ["Items"] = "Inventory" };
        int approvals = 0;
        ReportQuery? proposal = null;
        var policy = new ReportDatabase(tables, (query, _) => {
            approvals++;
            proposal = query;
            return Approved(null);
        }, uniqueOrderField: "Items.Code");
        var data = new ReportData { MaxRows = 1 };
        Assert.Equal("REPORT_PARAMETER_MISSING", (await Assert.ThrowsAsync<ReportException>(() => report.WithDatabaseAsync(policy, data))).Code);
        data.Parameters.Set("LanguageCode", 11d);
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => report.WithDatabaseAsync(policy, data, new CancellationToken(true)));
        Assert.Equal(0, approvals);
        Assert.Equal("REPORT_DATABASE_DECLINED", (await Assert.ThrowsAsync<ReportException>(() => report.WithDatabaseAsync(policy, data))).Code);
        Assert.Equal(1, approvals);
        Assert.NotNull(proposal);
        Assert.DoesNotContain("Ready", proposal.CommandText);
        Assert.DoesNotContain("WHERE", proposal.CommandText);
        Assert.Empty(proposal.Parameters);

        using var rows = report.CreateDataTable("Records");
        rows.Rows.Add(1, "Ready");
        rows.Rows.Add(2, "Ready");
        var connection = new ReportTestConnection(rows);
        var limited = new ReportDatabase(tables, (_, _) => Approved(connection));
        var limit = await Assert.ThrowsAsync<OfficeLimitExceededException>(() => report.WithDatabaseAsync(limited, data));
        Assert.Equal("REPORT_ROW_LIMIT", limit.Code);
        Assert.True(connection.CancelledWithOpenReader);
        Assert.True(connection.Released);
        var failing = new ReportTestConnection(rows) { OnExecute = () => throw new InvalidOperationException("private provider detail") };
        var error = await Assert.ThrowsAsync<ReportException>(() =>
            report.WithDatabaseAsync(new ReportDatabase(tables, (_, _) => Approved(failing)), data));
        Assert.Equal("REPORT_DATABASE_READ", error.Code);
        Assert.Null(error.InnerException);
        Assert.DoesNotContain("private provider detail", error.ToString());
        Assert.True(failing.Released);
        var closing = new ReportTestConnection(rows) { OnDispose = () => throw new InvalidOperationException("private provider detail") };
        data.MaxRows = 10;
        error = await Assert.ThrowsAsync<ReportException>(() =>
            report.WithDatabaseAsync(new ReportDatabase(tables, (_, _) => Approved(closing)), data));
        Assert.Equal("REPORT_DATABASE_READ", error.Code);
        Assert.DoesNotContain("private provider detail", error.ToString());
        var refused = new FileNotFoundException("No connection file.");
        Assert.Same(refused, await Assert.ThrowsAsync<FileNotFoundException>(() =>
            report.WithDatabaseAsync(new ReportDatabase(tables, (_, _) => throw refused), data)));
    }

    [Fact]
    public async Task DatabaseReadConvertsExactColumnsToNumberFields() {
        using var source = DatabaseReport("{Items.Label} = 'Ready'", key: CrystalSavedFieldType.Number);
        var report = CrystalReport.Load(source);
        using var values = report.CreateDataTable("Records");
        values.Columns[0].DataType = typeof(decimal);
        values.Rows.Add(19.99m, "Ready");
        var data = new ReportData();
        data.Parameters.Set("LanguageCode", 11d);
        var bound = await report.WithDatabaseAsync(new ReportDatabase(new Dictionary<string, string> { ["Items"] = "Inventory" },
            (_, _) => Approved(new ReportTestConnection(values))), data);
        using var records = bound.ToDataTable();
        Assert.Equal(19.99, Assert.IsType<double>(records.Rows[0]["Items.Code"]));
    }

    [Fact]
    public async Task DatabaseReadChecksWideIntegersBeforeAddingTypedRows() {
        using var source = DatabaseReport("{Items.Label} = 'Ready'", key: CrystalSavedFieldType.Int16);
        var report = CrystalReport.Load(source);
        using var values = report.CreateDataTable("Records");
        values.Columns[0].DataType = typeof(long);
        values.Rows.Add((long)short.MinValue, "Ready");
        values.Rows.Add((long)short.MaxValue, "Ready");
        var data = new ReportData();
        data.Parameters.Set("LanguageCode", 11d);
        var policy = new ReportDatabase(new Dictionary<string, string> { ["Items"] = "Inventory" },
            (_, _) => Approved(new ReportTestConnection(values)));
        var bound = await report.WithDatabaseAsync(policy, data);
        using var records = bound.ToDataTable();
        Assert.Equal(typeof(short), records.Columns["Items.Code"]!.DataType);
        Assert.Equal(short.MinValue, records.Rows[0]["Items.Code"]);
        Assert.Equal(short.MaxValue, records.Rows[1]["Items.Code"]);

        values.Rows.Add((long)short.MaxValue + 1, "Ready");
        var error = await Assert.ThrowsAsync<ReportException>(() => report.WithDatabaseAsync(policy, data));
        Assert.Equal("REPORT_DATABASE_SCHEMA", error.Code);
    }

    private static Task<DbConnection?> Approved(DbConnection? connection) => Task.FromResult(connection);

    private static (string, DbType, object?) Values(ReportQueryParameter parameter) => (parameter.Name, parameter.Type, parameter.Value);

    private static MemoryStream DatabaseReport(string predicate = "{Items.Code} >= {?LanguageCode}", bool join = false,
        CrystalSavedFieldType key = CrystalSavedFieldType.Int32) {
        byte[] flags = new byte[19];
        flags[2] = flags[10] = 1;
        var references = new List<byte[]>();
        if (predicate.Contains("{Items.Code}")) references.Add(Reference("Items.Code", 0, 0));
        if (predicate.Contains("{Items.Label}")) references.Add(Reference("Items.Label", 0, 1));
        if (predicate.Contains("{?LanguageCode}")) references.Add(Reference("?LanguageCode", 5, 0));
        byte[] selection = Record(0x0077, Record(0x0076,
            Record(0x0071, Name("Record Selection"), [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
            Word(references.Count), references.SelectMany(reference => reference).ToArray(), FormulaSource(predicate), [1], flags), new byte[4]);
        byte[] extra = join ? Calculated("Lookup key", "{Lookup.RefId}", CrystalSavedFieldType.Number,
            hasFormula: false, hasField: true, [Reference("Lookup.RefId", 0, 2)]) : [];
        return BlankSectionReport([.. Record(0x0064, Word(14), new byte[3]),
            .. DeclarativeDefinition(codeType: key, recordSelection: selection,
                extraFields: join ? Field("RefId", key) : null, extraFormulas: extra),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false, pageHeight: 6000)]);
    }
}
