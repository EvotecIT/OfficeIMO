using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

// The scoped DSL calls the same model methods as plain C#, so both must produce the same workbook.
public partial class Excel {
    private sealed record ScopeOrder(string Customer, double Total);

    private static readonly ScopeOrder[] ScopeOrders = {
        new("Contoso", 1250.5),
        new("Fabrikam", 980),
        new("Northwind", 1430.25)
    };

    [Fact]
    public void Scope_SheetsCellsRangesAndTypedTable_MatchPlainCalls() {
        using var plain = ExcelDocument.Create(Path.Combine(_directoryWithFiles, "ScopePlain.xlsx"));
        ExcelSheet orders = plain.AddSheet("Orders");
        orders.Cell("A1").Value("Revenue").Bold();
        orders.Cell(2, 1).Value(42);
        orders.AddTable(ScopeOrders, new OfficeTableOptions { Name = "Orders" }, row: 4).Style(ExcelTableStyle.TableStyleMedium9);
        orders.Range("B5:B7").NumberFormat("#,##0.00").Bold();
        plain.AddSheet("Notes").Cell("A1").Value("Generated nightly");

        using var scoped = ExcelDocument.Create(Path.Combine(_directoryWithFiles, "ScopeDsl.xlsx"), b => b
            .Sheet("Orders", s => s
                .Cell("A1", c => c.Value("Revenue").Bold())
                .Cell(2, 1, 42)
                .Table(ScopeOrders, new OfficeTableOptions { Name = "Orders" }, row: 4, configure: t => t.Style(ExcelTableStyle.TableStyleMedium9))
                .Range("B5:B7", r => r.NumberFormat("#,##0.00").Bold()))
            .Sheet("Notes", s => s.Cell("A1", "Generated nightly")));

        AssertSameWorkbook(plain, scoped);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Scope_TableKeepsPositionalConfigurationAndCancelsBeforeEditing(bool selectors) {
        using var data = new System.Data.DataTable("Orders");
        data.Columns.Add("Customer", typeof(string));
        data.Rows.Add("Contoso");
        (string Header, Func<ScopeOrder, object?> Selector)[] columns = { ("Customer", order => order.Customer) };
        int configured = 0;
        using var book = ExcelDocument.Create(Path.Combine(_directoryWithFiles, $"ScopeTable{selectors}.xlsx"), b => b.Sheet("Orders", sheet => {
            void Configure(ExcelTableScope table) {
                table.Style(ExcelTableStyle.TableStyleMedium9);
                configured++;
            }

            var cancelled = new System.Threading.CancellationToken(true);
            Assert.ThrowsAny<OperationCanceledException>(() => {
                if (selectors) sheet.Table(ScopeOrders, columns, null, 1, 1, Configure, cancelled);
                else sheet.Table(data, null, 1, 1, Configure, cancelled);
            });
            Assert.Empty(sheet.Model.GetTables());
            Assert.Equal(0, configured);

            if (selectors) sheet.Table(ScopeOrders, columns, null, 1, 1, Configure);
            else sheet.Table(data, null, 1, 1, Configure);
            Assert.Equal(ExcelTableStyle.TableStyleMedium9, sheet.Model.Table(Assert.Single(sheet.Model.GetTables()).Name).Style);
        }));
        Assert.Equal(1, configured);
    }

    [Fact]
    public void Scope_ChartFromRange_MatchesPlainCalls() {
        using var plain = ExcelDocument.Create(Path.Combine(_directoryWithFiles, "ScopeChartPlain.xlsx"));
        ExcelSheet data = plain.AddSheet("Data");
        data.Cell("A1").Value("Quarter");
        data.Cell("B1").Value("Revenue");
        data.Cell("A2").Value("Q1");
        data.Cell("B2").Value(10);
        data.Cell("A3").Value("Q2");
        data.Cell("B3").Value(14);
        data.AddChart(OfficeChartType.ColumnClustered, "A1:B3").Title("Revenue by quarter");

        using var scoped = ExcelDocument.Create(Path.Combine(_directoryWithFiles, "ScopeChartDsl.xlsx"), b => b
            .Sheet("Data", s => s
                .Cell("A1", "Quarter").Cell("B1", "Revenue")
                .Cell("A2", "Q1").Cell("B2", 10)
                .Cell("A3", "Q2").Cell("B3", 14)
                .Chart(OfficeChartType.ColumnClustered, "A1:B3", configure: c => c.Title("Revenue by quarter"))));

        AssertSameWorkbook(plain, scoped);
    }

    [Fact]
    public void Scope_ChartAtCellAndFrozenRows_MatchOptionsAndView() {
        OfficeChartData revenue = OfficeChartData.From(ScopeOrders, order => order.Customer, OfficeSeries.From(ScopeOrders, order => order.Total, "Revenue"));
        using var plain = ExcelDocument.Create(Path.Combine(_directoryWithFiles, "ScopeAtPlain.xlsx"));
        ExcelSheet sheet = plain.AddSheet("Orders");
        sheet.AddChart(OfficeChartType.ColumnClustered, revenue, new ExcelChartOptions { Row = 2, Column = 7 });
        sheet.View.Freeze(topRows: 1);

        using var scoped = ExcelDocument.Create(Path.Combine(_directoryWithFiles, "ScopeAtDsl.xlsx"), b => b
            .Sheet("Orders", s => s
                .Chart(OfficeChartType.ColumnClustered, revenue, configure: c => c.At("G2"))
                .FreezeRows(1)));

        AssertSameWorkbook(plain, scoped);
        Assert.Throws<ArgumentException>(() => scoped.Sheets[0].Charts.Single().At("2G"));
    }

    [Fact]
    public void Scope_CreateWithCompose_LeavesSavingToTheCaller() {
        string filePath = Path.Combine(_directoryWithFiles, "ScopeNotSaved.xlsx");
        File.Delete(filePath);

        using (var book = ExcelDocument.Create(filePath, b => b.Sheet("Draft", s => s.Cell("A1", "Pending")))) {
            Assert.False(File.Exists(filePath));
            book.Save();
        }

        using var loaded = ExcelDocument.Load(filePath);
        Assert.Equal("Pending", loaded.Sheets.Single().Cell("A1").GetValue<string>());
    }

    private static readonly Regex ScopeRandomGuid = new("\\{?[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\\}?");

    [Fact]
    public void Scope_ChartWithNullOptions_MatchesPlainCall() {
        var data = new OfficeChartData(new[] { "Q1", "Q2" }, new[] { new OfficeSeries("Revenue", new[] { 12d, 9d }) });
        using var plain = ExcelDocument.Create(Path.Combine(_directoryWithFiles, "ScopeNullChartPlain.xlsx"));
        plain.AddSheet("Data").AddChart(OfficeChartType.ColumnClustered, data, null);

        using var scoped = ExcelDocument.Create(Path.Combine(_directoryWithFiles, "ScopeNullChartDsl.xlsx"), b => b
            .Sheet("Data", s => s.Chart(OfficeChartType.ColumnClustered, data, null)));

        AssertSameWorkbook(plain, scoped);
    }

    [Fact]
    public void Scope_ComposeFailure_ReleasesTheWorkbookWithoutSavingIt() {
        string filePath = Path.Combine(_directoryWithFiles, "ScopeComposeFailure.xlsx");
        File.Delete(filePath);
        ExcelDocument? captured = null;

        Assert.Throws<FormatException>(() => ExcelDocument.Create(filePath, b => {
            captured = b.Model;
            b.Sheet("Partial");
            throw new FormatException("compose failed");
        }, new ExcelCreateOptions { PersistenceMode = OfficeDocumentPersistenceMode.SaveOnDispose }));

        Assert.Throws<ObjectDisposedException>(() => captured!.Save());
        Assert.False(File.Exists(filePath));
    }

    private static void AssertSameWorkbook(ExcelDocument expected, ExcelDocument actual) =>
        OpenXmlComparableParts.AssertSame(Bytes(expected), Bytes(actual), RemoveGeneratedIds);

    private static byte[] Bytes(ExcelDocument document) {
        using var output = new MemoryStream();
        document.Save(output);
        return output.ToArray();
    }

    // Generated GUIDs are random per write, and chart axis ids come from a counter shared by every chart the process creates.
    private static void RemoveGeneratedIds(XDocument xml) {
        foreach (XElement element in xml.Descendants()) {
            foreach (XAttribute attribute in element.Attributes()) attribute.Value = ScopeRandomGuid.Replace(attribute.Value, "{GUID}");
            if (element.Name.LocalName is "axId" or "crossAx") element.SetAttributeValue("val", "axis");
        }
        foreach (XText text in xml.DescendantNodes().OfType<XText>()) text.Value = ScopeRandomGuid.Replace(text.Value, "{GUID}");
    }
}
