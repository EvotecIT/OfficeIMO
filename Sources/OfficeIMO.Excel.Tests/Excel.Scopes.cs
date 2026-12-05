using System.IO.Compression;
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
        data.AddChart(OfficeChartType.Column, "A1:B3").Title("Revenue by quarter");

        using var scoped = ExcelDocument.Create(Path.Combine(_directoryWithFiles, "ScopeChartDsl.xlsx"), b => b
            .Sheet("Data", s => s
                .Cell("A1", "Quarter").Cell("B1", "Revenue")
                .Cell("A2", "Q1").Cell("B2", 10)
                .Cell("A3", "Q2").Cell("B3", 14)
                .Chart(OfficeChartType.Column, "A1:B3", configure: c => c.Title("Revenue by quarter"))));

        AssertSameWorkbook(plain, scoped);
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
    private static readonly Regex ScopeRandomRelationshipId = new("\"R[0-9a-f]{16}\"");
    // Chart axis ids come from a counter shared by every chart the process creates.
    private static readonly Regex ScopeChartAxisId = new("<c:(axId|crossAx) val=\"[0-9]+\"");

    private static void AssertSameWorkbook(ExcelDocument expected, ExcelDocument actual) {
        Dictionary<string, string> left = ReadWorkbookParts(expected);
        Dictionary<string, string> right = ReadWorkbookParts(actual);
        Assert.Equal(left.Keys.OrderBy(k => k, StringComparer.Ordinal), right.Keys.OrderBy(k => k, StringComparer.Ordinal));
        foreach (KeyValuePair<string, string> part in left) {
            Assert.True(part.Value == right[part.Key], $"Part {part.Key} differs.\nPlain: {part.Value}\nScoped: {right[part.Key]}");
        }
    }

    // XML parts of the workbook, without docProps (timestamps) and with generated GUIDs, relationship ids and chart axis ids masked.
    private static Dictionary<string, string> ReadWorkbookParts(ExcelDocument document) {
        using var output = new MemoryStream();
        document.Save(output);
        var parts = new Dictionary<string, string>(StringComparer.Ordinal);
        using var archive = new ZipArchive(new MemoryStream(output.ToArray()), ZipArchiveMode.Read);
        foreach (ZipArchiveEntry entry in archive.Entries) {
            if (!entry.FullName.EndsWith(".xml", StringComparison.Ordinal) && !entry.FullName.EndsWith(".rels", StringComparison.Ordinal)) continue;
            if (entry.FullName.StartsWith("docProps/", StringComparison.Ordinal)) continue;
            using Stream stream = entry.Open();
            XDocument xml = XDocument.Load(stream);
            if (xml.Root is { } relationships && relationships.Name.LocalName == "Relationships") {
                // Relationship order carries no meaning; compare the entries by target.
                relationships.ReplaceNodes(relationships.Elements().OrderBy(e => (string?)e.Attribute("Target"), StringComparer.Ordinal).ToList());
            }
            string text = ScopeRandomGuid.Replace(xml.ToString(SaveOptions.DisableFormatting), "{GUID}");
            text = ScopeRandomRelationshipId.Replace(text, "\"R\"");
            parts[entry.FullName] = ScopeChartAxisId.Replace(text, "<c:$1 val=\"0\"");
        }
        return parts;
    }
}
