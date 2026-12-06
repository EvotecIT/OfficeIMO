using System.Data;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    private const string NamedGroupAmount = "Accounts.Amount";

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NamedCurrencyGroupsUseAuthoredOrderLabelsAndExactConditions(bool compactGroupBands) {
        var definition = ReadNamedCurrencyGroups(compactGroupBands: compactGroupBands);
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Columns.Add(NamedGroupAmount, typeof(decimal));
        rows.Rows.Add("H", 4m);
        rows.Rows.Add("A", 19.9999m);
        rows.Rows.Add("D", 5.0001m);
        rows.Rows.Add("N", DBNull.Value);
        rows.Rows.Add("C", 10m);
        rows.Rows.Add("B", 20m);
        rows.Rows.Add("E", 5m);
        rows.Rows.Add("G", 4.9999m);

        var output = definition.Compile(ReportOutputs.Pdf | ReportOutputs.DataXml)
            .Prepare(new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } }).Run();
        Assert.Equal(new[] { "Totals for Preferred:\t", "Totals for General:\t", "Totals for Budget:\t", "Totals for Other:\t" },
            output.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>().Select(text => text.Value));
        using var data = new MemoryStream();
        output.SaveAsDataXml(data);
        data.Position = 0;
        var dataset = Assert.Single(XDocument.Load(data).Root!.Elements("Dataset"));
        var groups = dataset.Descendants("Group").ToArray();
        Assert.Equal(new[] { "Preferred", "General", "Budget", "Other" }, groups.Select(group => (string?)group.Attribute("key")));
        Assert.Equal(new[] { "3", "1", "2", "2" }, groups.Select(group => (string?)group.Attribute("rowCount")));
        Assert.Equal(new[] { 49.9999m, 5.0001m, 8.9999m, 5m },
            groups.Select(group => (decimal)Assert.Single(group.Element("Summaries")!.Elements())));
        Assert.Equal(new[] { "A", "B", "C", "D", "G", "H", "E", "N" },
            dataset.Element("Rows")!.Elements().Select(row => row.Element("Value")!.Value));

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        Assert.DoesNotContain(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_GROUP_ORDER");
        rdl.Position = 0;
        var report = XDocument.Load(rdl).Root!;
        var ns = report.Name.Namespace;
        var groupExpression = Assert.Single(report.Descendants(ns + "GroupExpression"));
        Assert.Contains("CDec(Fields!Accounts_Amount.Value) >= 10D", groupExpression.Value);
        Assert.Contains("CDec(Fields!Accounts_Amount.Value) <= 10D", groupExpression.Value);
        Assert.Contains("IsNothing(Fields!Accounts_Amount.Value)", groupExpression.Value);
        Assert.Equal(groupExpression.Value, Assert.Single(groupExpression.Parent!.Parent!.Parent!
            .Element(ns + "SortExpressions")!.Descendants(ns + "Value")).Value);
        Assert.Contains(report.Descendants(ns + "Value"), value => value.Value.Contains("\"Preferred\", \"General\", \"Budget\", \"Other\""));
    }

    [Fact]
    public void NamedCurrencyGroupRejectsAConflictingGeneratedPredicate() {
        var issue = Assert.Throws<ReportException>(() => ReadNamedCurrencyGroups(conflictingOrder: true));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", issue.Code);
        Assert.Contains("Named group order predicate", issue.Message);
    }

    [Theory]
    [InlineData(true, 255)]
    [InlineData(false, 1)]
    public void NamedCurrencyGroupValidatesFixedAndDeferredNameStorage(bool deferredWidth, int nameLength) {
        if (deferredWidth) {
            _ = ReadNamedCurrencyGroups(deferredWidth: true).Compile(ReportOutputs.Pdf);
        } else {
            var issue = Assert.Throws<ReportException>(() => ReadNamedCurrencyGroups(nameLength: nameLength));
            Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", issue.Code);
            Assert.Contains("Named group label metadata width", issue.Message);
        }
    }

    [Fact]
    public void CompactGroupAreaPageBreakRequiresAnAttachedCondition() {
        var definition = ReadGroupCaption(inHeader: true, compactGroupBands: true, groupAreaBreak: true);
        var issue = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", issue.Code);
        Assert.Contains("Conditional group page break", issue.Message);
    }

    private static ReportDefinition ReadNamedCurrencyGroups(bool conflictingOrder = false, int nameLength = 255, bool deferredWidth = false,
        bool compactGroupBands = false) {
        const string field = "{" + NamedGroupAmount + "}";
        byte[] group = Record(0x00e5, Reference(NamedGroupAmount, 0, 1), [0, 3, 3], Name("Other"), Word(0), Word(0), Name("Other"),
            Reference("Group #1 Name", 4, 0), Reference("@Group #1 Order", 1, 1),
            ConvertHex("FFFF00000000000100000000000000010000FFFF0000000000010000FFFF000000010000FFFF00000000000000000000000000000000010000FFFF0000000000010000FFFF"),
            Word(0));
        byte[] records = [.. group, .. Record(0x00e7, Word(0), [3]),
            .. Record(0x00e9, Name("Preferred"), FormulaSource(field + " >= $10.00")),
            .. Record(0x00e9, Name("General"), FormulaSource(field + " in $5.0001 to $10.00")),
            .. Record(0x00e9, Name("Budget"), FormulaSource(field + " < $5.00")), .. Record(0x00e8), .. Record(0x00e6)];
        string openingThreshold = conflictingOrder ? "11.00" : "10.00";
        string source = $"if IsNull ({field}) then 0 else if {field} >= ${openingThreshold} then -4 " +
            $"else if {field} in $5.0001 to $10.00 then -3 else if {field} < $5.00 then -2 else 0";
        byte[] order = Formula("Group #1 Order", 5, source, [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8],
            Reference(NamedGroupAmount, 0, 1), [0, 0, 1, .. new byte[16]]);
        byte[] sort = Record(0x0029, Reference(GroupField, 0, 0), [0]);
        sort[3] = 1;
        byte[] groupName = Record(0x0079, Record(0x0071, [0, 0, 0, 1, 0, 11], Word(nameLength), Dword(1),
            [0, 0, deferredWidth ? (byte)1 : (byte)0], Word(deferredWidth ? 0xfffe : 2 * nameLength)), Word(0), [0, 0, 0, 0, 1, 0]);
        return ReadGroupCaption(inHeader: true, extraProgram: [.. Field("Amount", CrystalSavedFieldType.Currency),
            .. CurrencySummary(NamedGroupAmount, 1, inGroup: true), .. sort], groupRecords: records, groupOrder: order, groupName: groupName,
            compactGroupBands: compactGroupBands);

        static byte[] ConvertHex(string hex) => Enumerable.Range(0, hex.Length / 2)
            .Select(index => Convert.ToByte(hex.Substring(index * 2, 2), 16)).ToArray();
    }
}
