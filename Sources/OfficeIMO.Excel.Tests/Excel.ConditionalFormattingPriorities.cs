using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls.Model;
using Xunit;

namespace OfficeIMO.Tests;

public class ExcelConditionalFormattingPriorities {
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    private static readonly XNamespace Xm = "http://schemas.microsoft.com/office/excel/2006/main";

    [Theory]
    [InlineData(ExcelFileFormat.Xlsx)]
    [InlineData(ExcelFileFormat.Xlsb)]
    [InlineData(ExcelFileFormat.Xls)]
    public void AddedAndReorderedRulesKeepTheirPrioritiesInTheSavedFile(ExcelFileFormat format) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell("A1").Value(5);
        ExcelConditionalFormat first = sheet.Range("A1").ConditionalFormat().Formula("A1>1", OfficeColor.Red);
        ExcelConditionalFormat second = sheet.Range("A1").ConditionalFormat().Formula("A1>2", OfficeColor.Green);
        ExcelConditionalFormat third = sheet.Range("A1").ConditionalFormat().Formula("A1>3", OfficeColor.Blue);
        Assert.Equal(new[] { "A1>1", "A1>2", "A1>3" }, SavedOrder(document, format));

        sheet.ReorderConditionalFormattingRules(new[] { second, third, first });
        Assert.Equal(new[] { "A1>2", "A1>3", "A1>1" }, SavedOrder(document, format));
    }

    [Fact]
    public void SavingRepairsOnlyUnusablePrioritiesOfAnOpenedWorkbook() {
        using var package = new MemoryStream();
        using (ExcelDocument source = ExcelDocument.Create()) {
            source.AddSheet("Data").Cell("A1").Value(5);
            source.Save(package);
        }
        // File order differs from priority order, 12 occurs twice and one rule has no priority.
        EditWorksheet(package, worksheet => worksheet.Add(
            Rules(("A1>9", "9"), ("A1>2", "2"), ("A1>0", null), ("A1>12", "12"), ("A1>120", "12")),
            new XElement(Main + "extLst", new XElement(Main + "ext", new XAttribute("uri", "{78C0D931-6437-407d-A8EE-F0AAD7539E65}"),
                new XElement(X14 + "conditionalFormattings",
                    ExtensionRule("A1>5", "5"), ExtensionRule("A1>90", "9"))))));

        package.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(package);
        document.PreflightWorkbook();
        using var saved = new MemoryStream();
        document.Save(saved);

        saved.Position = 0;
        using ExcelDocument reopened = ExcelDocument.Load(saved);
        Assert.Equal(new[] { ("A1>2", 2), ("A1>5", 5), ("A1>9", 9), ("A1>90", 10), ("A1>12", 12), ("A1>120", 13), ("A1>0", 14) },
            reopened["Data"].GetConditionalFormattingRules().OrderBy(rule => rule.Priority).Select(rule => (rule.Formulas[0], rule.Priority)));
    }

    [Fact]
    public void RuleWithoutPriorityFollowsAnExplicitOneAndExhaustedNumbersStartAgain() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        // Zero stands for no priority, and another object for the same sheet sees the same rules.
        ExcelSheet same = document["Data"];
        Assert.Equal(1, sheet.Range("B1").ConditionalFormat().Formula("B1>1", priority: 0).Priority);
        Assert.Equal(2, same.Range("B1").ConditionalFormat().Formula("B1>2").Priority);
        ExcelConditionalFormat third = sheet.Range("B1").ConditionalFormat().Formula("B1>3");
        Assert.Equal(3, third.Priority);
        foreach (ExcelConditionalFormat rule in sheet.GetConditionalFormattingRules().ToList()) sheet.RemoveConditionalFormattingRule(rule);
        ExcelRangeConditionalFormattingBuilder rules = sheet.Range("A1").ConditionalFormat();
        rules.Formula("A1>1");
        rules.Formula("A1>2", priority: 10);
        Assert.Equal(11, rules.Formula("A1>3").Priority);
        ExcelConditionalFormat last = rules.Formula("A1>4", priority: int.MaxValue);
        Assert.Equal(5, rules.Formula("A1>5").Priority);
        // The rule was read before the numbers started again; updating it must not bring the old one back.
        last.StopIfTrue = true;
        sheet.UpdateConditionalFormattingRule(last);
        Assert.Equal(4, last.Priority);
        Assert.Equal(new[] { 1, 2, 3, 4, 5 }, sheet.GetConditionalFormattingRules().Select(rule => rule.Priority).OrderBy(priority => priority));
    }

    [Theory]
    [InlineData(null, null, "A1>1", "A1>2")]
    [InlineData("-2", "-1", "A1>1", "A1>2")]
    [InlineData(null, "2147483647", "A1>2", "A1>1")]
    public void NewRuleFollowsRulesWithoutAUsablePriority(string? first, string? second, params string[] order) {
        using var package = new MemoryStream();
        using (ExcelDocument source = ExcelDocument.Create()) {
            source.AddSheet("Data").Cell("A1").Value(5);
            source.Save(package);
        }
        EditWorksheet(package, worksheet => worksheet.Add(Rules(("A1>1", first), ("A1>2", second))));

        package.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(package);
        document["Data"].Range("A1").ConditionalFormat().Formula("A1>3");

        Assert.Equal(order.Append("A1>3"), SavedOrder(document, ExcelFileFormat.Xlsx));
    }

    [Fact]
    public void AnXlsRuleWithPriorityZeroKeepsItsLook() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        OfficeIMO.Excel.LegacyXls.Projection.LegacyXlsConditionalFormattingProjector.Project(sheet, new LegacyXlsConditionalFormatting(
            LegacyXlsConditionalFormattingType.Formula, null, "A1>1", null, new[] { "A1" }, priority: 0,
            differentialFormat: new LegacyXlsDifferentialFormat(0, 1, "FFFF0000", null, 0, 0)));

        Assert.NotNull(Assert.Single(sheet.GetConditionalFormattingRules()).DifferentialFormatId);
    }

    [Fact]
    public void SavingRepairsASheetThatOnlyHasOffice2010Rules() {
        using var package = new MemoryStream();
        using (ExcelDocument source = ExcelDocument.Create()) {
            source.AddSheet("Data").Cell("A1").Value(5);
            source.Save(package);
        }
        EditWorksheet(package, worksheet => worksheet.Add(
            new XElement(Main + "extLst", new XElement(Main + "ext", new XAttribute("uri", "{78C0D931-6437-407d-A8EE-F0AAD7539E65}"),
                new XElement(X14 + "conditionalFormattings",
                    ExtensionRule("A1>1", "2147483646"), ExtensionRule("A1>2", "2147483646"), ExtensionRule("A1>3", "0"))))));

        package.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(package);
        document.PreflightWorkbook();

        Assert.Equal(new[] { ("A1>1", 1), ("A1>2", 2), ("A1>3", 3) },
            document["Data"].GetConditionalFormattingRules().OrderBy(rule => rule.Priority).Select(rule => (rule.Formulas[0], rule.Priority)));
    }

    [Fact]
    public void XlsFilesStoreRulesOfSeveralRangesInTheOrderTheyApply() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Range("A1:A3").ConditionalFormat().Formula("A1>1", priority: 1);
        sheet.Range("A1:A2").ConditionalFormat().Formula("A1>2", priority: 2);
        // The .xls format has no room for this priority, so the rules get other numbers there.
        sheet.Range("A1:A4").ConditionalFormat().Formula("A1>3", priority: 70000);
        using var package = new MemoryStream();
        document.Save(package);
        // One range has the first and the last rule.
        EditWorksheet(package, worksheet => {
            XElement[] ranges = worksheet.Elements(Main + "conditionalFormatting").ToArray();
            XElement Range(string reference) => ranges.Single(range => (string?)range.Attribute("sqref") == reference);
            Range("A1:A3").Add(Range("A1:A4").Elements());
            Range("A1:A4").Remove();
        });

        package.Position = 0;
        using ExcelDocument opened = ExcelDocument.Load(package);
        using var saved = new MemoryStream();
        opened.Save(saved, new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
        saved.Position = 0;
        using ExcelDocument reopened = ExcelDocument.Load(saved);

        // Each rule is stored before those read from the file so far, so the list shows the file from its end.
        Assert.Equal(new[] { "A1>3", "A1>2", "A1>1" }, reopened["Data"].GetConditionalFormattingRules().Select(rule => rule.Formulas[0].TrimStart('=')));
    }

    private static string[] SavedOrder(ExcelDocument document, ExcelFileFormat format) {
        using var stream = new MemoryStream();
        document.Save(stream, new ExcelSaveOptions { Format = format });
        stream.Position = 0;
        using ExcelDocument reopened = ExcelDocument.Load(stream);
        IReadOnlyList<ExcelConditionalFormat> rules = reopened["Data"].GetConditionalFormattingRules();
        Assert.Equal(new[] { 1, 2, 3 }, rules.Select(rule => rule.Priority).OrderBy(priority => priority));
        return rules.OrderBy(rule => rule.Priority).Select(rule => rule.Formulas[0].TrimStart('=')).ToArray();
    }

    private static XElement Rules(params (string Formula, string? Priority)[] rules) =>
        new(Main + "conditionalFormatting", new XAttribute("sqref", "A1"), rules.Select(rule => new XElement(Main + "cfRule",
            new XAttribute("type", "expression"), rule.Priority == null ? null : new XAttribute("priority", rule.Priority),
            new XElement(Main + "formula", rule.Formula))));

    private static XElement ExtensionRule(string formula, string priority) =>
        new(X14 + "conditionalFormatting", new XElement(X14 + "cfRule", new XAttribute("type", "expression"),
            new XAttribute("priority", priority), new XAttribute("id", "{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}"),
            new XElement(Xm + "f", formula)), new XElement(Xm + "sqref", "A1"));

    private static void EditWorksheet(MemoryStream package, Action<XElement> edit) {
        using var zip = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true);
        ZipArchiveEntry entry = zip.GetEntry("xl/worksheets/sheet1.xml")!;
        XElement worksheet;
        using (Stream input = entry.Open()) worksheet = XElement.Load(input);
        edit(worksheet);
        entry.Delete();
        using Stream output = zip.CreateEntry("xl/worksheets/sheet1.xml").Open();
        worksheet.Save(output);
    }
}
