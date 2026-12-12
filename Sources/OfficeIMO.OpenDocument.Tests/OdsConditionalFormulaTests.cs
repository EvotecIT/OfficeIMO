using System.Diagnostics;
using Xunit;

namespace OfficeIMO.OpenDocument.Tests;

public sealed class OdsConditionalFormulaTests {
    private static readonly (string Expression, double? Expected)[] Cases = {
        ("SUM(amounts)", 7),
        ("DATE(2024;3;1)-[.A3]", 1),
        ("DAY([.A3]+1)+MONTH([.A3])+YEAR([.A3])", 2027),
        ("IF(AND(amounts;NOT(FALSE()));42;1/0)", 42),
        ("IF(OR(0;FALSE());1/0;9)", 9),
        ("IF(AND(0;1/0);1;0)", null),
        ("IF(AND(\"bad\";1);1;0)", null),
        ("IF(1;1/0;9)", null),
        ("SUM(loop)", null),
        ("IF(1;5;SUM([.A1:.A500]))", 5),
        ("IF(0;[.B11];3)", 3),
        ("DATE(2024;2;30)-DATE(2024;2;28)", 2),
        ("IF(1;;9)", 0),
        ("IF(0;1;)", 0),
        ("IF(IF(1);11;22)", 11),
        ("IF(IF(0);11;22)", 22)
    };

    private static OdsDocument Workbook() {
        var document = OdsDocument.Create();
        var sheet = document.AddSheet("Data");
        sheet.Cell(0, 0).Number(7);
        sheet.Cell(1, 0).Text("bad");
        sheet.Cell(2, 0).Date(new DateTime(2024, 2, 29));
        document.AddNamedRange("Amounts", "$Data.$A$1:.$A$2");
        document.AddNamedRange("Loop", "$Data.$B$9");
        for (int i = 0; i < Cases.Length; i++) sheet.Cell(i, 1).Formula = "of:=" + Cases[i].Expression;
        return document;
    }

    [Theory]
    [InlineData("0001-01-01+01:00", 1)]
    [InlineData("1904-01-01-14:00", 1904)]
    public void YearUsesTheOriginWithoutConvertingToUtc(string origin, int expected) {
        var document = Workbook();
        SetOrigin(document, origin);
        var result = OdsFormulaEvaluator.EvaluateExpression(document, "Data", "of:=YEAR(0)");
        Assert.True(result.Success, result.Error);
        Assert.Equal(expected, result.Value.AsNumber());
    }

    [Theory]
    [InlineData("1904-01-01")]
    [InlineData("1904-01-01Z")]
    [InlineData("1904-01-01+13:00")]
    public void DateOriginUsesTheAuthoredCalendarDay(string origin) {
        var document = Workbook();
        SetOrigin(document, origin);
        document.Sheets.Single().Cell(2, 0).Date(new DateTime(1904, 1, 2));
        Assert.Equal(1, OdsFormulaEvaluator.EvaluateExpression(document, "Data", "of:=[.A3]").Value.AsNumber());
        Assert.Equal(2, OdsFormulaEvaluator.EvaluateExpression(document, "Data", "of:=DATE(1904;1;3)").Value.AsNumber());
    }

    private static void SetOrigin(OdsDocument document, string origin) {
        var table = OdfNamespaces.Table;
        document.Package.GetXml("content.xml").Descendants(OdfNamespaces.Office + "spreadsheet").Single()
            .AddFirst(new System.Xml.Linq.XElement(table + "calculation-settings",
                new System.Xml.Linq.XElement(table + "null-date", new System.Xml.Linq.XAttribute(table + "date-value", origin))));
    }

    [Fact]
    public void EvaluatesNamesDatesAndLogicalBranches() {
        var document = Workbook();
        for (int i = 0; i < Cases.Length; i++) {
            var result = OdsFormulaEvaluator.EvaluateCell(document, "Data", i, 1);
            if (Cases[i].Expected is double number) {
                Assert.True(result.Success, Cases[i].Expression + " " + result.Error);
                Assert.Equal(number, result.Value.AsNumber());
            } else Assert.False(result.Success, Cases[i].Expression);
        }
    }

    [Fact]
    public void OnlySelectedBranchesReadDependenciesAndFailuresKeepCaches() {
        var document = Workbook();
        var sheet = document.Sheets.Single();
        var cell = sheet.Cell(0, 1);
        cell.Formula = "of:=IF(0;SUM(amounts);IF(1;17;[.B1]))";
        var options = new OdsFormulaEvaluationOptions { MaximumRangeCells = 1 };
        Assert.Equal(17, OdsFormulaEvaluator.EvaluateCell(document, "Data", 0, 1, options).Value.AsNumber());
        cell.Formula = "of:=IF(1;SUM(amounts);17)";
        cell.Number(81);
        var report = document.Recalculate(options);
        Assert.Contains(report.Diagnostics, d => d.Row == 0 && d.Column == 1 && d.Message.Contains("range-cell"));
        Assert.Equal(81, cell.Value.AsDouble());
        Assert.Equal("of:=IF(1;SUM(amounts);17)", cell.Formula);
    }

#if NET10_0_OR_GREATER
    [Fact]
    public void CompareUncachedWorkbookWithCalc() {
        string? executable = Environment.GetEnvironmentVariable("OFFICEIMO_TEST_SOFFICE");
        if (string.IsNullOrWhiteSpace(executable)) return;
        var directory = Directory.CreateTempSubdirectory();
        try {
            var document = Workbook();
            string path = Path.Combine(directory.FullName, "values.ods");
            document.Save(path);
            var start = new ProcessStartInfo(executable) {
                UseShellExecute = false,
                ArgumentList = {
                    "-env:UserInstallation=" + new Uri(Path.Combine(directory.FullName, "profile")).AbsoluteUri,
                    "--headless", "--convert-to", "csv", "--outdir", directory.FullName, path
                }
            };
            using var process = Process.Start(start)!;
            if (!process.WaitForExit(60000)) {
                process.Kill(true);
                throw new TimeoutException();
            }
            Assert.Equal(0, process.ExitCode);
            var rows = File.ReadAllLines(Path.ChangeExtension(path, "csv"));
            for (int i = 0; i < Cases.Length; i++) {
                var result = OdsFormulaEvaluator.EvaluateCell(document, "Data", i, 1);
                string actual = rows[i].Split(',').Last();
                if (result.Success) Assert.Equal(result.Value.AsText(), actual);
                else if (result.Error!.Contains("Cyclic")) Assert.Equal("Err:522", actual);
                else if (result.Error.Contains("Division by zero")) Assert.Equal("#DIV/0!", actual);
                else {
                    Assert.Contains("numeric", result.Error);
                    Assert.Equal("#VALUE!", actual);
                }
            }
        } finally { directory.Delete(true); }
    }
#endif
}
