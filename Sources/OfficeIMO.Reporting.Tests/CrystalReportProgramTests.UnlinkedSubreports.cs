using System.Data;
using OfficeIMO.Core.Internal;
using OfficeIMO.Excel;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false, "Crystal definition record 008f")]
    [InlineData(true, "on-demand subreport 'ChildPlacement'")]
    public void UnlinkedNativeChildLeavesSelectedParentRowsAvailable(bool onDemand, string printReason) {
        using var report = UnlinkedParentReport(onDemand);
        var (definition, _) = CrystalReport.LoadReport(report, [], false, 240);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(42.25d, "Keep");
        rows.Rows.Add(900d, "Omit");
        var options = new ReportData {
            Tables = { ["Records"] = rows },
            SubreportResolver = (_, _) => throw new InvalidOperationException("Parent data ran the child report.")
        };
        options.Parameters.Set("LanguageCode", 9);
        var result = definition.Compile(ReportOutputs.ExcelData).Prepare(options).Run();
        var record = Assert.Single(result.Tables.Single().Rows.Cast<DataRow>());
        Assert.Equal(42.25d, Assert.IsType<double>(record["Items.Code"]));
        Assert.Equal("Keep", record["Items.Label"]);
        using var xlsx = new MemoryStream();
        result.SaveAsTabularXlsx(xlsx);
        xlsx.Position = 0;
        using var workbook = ExcelDocument.Load(xlsx);
        var sheet = workbook.GetSheet("Records");
        Assert.Equal(42.25d, sheet.Cell(2, 1).GetValue<double>());
        Assert.Equal("Keep", sheet.Cell(2, 2).GetValue<string>());

        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains(printReason, failure.Message);

        report.Position = 0;
        var inspected = CrystalReport.InspectReport(report, [], 240);
        Assert.Null(inspected.DataDiagnostic);
        Assert.Equal(1, inspected.Features[CrystalReportFeature.SubreportObject]);
        Assert.Equal(failure.Message, inspected.PrintDiagnostic?.Message);

        report.Position = 0;
        var exchange = Assert.Throws<ReportException>(() => CrystalReport.ReadLinkedDataPlan(report, []));
        Assert.Equal("CRYSTAL_SUBREPORT_UNSUPPORTED", exchange.Code);
    }

    [Theory]
    [InlineData(true, "0105")]
    [InlineData(false, "Print-time counter declaration")]
    public void UnlinkedNativeChildDoesNotHideDetachedLinksOrSharedParentState(bool detachedLink, string reason) {
        using var report = UnlinkedParentReport(onDemand: false, detachedLink: detachedLink, sharedFormula: !detachedLink);
        var failure = Assert.Throws<ReportException>(() => CrystalReport.LoadReport(report, [], false, 240));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.Contains(reason, failure.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData(true, "Nested subreport object or link")]
    [InlineData(false, "Subreport placements exceed the section object count")]
    public void UnlinkedNativeChildRejectsNestedOrUndeclaredObjects(bool nestedChild, string reason) {
        using var report = UnlinkedParentReport(onDemand: false, nestedChild: nestedChild, sectionObjectCount: nestedChild ? 1 : 0);
        var failure = Assert.Throws<ReportException>(() => CrystalReport.LoadReport(report, [], false, 240));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.Contains(reason, failure.Message);
    }

    private static MemoryStream UnlinkedParentReport(bool onDemand, bool detachedLink = false, bool sharedFormula = false,
        bool nestedChild = false, int sectionObjectCount = 1, byte[]? parent = null, OfficeCompoundStream[]? saved = null) {
        ushort section = onDemand ? (ushort)0x008d : (ushort)0x008f;
        byte[] selection = Formula("Record Selection", 1, "{Items.Label} = \"Keep\"",
            dependency: Reference("Items.Label", 0, 1), flags: [0, 0, 1, .. new byte[7], 1, .. new byte[8]]);
        byte[] source = [
            .. (sharedFormula ? Calculated("SharedTotal", "WhilePrintingRecords; Shared NumberVar Total; Total",
                CrystalSavedFieldType.Number, false, false, [], printCounter: true) : []),
            .. parent ?? DeclarativeDefinition(codeType: CrystalSavedFieldType.Number, recordSelection: selection),
            .. Record(section, Record(0x008c, Dword(240), Word(0), Word(sectionObjectCount), Name("ChildSection"))),
            .. UnlinkedPlacement("ChildPlacement", 1, onDemand, detachedLink),
            .. Record((ushort)(section + 1))
        ];
        byte[] child = [.. Record(0x0064, Word(12), new byte[5], Name("Child definition")),
            .. DeclarativeDefinition(languageAlias: "LocalLanguage"), .. (nestedChild ? Record(0x00a3) : [])];
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(source)),
            .. saved ?? [new OfficeCompoundStream("PromptManager", new byte[16])],
            new OfficeCompoundStream("Subdocument 1/Contents", DefinitionStream(child)),
            new OfficeCompoundStream("Subdocument 1/PromptManager", new byte[16])
        ]));
    }

    private static byte[] UnlinkedPlacement(string objectName, int subdocument, bool onDemand, bool detachedLink = false,
        byte option = 0) => [
            .. Record(0x00a3, Record(0x009e, Dword(1200), Dword(240), new byte[8], Name(objectName)), Dword(subdocument),
                [0, 1, 0, (byte)(onDemand ? 1 : 0), 0, 0, 0, 1, 0, 0, 255, 255, 0, 0, 0, 1, 0, 0, 255, 255, 0, option]),
            .. Record(0x00be), .. Record(0x00fd), .. Record(0x00ed), .. Record(0x0101), .. Record(0x0008), .. Record(0x0102),
            .. Record(0x0104, Record(0x0103, Word(0))),
            .. (detachedLink ? Record(0x0106, Word(0), Reference("?LanguageCode", 5, 0), Word(1)) : []),
            .. Record(0x0105), .. Record(0x00a4)
        ];
}
