using System.Data;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void NativeDetailLinkBindsAnOtherwiseUnreferencedParentField() {
        var (report, decodedBytes) = LinkedDetailReport();
        using var source = report;
        var limits = new OfficeLegacyImportLimits { MaxResourceBytes = decodedBytes };

        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 240, limits);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Lines.LineNum", typeof(int));
        rows.Rows.Add(42, "First row", 18);
        rows.Rows.Add(43, "Second row", 25);
        var options = new ReportRunOptions { Data = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 9);

        var data = definition.Compile(ReportOutputs.TabularXlsx).Prepare(options).Run();

        Assert.Equal(new[] { 18, 25 }, Assert.Single(data.Tables).Rows.Cast<DataRow>().Select(row => Assert.IsType<int>(row["Lines.LineNum"])));
        var print = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", print.Code);
        Assert.Contains("DetailSerials", print.Message);
    }

    [Theory]
    [InlineData("Formula", 2, "consistent qualified reference")]
    [InlineData("Embedded text", 2, "consistent qualified reference")]
    [InlineData(null, 3, "Unresolved subreport link")]
    public void RootBindingRejectsAConflictingQualifierOrAnInvalidLinkOrdinal(string? conflict, int ordinal, string diagnostic) {
        var (report, _) = LinkedDetailReport(conflict, ordinal);
        using var source = report;

        var error = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(source, [], useSavedData: false, 240));

        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains(diagnostic, error.Message);
    }

    private static (MemoryStream Report, int DefinitionBytes) LinkedDetailReport(string? conflict = null, int ordinal = 2) {
        byte[] formulas = [.. FooterVisibilityFormula("Code", 0, table: "Items"),
            .. (conflict == "Formula" ? Calculated("Line", "{Different.LineNum}", CrystalSavedFieldType.Number, false, true,
                [Reference("Different.LineNum", 0, 2)]) : [])];
        byte[] root = [.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, extraFormulas: formulas,
            extraFields: Field("LineNum", CrystalSavedFieldType.Int32)),
            .. (conflict == "Embedded text" ? Record(0x00c4, Reference("Different.LineNum", 0, 2), new byte[10], Word(2), [0]) : []),
            .. Record(0x0086),
            .. Record(0x00ff, Record(0x00fe, [4, 0, 1, 0, 0, 0, 1, 0, 1, .. new byte[14], 255, 255, 255, 255,
                0, 1, .. new byte[9], 1, .. new byte[14]]), FooterUnsetReferences(14)),
            .. Record(0x0095, Record(0x008c, Dword(400), Word(0), Word(1), Name("DetailSerials"))),
            .. Record(0x00ff, Record(0x00fe, [4, 0, 1, 0, 1, 0, 0, 0, 1, 0, 0, 0, 0, 0, 1, .. new byte[8],
                255, 255, 255, 255, 0, 1, .. new byte[9], 1, .. new byte[14]]),
                Reference("@Section_Visibility", 1, 7), FooterUnsetReferences(13)),
            .. LinkedObject("Serials", 1, 21, Reference("Lines.LineNum", 0, ordinal), detail: true),
            .. Record(0x0096), .. Record(0x0087)];
        byte[] child = [.. Record(0x0064, Word(12), new byte[5], Name("Serial detail")),
            .. Field("Quantity", CrystalSavedFieldType.Int32), .. LanguageParameter("Line", 21)];
        return (new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(root)),
            new OfficeCompoundStream("PromptManager", new byte[16]),
            new OfficeCompoundStream("Subdocument 1/Contents", DefinitionStream(child))
        ])), root.Length + child.Length);
    }
}
