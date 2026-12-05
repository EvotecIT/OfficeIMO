using System.Data;
using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void NativeDiscountVisibilityUsesSelectedSummaryAndUnformattedCurrentValue() {
        using var source = DiscountVisibilityReport();
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Filter", typeof(string));
        rows.Rows.Add(0d, "Zero", "Use");
        rows.Rows.Add(0.004d, "Nonzero", "Use");
        rows.Rows.Add(DBNull.Value, "Missing", "Use");
        rows.Rows.Add(500d, "Excluded", "Skip");
        var options = new ReportRunOptions { Data = { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Parameters.Set("LanguageCode", 11d);
        options.Parameters.Set("ObjectId@", 13d);
        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml | ReportOutputs.TabularXlsx);
        var invoice = plan.Prepare(options);
        options.Parameters.Set("ObjectId@", 15d);
        var delivery = plan.Prepare(options).Run();
        options.Parameters.Set("ObjectId@", 13d);
        rows.Rows[1]["Items.Code"] = 0d;
        var zero = plan.Prepare(options).Run();

        var printed = invoice.Run();
        Assert.Collection(printed.Pages,
            first => Assert.Equal(new[] { "Discount", "Zero", "0.00", "Nonzero" }, Values(first)),
            second => Assert.Equal(new[] { "Discount", "Missing" }, Values(second)));
        Assert.Equal(new object[] { 0d, 0.004d, DBNull.Value }, Assert.Single(printed.Tables).Rows.Cast<DataRow>().Select(row => row["Items.Code"]));
        Assert.Equal(new[] { "Zero", "Nonzero", "Missing" }, delivery.Pages.SelectMany(Values));
        Assert.Equal(new[] { "Zero", "Nonzero", "Missing" }, zero.Pages.SelectMany(Values));

        using var pdf = new MemoryStream();
        printed.SaveAsPdf(pdf);
        pdf.Position = 0;
        using var rendered = PdfDocument.Load(pdf);
        Assert.Contains("0.00", rendered.ExtractText());
        Assert.DoesNotContain("Excluded", rendered.ExtractText());

        using var rdl = new MemoryStream();
        var loss = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow));
        Assert.Contains(loss.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_TEXT_CONDITIONS");
        Assert.Equal(0, rdl.Length);

        static IEnumerable<string> Values(ReportPage page) => page.Items.OfType<PlacedReportText>().Select(item => item.Value);
    }

    [Fact]
    public void NativeVisibilitySummaryRequiresTheDeclaredReportSummarySlot() {
        using var source = DiscountVisibilityReport(summarySlot: 1);
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains("Unqualified print visibility summary", failure.Message);
        Assert.Equal(ReportOutputs.TabularXlsx, definition.Compile(ReportOutputs.TabularXlsx).Outputs);
    }

    private static MemoryStream DiscountVisibilityReport(int summarySlot = 0) {
        byte[] formulas = [
            .. BooleanFormula("IsDelivery", "{?ObjectId@}=15", Reference("?ObjectId@", 5, 1)),
            .. PrintCondition("Object_Visibility", 22, "Sum({@Price}) = 0 Or {@IsDelivery}",
                [Reference("Sum of @Price", 2, summarySlot), Reference("@IsDelivery", 1, 7)], 1, 3),
            .. PrintCondition("Object_Visibility", 22, "CurrentFieldValue = 0 Or {@IsDelivery}", [Reference("@IsDelivery", 1, 7)]),
            .. TextFormula("DiscountCaption", "'Discount'", "Discount".Length)
        ];
        byte[] summary = Record(0x007f,
            Record(0x007e, Record(0x0071, [0, 0, 0, 1, 0, 6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
                new byte[4], Reference("@Price", 1, 2), Reference(string.Empty, 0, 0xffff), new byte[4]), Word(1), Word(0));
        byte[] flags = new byte[19];
        flags[2] = flags[10] = 1;
        byte[] selection = Formula("Record Selection", 1, "{Items.Filter} = \"Use\"",
            dependency: Reference("Items.Filter", 0, 2), flags: flags);
        byte[] contents = [.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number,
                extraFields: Field("Filter", CrystalSavedFieldType.String), extraFormulas: formulas, recordSelection: selection,
                additionalParameter: LanguageParameter("ObjectId@", 1, command: true)),
            .. summary,
            .. RecordScopedPageLayout(includeReportFooter: false, pageHeight: 1800,
                pageHeaderObject: DiscountVisibilityField("@DiscountCaption", 10, 8, numeric: false, left: 0),
                detailExtras: [DiscountVisibilityField("@Price", 2, 9, numeric: true, left: 5200)])];
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(contents)), new OfficeCompoundStream("PromptManager", new byte[16])
        ]));
    }

    private static byte[] DiscountVisibilityField(string name, int ordinal, int condition, bool numeric, int left, int width = 1500) => [
        .. Record(0x009f, NativeTextGeometry(width, 400), Reference(name, 1, ordinal), new byte[6], Word(ordinal), [1]),
        .. NativeTextProperties(visible: false, Reference("@Object_Visibility", 1, condition), left, top: 0), .. NativeTextFont(),
        .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0)), Reference(string.Empty, 0, 0xffff)),
        .. Record(0x00f9), .. (numeric
            ? Record(0x00f9, Record(0x00f8, Word(0), [1], Word(0), Word(1), Word(2), [9, 0], Word(0), [0],
                Name(","), Name("."), Name(string.Empty), new byte[6], Name("<Default Format>")), UnsetTextReferences(14))
            : Record(0x00f9)),
        .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5),
        .. Record(0x00fb, Record(0x00fa, [1], new byte[16], Dword(65536), Dword(0), [0]), UnsetTextReferences(7)),
        .. Record(0x00eb), .. Record(0x00a0)
    ];
}
