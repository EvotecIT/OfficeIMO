using System.Data;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(2, true)]
    [InlineData(1, false)]
    public void CrystalFourteenOpaquePageHeaderFillUsesItsOwnSection(int endSection, bool accepted) {
        byte[] box = GroupSectionBox(1600, endSection, topOffset: 40);
        if (!accepted) {
            var failure = Assert.Throws<ReportException>(() => ReadPageHeaderObject(box, laterHeader: true, producerMajor: 14));
            Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
            Assert.Contains("In-band drawing section reference", failure.Message);
            return;
        }

        var (definition, fields) = ReadPageHeaderObject(box, laterHeader: true, producerMajor: 14);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        for (int i = 1; i <= 7; i++) rows.Rows.Add(i, $"Line {i}");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();

        Assert.True(result.PageCount > 1);
        for (int i = 0; i < result.PageCount; i++) {
            var items = result.Pages[i].Items;
            var fill = Assert.Single(items.OfType<PlacedReportFilledBox>());
            Assert.Same(fill, items[i == 0 ? 2 : 1]);
            Assert.Equal(new ReportRectangle(10, i == 0 ? 52 : 32, 80, 15), fill.Rectangle);
            Assert.Equal(0x5f3a1f, fill.FillRgb);
            Assert.Equal(0, fill.CornerRadius);
            Assert.Null(fill.Stroke);
        }
    }

    [Theory]
    [InlineData(2, true)]
    [InlineData(1, false)]
    public void CrystalBoxInALaterPageHeaderBindsToItsOwnAuthoredSection(int endSection, bool accepted) {
        byte[] box = PageHeaderBox(section: endSection, extendedFormat: true);
        if (!accepted) {
            var failure = Assert.Throws<ReportException>(() => ReadPageHeaderObject(box, laterHeader: true));
            Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
            Assert.Contains("In-band drawing section reference", failure.Message);
            return;
        }

        var (definition, fields) = ReadPageHeaderObject(box, laterHeader: true);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        for (int i = 1; i <= 7; i++) rows.Rows.Add(i, $"Line {i}");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();

        Assert.True(result.PageCount > 1);
        for (int i = 0; i < result.PageCount; i++) {
            var fill = Assert.Single(result.Pages[i].Items.OfType<PlacedReportFilledBox>());
            Assert.Equal(new ReportRectangle(14, i == 0 ? 52 : 32, 80, 12), fill.Rectangle);
            Assert.Equal(0x785634, fill.FillRgb);
        }
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, true)]
    [InlineData(false, false, 14, 180)]
    public void CrystalRoundedBoxRepeatsBehindPageHeaderText(bool extendedFormat, bool boxAuthoredLast,
        int? version = null, int radius = 100) {
        var (definition, fields) = ReadPageHeaderObject(PageHeaderBox(radius: radius, extendedFormat: extendedFormat),
            boxAuthoredLast: boxAuthoredLast, producerMajor: version);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        for (int i = 1; i <= 7; i++) rows.Rows.Add(i, $"Line {i}");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml | ReportOutputs.LayoutXlsx).Prepare(options).Run();
        Assert.True(result.PageCount > 1);
        for (int i = 0; i < result.PageCount; i++) {
            var items = result.Pages[i].Items;
            var box = Assert.Single(items.OfType<PlacedReportFilledBox>());
            Assert.Equal(new ReportRectangle(14, i == 0 ? 32 : 12, 80, 12), box.Rectangle);
            Assert.Equal(0x785634, box.FillRgb);
            Assert.Equal(version == 14 ? 6 : 5, box.CornerRadius);
            Assert.Equal("Account transaction", Assert.IsType<PlacedReportText>(items[i == 0 ? 2 : 1]).Value);
            Assert.Same(box, items[i == 0 ? 1 : 0]);
        }

        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        Assert.True(pdf.Length > 0);
        using var html = new MemoryStream();
        Assert.Contains(result.SaveAsFlowHtml(html).Diagnostics, item => item.Code == "REPORT_FLOW_DECORATION");
        using var workbook = new MemoryStream();
        var workbookFailure = Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(workbook));
        Assert.Contains("positioned box fill", workbookFailure.Message);
        Assert.Empty(workbook.ToArray());

        using var rdl = new MemoryStream();
        var strict = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, rdl));
        Assert.Contains(strict.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_BOX_ROUNDING");
        Assert.Empty(rdl.ToArray());
        var export = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        Assert.Contains(export.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_BOX_ROUNDING" &&
            item.LossKind == OfficeConversionLossKind.Approximation);
        var doc = XDocument.Load(rdl);
        var ns = doc.Root!.Name.Namespace;
        var fill = Assert.Single(doc.Descendants(ns + "Tablix").Descendants(ns + "Rectangle")
            .Select(box => box.Element(ns + "Style")?.Element(ns + "BackgroundColor")).OfType<XElement>());
        Assert.Equal("#785634", fill.Value, ignoreCase: true);
    }

    [Theory]
    [InlineData(2, 280, 100, 1600, 240, true, "section reference")]
    [InlineData(1, 281, 100, 1600, 240, true, "endpoints")]
    [InlineData(1, 280, 121, 1600, 240, true, "rounding")]
    [InlineData(1, 280, 100, 1600, 240, false, "section reference")]
    [InlineData(1, 440, 100, 1600, 400, true, "section height")]
    [InlineData(1, 280, 100, 8800, 240, true, "printable width")]
    public void CrystalPageHeaderBoxRejectsUnqualifiedSectionAndGeometry(int section, int bottom, int radius, int width, int height,
        bool includeReportHeader, string diagnostic) {
        var failure = Assert.Throws<ReportException>(() =>
            ReadPageHeaderObject(PageHeaderBox(section, bottom, radius, width, height), includeReportHeader));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains(diagnostic, failure.Message);
    }

    private static (ReportDefinition Definition, IReadOnlyList<CrystalDatabaseField> Fields) ReadPageHeaderObject(
        byte[] item, bool includeReportHeader = true, CrystalPrintResources? resources = null, bool laterHeader = false,
        bool boxAuthoredLast = false, int? producerMajor = null) {
        byte[] formulas = [
            .. Calculated("Unused", "'End of this report!'", CrystalSavedFieldType.String, false, false, []),
            .. Calculated("Other", "'End of this report!'", CrystalSavedFieldType.String, false, false, []),
            .. Calculated("Page", "'Account transaction'", CrystalSavedFieldType.String, false, false, []),
            .. Calculated("Last label", "'End of this report!'", CrystalSavedFieldType.String, false, false, [])
        ];
        byte[] layout = RecordScopedPageLayout(includeReportHeader: includeReportHeader, conditionalPageHeader: false,
            pageHeaderBackground: laterHeader ? null : item, secondHeaderBackground: laterHeader ? item : null,
            suppressBlank: (laterHeader, false), pageHeaderObjectsLast: boxAuthoredLast);
        byte[] version = producerMajor is int major ? Record(0x0064, Word(major), Word(0), [0, 0, 0]) : [];
        byte[] source = [.. version, .. DeclarativeDefinition(extraFormulas: formulas, codeType: CrystalSavedFieldType.Int32), .. layout];
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var program = CrystalReportProgram.Read(source, fields, 16, limits, default);
        return (CrystalLayoutReader.Read(layout, fields, program, resources!, 200, limits, default), fields);
    }

    private static byte[] PageHeaderBox(int section = 1, int bottom = 280, int radius = 100, int width = 1600, int height = 240,
        bool extendedFormat = false) {
        byte[] Unset(int count) => Enumerable.Range(0, count).SelectMany(_ => Reference(string.Empty, 0, 0xffff)).ToArray();
        byte[] formatTail = [0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0];
        return [
            .. Record(0x00ac, Record(0x00a9, Record(0x009e, Dword(width), Dword(height), new byte[8], Name("Heading fill"), Dword(-1),
                Record(0x0151), Record(0x0165), Name(string.Empty), new byte[10], [0, 1, 0], Enumerable.Repeat(byte.MaxValue, 8).ToArray()),
                Word(section), Word(width + 80), Word(bottom), Word(0)), Word(1)),
            .. Record(0x00be, Word(80), Word(40)),
            .. Record(0x00fd, Record(0x00fc, Word(1), [0, 6], Word(1), new byte[4], Name(string.Empty), Name(string.Empty),
                Word(0), Name(string.Empty), formatTail, extendedFormat ? new byte[2] : []), Unset(14)),
            .. Record(0x00ed, Record(0x00ec, new byte[14], Dword(0x345678), Dword(20), [1, 0, 0, 1], Word(radius), Word(radius),
                Dword(0)), Unset(11)),
            .. Record(0x00ad)
        ];
    }
}
