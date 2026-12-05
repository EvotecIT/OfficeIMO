using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void NativeImpactTitleKeepsItsEditableFontAndRequiresAnExplicitPdfApproximation() {
        const string caption = "Quarterly shipments";
        var definition = ReadImpactTitle(caption, reportHeader: true);
        _ = definition.Compile(ReportOutputs.TabularXlsx | ReportOutputs.FlowHtml);
        var strict = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_FONT_SUBSTITUTION", strict.Code);
        var plan = definition.Compile(ReportOutputs.Pdf, OfficeConversionLossPolicy.Allow);
        var issue = Assert.Single(plan.Diagnostics);
        Assert.Equal("CRYSTAL_PRINT_FONT_SUBSTITUTION", issue.Code);
        Assert.Equal(OfficeConversionLossKind.Approximation, issue.LossKind);

        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)1, "Shipment 1");
        var options = new ReportRunOptions { Data = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = plan.Prepare(options).Run();
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == issue.Code);
        var title = Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportText>(), item => item.Value == caption);
        Assert.Equal(("Impact", 18d, true, true, 0x004080),
            (title.Appearance.FontFamily, title.FontSize, title.Bold, title.Appearance.Italic, title.Appearance.TextRgb!.Value));
        using var rendered = new MemoryStream();
        result.SaveAsPdf(rendered);
        using var pdf = PdfDocument.Load(rendered.ToArray());
        Assert.Contains(caption, pdf.ExtractText());

        using var rdl = new MemoryStream();
        RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        var xml = XDocument.Load(rdl);
        XNamespace ns = xml.Root!.Name.Namespace;
        var run = Assert.Single(xml.Descendants(ns + "TextRun"), item => item.Element(ns + "Value")?.Value == caption);
        var style = run.Element(ns + "Style")!;
        Assert.Equal("Impact", style.Element(ns + "FontFamily")?.Value);
        Assert.Equal("Bold", style.Element(ns + "FontWeight")?.Value);
        Assert.Equal("Italic", style.Element(ns + "FontStyle")?.Value);
        Assert.Equal("18pt", style.Element(ns + "FontSize")?.Value);
    }

    [Fact]
    public void NativeImpactLiteralInARepeatingDetailRemainsAnUnsupportedFontProfile() {
        var definition = ReadImpactTitle("Quarterly shipments", reportHeader: false);
        _ = definition.Compile(ReportOutputs.TabularXlsx);
        var issue = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf, OfficeConversionLossPolicy.Allow));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", issue.Code);
        Assert.Contains("font substitution", issue.Message);
    }

    [Fact]
    public void EmptyNativeImpactTitleDoesNotRequireFontSubstitution() {
        var definition = ReadImpactTitle(string.Empty, reportHeader: true);
        Assert.Empty(definition.Compile(ReportOutputs.Pdf).Diagnostics);
    }

    private static ReportDefinition ReadImpactTitle(string caption, bool reportHeader) {
        byte[] title = [
            .. Record(0x00a5, NativeTextGeometry(6200, 600), new byte[8], Word(1), Dword(0), Word(0)),
            .. NativeTextProperties(true, Reference(string.Empty, 0, 0xffff), left: 80, top: 20),
            .. Record(0x00c0, new byte[12], [2], Word(0), Word(1), [0], Dword(65536)),
            .. Record(0x00c2, Name(caption), Dword(0)),
            .. Record(0x0101, Record(0x0100, Dword(unchecked((int)0xff804000))), UnsetTextReferences(6)),
            .. Record(0x0008, Name("Impact"), [0x20, 2, 1, 0, 18], Word(1), Word(0), Word(0), Word(700), Dword(360)),
            .. Record(0x0102), .. Record(0x00c3), .. Record(0x00c1), .. Record(0x00a6)
        ];
        byte[] contents = [.. DeclarativeDefinition(), .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false,
            detailHeight: reportHeader ? 500 : 700, detailObject: reportHeader ? null : title, pageHeight: 3000,
            reportHeaderBands: reportHeader ? [(700, title, false)] : null)];
        using var source = BlankSectionReport(contents);
        return CrystalReportImport.LoadReport(source, [], useSavedData: false, 360).Definition;
    }

    [Fact]
    public void RdlReportHeaderUsesTheStringParameterWithAndWithoutDetailRows() {
        using var source = LocalizedChildCaptionReport();
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)17, "Serial 17");
        var options = new ReportRunOptions { Data = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        options.Parameters.Set("ChildLocale", "DK");
        var plan = definition.Compile(ReportOutputs.Pdf);
        Assert.Equal(new[] { "Serienr.", "Serial 17" }, Values());
        options.Parameters.Set("ChildLocale", "dk");
        Assert.Equal(new[] { "Lower case", "Serial 17" }, Values());
        rows.Clear();
        options.Parameters.Set("ChildLocale", "EN");
        Assert.Equal(new[] { "Serial No." }, Values());

        using var output = new MemoryStream();
        RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        var xml = XDocument.Load(output);
        XNamespace ns = xml.Root!.Name.Namespace;
        var body = Assert.Single(xml.Descendants(ns + "Body").Elements(ns + "ReportItems"));
        string title = Assert.Single(Assert.Single(body.Elements(ns + "Textbox")).Descendants(ns + "Value")).Value;
        Assert.Contains("Parameters!ChildLocale.Value", title);
        Assert.DoesNotContain("Fields!", title);
        Assert.Single(body.Elements(ns + "Tablix"));

        IEnumerable<string> Values() => Assert.Single(plan.Prepare(options).Run().Pages).Items.OfType<PlacedReportText>()
            .Select(text => text.Value);
    }

    private static MemoryStream LocalizedChildCaptionReport() {
        byte[] heading = Calculated("Linked caption", "Switch({?ChildLocale} = 'DK', 'Serienr.', {?ChildLocale} = 'dk', 'Lower case', True, 'Serial No.')",
            CrystalSavedFieldType.String, false, false, [Reference("?ChildLocale", 5, 1)]);
        byte[] contents = [.. DeclarativeDefinition(additionalParameter: TextParameter("ChildLocale", 1, command: false, choices: []),
                extraFormulas: heading),
            .. RecordScopedPageLayout(headerName: "@Linked caption", headerIndex: 7, includeReportHeader: true,
                includePageHeader: false, includeReportFooter: false)];
        return BlankSectionReport(contents);
    }

    [Theory]
    [InlineData("en-US", "12/4/2026", 880)]
    [InlineData("fr-FR", "04/12/2026", 990)]
    public void CrystalReportHeaderPrintDateUsesTheRunShortDateFormat(string cultureName, string expected, int width) {
        var (definition, fields) = ReadReportHeaderItem(ShortPrintDateField(width: width));
        using var rows = HeaderRows(fields);
        var options = new ReportRunOptions { Culture = new CultureInfo(cultureName, useUserOverride: false), Data = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        options.Parameters.Set("FromDate", new DateTime(2026, 12, 4));
        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml);
        Assert.Equal("REPORT_PRINT_DATE_MISSING", Assert.Throws<ReportException>(() => plan.Prepare(options)).Code);
        options.PrintDate = new DateTimeOffset(2026, 12, 4, 17, 18, 19, TimeSpan.Zero);
        var result = plan.Prepare(options).Run();
        var date = Assert.Single(result.Pages.SelectMany(p => p.Items).OfType<PlacedReportText>(),
            item => item.ScalarValue is DateTime);
        Assert.Equal(new DateTime(2026, 12, 4, 17, 18, 19), date.ScalarValue);
        Assert.Equal(expected, date.Value);
        Assert.Contains(expected, FlowText(result));

        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var rendered = PdfDocument.Load(pdf.ToArray());
        Assert.Contains(expected, rendered.ExtractText());

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_FIXED_TEXT"
            && diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        var export = XDocument.Load(rdl);
        XNamespace ns = export.Root!.Name.Namespace;
        Assert.Contains(export.Descendants(ns + "Value"), value => value.Value == "=Parameters!PrintDate.Value");
    }

    [Fact]
    public void CrystalReportHeaderPrintDateRejectsUnqualifiedTimeDisplay() {
        var error = Assert.Throws<ReportException>(() => ReadReportHeaderItem(ShortPrintDateField(order: 2)));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains("Combined date and time", error.Message);
    }

    [Fact]
    public void CrystalReportHeaderLiteralVisibilityUsesTheParameterCondition() {
        var (definition, fields) = ReadReportHeaderItem(ConditionallyHiddenLiteral());
        using var rows = HeaderRows(fields);
        var options = new ReportRunOptions { Data = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml);
        options.Parameters.Set("FromDate", new DateTime(1753, 1, 1));
        var hidden = plan.Prepare(options);
        options.Parameters.Set("FromDate", new DateTime(2026, 12, 4));
        var shown = plan.Prepare(options);
        var hiddenResult = hidden.Run();
        var shownResult = shown.Run();
        Assert.DoesNotContain(FlowText(hiddenResult), text => text == ":");
        Assert.Contains(":", FlowText(shownResult));
        Assert.Equal(hiddenResult.PageCount, shownResult.PageCount);
        var hiddenPage = Assert.Single(hiddenResult.Pages).Items.OfType<PlacedReportText>().ToArray();
        var shownPage = Assert.Single(shownResult.Pages).Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal(hiddenPage.Select(text => text.Rectangle), shownPage.Where(text => text.Value != ":").Select(text => text.Rectangle));
        Assert.DoesNotContain(hiddenPage, text => text.Value == ":");
        Assert.Equal(new ReportRectangle(80, 11, 10, 12), Assert.Single(shownPage, text => text.Value == ":").Rectangle);
    }

    [Fact]
    public void CrystalCalculatedHeaderClipsThePdfAndPreservesTheFullReadingValue() {
        const string caption = "Printed...............................................EndOfLine";
        const string name = "CaptionForFixedWidth";
        var formula = TextFormula(name, "'" + caption + "'", caption.Length);
        byte[] heading = [
            .. Record(0x009f, NativeTextGeometry(1650, 250), Reference("@" + name, 1, 11), new byte[6], Word(11), [1]),
            .. NativeTextProperties(true, Reference(string.Empty, 0, 0xffff), left: 2400, top: 20), .. NativeTextFont(),
            .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0)), Reference(string.Empty, 0, 0xffff)),
            .. Record(0x00f9), .. Record(0x00f9), .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5),
            .. Record(0x00fb, Record(0x00fa, [1], new byte[16], Dword(65536), Dword(0), [0]), UnsetTextReferences(7)),
            .. Record(0x00eb), .. Record(0x00a0)
        ];
        var (definition, fields) = ReadReportHeaderItem(heading, formula);
        using var rows = HeaderRows(fields);
        var options = new ReportRunOptions { Data = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        options.Parameters.Set("FromDate", new DateTime(2026, 12, 4));
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml).Prepare(options).Run();
        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        pdf.Position = 0;
        using var document = PdfDocument.Load(pdf);
        string line = Assert.Single(document.ExtractText().Split(['\n', '\r'], StringSplitOptions.RemoveEmptyEntries),
            item => item.IndexOf("Printed", StringComparison.Ordinal) >= 0);
        string value = line.Substring(line.IndexOf("Printed", StringComparison.Ordinal));
        Assert.StartsWith("Printed...", value);
        Assert.StartsWith(value, caption);
        Assert.True(value.Length < caption.Length);
        Assert.Contains(caption, FlowText(result));
    }

    private static string[] FlowText(ReportResult result) {
        using var html = new MemoryStream();
        result.SaveAsFlowHtml(html);
        html.Position = 0;
        return XDocument.Load(html).Root!.Element("body")!.Descendants().Where(element => !element.HasElements)
            .Select(element => element.Value).ToArray();
    }

    private static DataTable HeaderRows(IReadOnlyList<CrystalDatabaseField> fields) {
        var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        rows.Rows.Add(1, "First row");
        return rows;
    }

    private static (ReportDefinition Definition, IReadOnlyList<CrystalDatabaseField> Fields) ReadReportHeaderItem(byte[] item,
        byte[]? extraFormula = null) {
        byte[] formulas = [
            .. PrintCondition("Object_Visibility", 22, "{?FromDate} = Date(1753,01,01)", [Reference("?FromDate", 5, 1)]),
            .. Calculated("Unused", "'End of this report!'", CrystalSavedFieldType.String, false, false, []),
            .. Calculated("Page", "'Account transaction'", CrystalSavedFieldType.String, false, false, []),
            .. Calculated("Last label", "'End of this report!'", CrystalSavedFieldType.String, false, false, []),
            .. extraFormula ?? []
        ];
        byte[] layout = RecordScopedPageLayout(includeReportHeader: true, reportHeaderExtra: item, conditionalPageHeader: false);
        byte[] source = [.. DeclarativeDefinition(extraFormulas: formulas, additionalParameter: DateParameter("FromDate", 1),
            codeType: CrystalSavedFieldType.Int32), .. layout];
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var program = CrystalReportProgram.Read(source, fields, 16, limits, default);
        return (CrystalLayoutReader.Read(layout, fields, program, null!, 200, limits, default), fields);
    }

    private static byte[] ShortPrintDateField(byte order = 0, int width = 1200) {
        var unset = Reference(string.Empty, 0, 0xffff);
        return [
            .. Record(0x009f, NativeTextGeometry(width, 240), Reference("Print Date", 3, 0), new byte[6], Word(0), [3]),
            .. NativeTextProperties(visible: true, unset, left: 1400, top: 20),
            .. NativeTextFont(),
            .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0)), unset),
            .. Record(0x00f9), .. Record(0x00f9), .. Record(0x00ef),
            .. Record(0x00f3, Record(0x00f2, [1, 1, 1, 1, 2, 1, 2, 1, 0, 0, 0, 1, 0, 0, 0, 0, 2, 45, 0,
                0, 0, 0, 2, 45, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0]), UnsetTextReferences(15)),
            .. Record(0x00f7), .. Record(0x00f5, Record(0x00f4, [order, 0, 0, 0, 3, 32, 32, 0]), UnsetTextReferences(2)),
            .. Record(0x00fb), .. Record(0x00eb), .. Record(0x00a0)
        ];
    }

    private static byte[] ConditionallyHiddenLiteral() => [
        .. Record(0x00a5, NativeTextGeometry(200, 240), new byte[8], Word(1), Dword(0), Word(0)),
        .. NativeTextProperties(visible: false, Reference("@Object_Visibility", 1, 7), left: 1400, top: 20),
        .. Record(0x00c0, new byte[12], [2], Word(0), Word(1), [0], Dword(65536)),
        .. Record(0x00c2, Name(":"), Dword(0)), .. NativeTextFont(), .. Record(0x00c3),
        .. Record(0x00c1), .. Record(0x00a6)
    ];

    private static byte[] NativeTextGeometry(int width, int height) =>
        Record(0x009e, Dword(width), Dword(height), new byte[8], Name(string.Empty), Dword(-1),
            Record(0x0151), Record(0x0165), Name(string.Empty));

    private static byte[] NativeTextProperties(bool visible, byte[] condition, int left, int top,
        bool frame = false, bool grows = false, byte[]? growthExtension = null) => [
        .. Record(0x00be, Word(left), Word(top)),
        .. Record(0x00fd, Record(0x00fc, Word(visible ? 1 : 0), [0, 6], Word(1), Word(0), Word(grows ? 1 : 0), Name(string.Empty),
            Name(string.Empty), Word(0), Name(string.Empty),
            grows ? [0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0, .. growthExtension ?? []] : []),
            condition, UnsetTextReferences(13)),
        .. Record(0x00ed, Record(0x00ec, frame ? [1, 1, 1, 1, .. new byte[10]] : new byte[14], Dword(-1),
            [0, 0, 0, 20, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0]), UnsetTextReferences(11))
    ];

    private static byte[] NativeTextFont() => [
        .. Record(0x0101, Record(0x0100, Dword(0)), UnsetTextReferences(6)),
        .. Record(0x0008, Name("Arial"), new byte[11], Word(400), Dword(200)),
        .. Record(0x0102)
    ];

    private static byte[] UnsetTextReferences(int count) =>
        Enumerable.Range(0, count).SelectMany(_ => Reference(string.Empty, 0, 0xffff)).ToArray();
}
