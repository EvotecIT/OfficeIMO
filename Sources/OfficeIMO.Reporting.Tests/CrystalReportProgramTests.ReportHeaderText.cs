using System.Data;
using System.Globalization;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(4800, "Regional distribution report for the freight team", true, 320, true)]
    [InlineData(8000, "Regional distribution report for the freight team", true, 320, false)]
    [InlineData(410, "AV", false, 320, false)]
    [InlineData(200, "r:", false, 320, true)]
    [InlineData(4000, "/Consolidated freight movement summary/", true, 320, true)]
    [InlineData(111, "/", true, 322, false)]
    public void NativeFixedRightHeadingKeepsItsTextAndRightEdgeInPdf(int width, string caption, bool bold, int fontTwips, bool needsCompression) {
        double fontSize = fontTwips / 20d;
        var definition = ReadFixedRightHeading(width, caption, bold, fontTwips);
        Assert.Empty(definition.Compile(ReportOutputs.FlowHtml | ReportOutputs.TabularXlsx).Diagnostics);
        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.Png | ReportOutputs.FixedHtml);
        Assert.Empty(plan.Diagnostics);
        var result = RunFixedRightHeading(plan);
        var prepared = Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportText>(), text => text.Value == caption);
        Assert.Equal(fontSize, prepared.FontSize);
        Assert.Equal(ReportTextAlignment.Right, prepared.Alignment);
        const string widthDiagnostic = "REPORT_PDF_FIXED_TITLE_WIDTH";
        if (needsCompression) {
            using var rejected = new MemoryStream();
            rejected.WriteByte(42);
            Assert.Equal(widthDiagnostic, Assert.Throws<ReportException>(() => result.SaveAsPdf(rejected)).Code);
            Assert.Equal(widthDiagnostic, Assert.Throws<ReportException>(() => result.SavePageAsPng(1, rejected)).Code);
            Assert.Equal(new byte[] { 42 }, rejected.ToArray());
        }
        using var stream = new MemoryStream();
        var conversion = result.SaveAsPdf(stream, OfficeConversionLossPolicy.Allow, default);
        if (needsCompression) {
            var issue = Assert.Single(conversion.Diagnostics);
            Assert.Equal(widthDiagnostic, issue.Code);
            Assert.Equal(OfficeConversionLossKind.Approximation, issue.LossKind);
        } else {
            Assert.Empty(conversion.Diagnostics);
            using var strict = new MemoryStream();
            result.SaveAsPdf(strict);
            Assert.True(strict.Length > 0);
        }
        using var rendered = PdfDocument.Load(stream.ToArray());
        Assert.Contains(caption, rendered.ExtractText());
        var spans = rendered.Pages[0].GetTextSpans().Where(item => Math.Abs(item.FontSize - fontSize) < .001).ToArray();
        Assert.Equal(caption, string.Concat(spans.Select(span => span.Text)));
        Assert.Single(spans.Select(span => span.Y).Distinct());
        Assert.InRange(spans.Min(span => span.X), prepared.Rectangle.Left - .1, prepared.Rectangle.Left + prepared.Rectangle.Width);
        double right = prepared.Rectangle.Left + prepared.Rectangle.Width;
        Assert.InRange(spans.Max(span => span.X + span.Advance), right - 1, right + .01);
        if (caption[0] == '/') {
            Assert.True(spans[0].TryGetGlyphs(out var first));
            Assert.True(spans[spans.Length - 1].TryGetGlyphs(out var last));
            // Helvetica Bold slash extends 33 font units beyond both ends of its 278-unit advance.
            Assert.Equal("/", first[0].Text);
            Assert.Equal("/", last[last.Count - 1].Text);
            Assert.True(first[0].X - first[0].PaintedAdvance * 33 / 278 >= prepared.Rectangle.Left - .001);
            var edge = last[last.Count - 1];
            Assert.True(edge.X + edge.PaintedAdvance * 311 / 278 <= right + .001);
        }

        using var html = new MemoryStream();
        result.SaveAsFixedHtml(html);
        string markup = Encoding.UTF8.GetString(html.ToArray());
        Assert.Contains(">" + caption + "<", markup, StringComparison.Ordinal);
        // Long captions exceed their box by whole glyph advances, so HTML compresses them like PDF does.
        if (caption.Length > 2) Assert.Equal(needsCompression, markup.Contains("transform:scaleX(", StringComparison.Ordinal));

        using var rdl = new MemoryStream();
        RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        var xml = XDocument.Load(rdl);
        Assert.Contains(xml.Descendants(xml.Root!.Name.Namespace + "Value"), value => value.Value.Contains(caption, StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("€/", "REPORT_PDF_FIXED_TITLE_METRICS")]
    [InlineData("Ł/", "REPORT_PDF_FIXED_TITLE_ENCODING")]
    public void NativeFixedRightHeadingWithoutVerifiedInkOrEncodingKeepsTheDestination(string caption, string expected) {
        var result = RunFixedRightHeading(ReadFixedRightHeading(267, caption, true, 320).Compile(ReportOutputs.Pdf));
        using var output = new MemoryStream();
        output.WriteByte(42);
        Assert.Equal(expected, Assert.Throws<ReportException>(() => result.SaveAsPdf(output)).Code);
        Assert.Equal(expected, Assert.Throws<ReportException>(() => result.SaveAsPdf(output, OfficeConversionLossPolicy.Allow, default)).Code);
        Assert.Equal(new byte[] { 42 }, output.ToArray());
    }

    [Fact]
    public void FixedHtmlLeavesATitleWithoutStandardMetricsToTheBrowser() {
        var result = RunFixedRightHeading(ReadFixedRightHeading(267, "報告", true, 320).Compile(ReportOutputs.FixedHtml));
        using var html = new MemoryStream();
        result.SaveAsFixedHtml(html);
        string markup = Encoding.UTF8.GetString(html.ToArray());
        Assert.Contains("報告", markup);
        Assert.DoesNotContain("transform:scaleX(", markup);
    }

    private static ReportDefinition ReadFixedRightHeading(int width, string caption, bool bold, int fontTwips) {
        var unset = Reference(string.Empty, 0, 0xffff);
        byte[] title = [
            .. Record(0x009f, NativeTextGeometry(width, 400), Reference("@Fixed caption", 1, 7), new byte[6], Word(7), [1]),
            .. NativeTextProperties(true, unset, left: 80, top: 20, alignment: 3),
            .. Record(0x0101, Record(0x0100, Dword(0)), UnsetTextReferences(6)),
            .. Record(0x0008, Name("Arial"), new byte[11], Word(bold ? 700 : 400), Dword(fontTwips)), .. Record(0x0102),
            .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0)), unset),
            .. Record(0x00f9), .. Record(0x00f9), .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5),
            .. Record(0x00fb, Record(0x00fa, [1], new byte[16], Dword(65536), Dword(0), [0]), UnsetTextReferences(7)),
            .. Record(0x00eb), .. Record(0x00a0)
        ];
        byte[] formula = Calculated("Fixed caption", $"'{caption}'", CrystalSavedFieldType.String, false, false, [],
            textBytes: 2 * (caption.Length + 1));
        byte[] contents = [.. Record(0x0064, Word(14), new byte[3]), .. DeclarativeDefinition(extraFormulas: formula),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false, pageHeight: 3000,
                reportHeaderBands: [(700, title, false)])];
        using var native = BlankSectionReport(contents);
        return CrystalReportImport.LoadReport(native, [], useSavedData: false, 360).Definition;
    }

    private static ReportResult RunFixedRightHeading(ReportPlan plan) {
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)1, "Shipment 1");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        return plan.Prepare(options).Run();
    }

    [Theory]
    [InlineData("Quarterly shipments", false)]
    [InlineData("Quarterly shipments — Rail × Road", true)]
    public void NativeImpactTitleKeepsItsEditableFontAndRequiresAnExplicitPdfApproximation(string caption, bool versionFourteen) {
        var definition = ReadImpactTitle(caption, reportHeader: true, versionFourteen);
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
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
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

    private static ReportDefinition ReadImpactTitle(string caption, bool reportHeader, bool versionFourteen = false) {
        byte[] captionBytes = Encoding.UTF8.GetBytes(caption);
        byte[] title = [
            .. Record(0x00a5, NativeTextGeometry(6200, 600), new byte[8], Word(1), Dword(0), Word(0)),
            .. NativeTextProperties(true, Reference(string.Empty, 0, 0xffff), left: 80, top: 20),
            .. Record(0x00c0, new byte[12], [2], Word(0), Word(1), [0], Dword(65536)),
            .. Record(0x00c2, Dword(captionBytes.Length + 1), captionBytes, [0], Dword(0)),
            .. Record(0x0101, Record(0x0100, Dword(unchecked((int)0xff804000))), UnsetTextReferences(6)),
            .. Record(0x0008, Name("Impact"), [0x20, 2, 1, 0, 18], Word(1), Word(0), Word(0), Word(700), Dword(360)),
            .. Record(0x0102), .. Record(0x00c3), .. Record(0x00c1), .. Record(0x00a6)
        ];
        byte[] contents = [.. (versionFourteen ? Record(0x0064, Word(14), new byte[3]) : []),
            .. DeclarativeDefinition(), .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false,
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
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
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
        var options = new ReportRunOptions { Culture = new CultureInfo(cultureName, useUserOverride: false), Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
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
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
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
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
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
        bool frame = false, bool grows = false, byte[]? growthExtension = null, byte alignment = 0, byte secondaryAlignment = 6, bool shadow = false) => [
        .. Record(0x00be, Word(left), Word(top)),
        .. Record(0x00fd, Record(0x00fc, Word(visible ? 1 : 0), [alignment, secondaryAlignment], Word(1), Word(0), Word(grows ? 1 : 0), Name(string.Empty),
            Name(string.Empty), Word(0), Name(string.Empty),
            grows ? [0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0, .. growthExtension ?? []] : []),
            condition, UnsetTextReferences(13)),
        .. Record(0x00ed, Record(0x00ec, frame ? [1, 1, 1, 1, .. new byte[4], .. Word(shadow ? 1 : 0), .. new byte[4]] : new byte[14], Dword(-1),
            [0, 0, 0, 20, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0]), UnsetTextReferences(11))
    ];

    private static byte[] NativeTextFont(int? colorSlot = null) => [
        .. Record(0x0101, Record(0x0100, Dword(0)), colorSlot is int slot
            ? [.. Reference("@Font_Color", 1, slot), .. UnsetTextReferences(5)] : UnsetTextReferences(6)),
        .. Record(0x0008, Name("Arial"), new byte[11], Word(400), Dword(200)),
        .. Record(0x0102)
    ];

    private static byte[] UnsetTextReferences(int count) =>
        Enumerable.Range(0, count).SelectMany(_ => Reference(string.Empty, 0, 0xffff)).ToArray();
}
