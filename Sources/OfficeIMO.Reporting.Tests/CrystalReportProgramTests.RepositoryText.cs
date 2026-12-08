using System.Data;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using OfficeIMO.Reporting.Word;
using OfficeIMO.Rtf;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    private const string SnapshotText = "Café location ©";
    private const string SnapshotHint = "Details \"&\" hours";
    private const string SiteUrl = "https://example.test/location%20card?site=1&area=2";
    private const string EmailUrl = "mailto:records@example.test";

    [Theory]
    [InlineData(SiteUrl, false)]
    [InlineData(EmailUrl, true)]
    public void NativeRepositorySnapshotPreservesItsStoredTextAndIndependentLink(string link, bool email) {
        using var native = NativeRepositorySnapshot(link, email);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)1, "First shipment");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml | ReportOutputs.FixedHtml |
            ReportOutputs.LayoutXlsx | ReportOutputs.Docx | ReportOutputs.Rtf).Prepare(options).Run();

        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var reopened = PdfDocument.Load(pdf.ToArray());
        var pdfPage = Assert.Single(reopened.Pages);
        Assert.Contains(SnapshotText, pdfPage.ExtractText());
        var annotation = Assert.Single(pdfPage.GetLinkAnnotations());
        Assert.Equal(link, annotation.Uri);
        Assert.Equal(SnapshotHint, annotation.Contents);

        using var flow = new MemoryStream();
        result.SaveAsFlowHtml(flow);
        flow.Position = 0;
        var anchor = Assert.Single(XDocument.Load(flow).Descendants("a"));
        Assert.Equal(SnapshotText, anchor.Value);
        Assert.Equal(link, anchor.Attribute("href")?.Value);
        Assert.Equal(SnapshotHint, anchor.Parent?.Attribute("title")?.Value);

        using var fixedView = new MemoryStream();
        result.SaveAsFixedHtml(fixedView);
        fixedView.Position = 0;
        var fixedAnchor = Assert.Single(XDocument.Load(fixedView).Descendants("a"));
        Assert.Equal(link, fixedAnchor.Attribute("href")?.Value);
        Assert.Equal(SnapshotText, fixedAnchor.Value);
        Assert.Equal(SnapshotHint, fixedAnchor.Parent?.Attribute("title")?.Value);

        using var workbook = new MemoryStream();
        result.SaveAsLayoutXlsx(workbook, OfficeConversionLossPolicy.Allow, CancellationToken.None);
        AssertExternalPackageLink(workbook, "xl/worksheets/_rels/sheet1.xml.rels", link);

        using var docx = new MemoryStream();
        result.SaveAsDocx(docx, OfficeConversionLossPolicy.Allow);
        AssertExternalPackageLink(docx, "word/_rels/document.xml.rels", link);

        using var rtf = new MemoryStream();
        result.SaveAsRtf(rtf, OfficeConversionLossPolicy.Allow);
        rtf.Position = 0;
        var linkField = Assert.Single(RtfDocument.Load(rtf).Document.Blocks.OfType<RtfParagraph>()
            .SelectMany(paragraph => paragraph.Inlines).OfType<RtfField>(), field => field.Hyperlink is not null);
        Assert.Equal(link, linkField.Hyperlink?.OriginalString);
        Assert.Equal(SnapshotHint, linkField.HyperlinkField?.ScreenTip);
        Assert.Equal(SnapshotText, string.Concat(linkField.Result.Runs.Select(run => run.Text)));

        var pngLoss = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Png));
        Assert.Equal("REPORT_PNG_HYPERLINK", pngLoss.Code);
        // The PNG-only loss accepted for a combined plan does not apply to its PDF.
        var combined = definition.Compile(ReportOutputs.Pdf | ReportOutputs.Png, OfficeConversionLossPolicy.Allow).Prepare(options).Run();
        using var combinedPdf = new MemoryStream();
        Assert.DoesNotContain(combined.SaveAsPdf(combinedPdf).Diagnostics, issue => issue.Code == "REPORT_PNG_HYPERLINK");

        using var editable = new MemoryStream();
        var strict = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, editable));
        Assert.Contains(strict.Report.Diagnostics, issue => issue.Code == "RDL_EXPORT_CRYSTAL_REPOSITORY_TEXT");
        Assert.Equal(0, editable.Length);
        RdlReport.Save(definition, editable, OfficeConversionLossPolicy.Allow);
        var xml = XDocument.Load(editable);
        var ns = xml.Root!.Name.Namespace;
        var footer = Assert.Single(xml.Descendants(ns + "PageFooter"));
        Assert.Equal("=\"" + link + "\"", Assert.Single(footer.Descendants(ns + "Hyperlink")).Value);
        Assert.Equal(SnapshotText, Assert.Single(footer.Descendants(ns + "Value")).Value);
    }

    private static void AssertExternalPackageLink(Stream destination, string relationshipEntry, string target) {
        destination.Position = 0;
        using var package = new ZipArchive(destination, ZipArchiveMode.Read, leaveOpen: true);
        using var relationships = package.GetEntry(relationshipEntry)!.Open();
        var xml = XDocument.Load(relationships);
        var link = Assert.Single(xml.Root!.Elements(), item =>
            ((string?)item.Attribute("Type"))?.EndsWith("/hyperlink", StringComparison.Ordinal) == true);
        Assert.Equal(target, link.Attribute("Target")?.Value);
        Assert.Equal("External", link.Attribute("TargetMode")?.Value);
    }

    [Theory]
    [InlineData("javascript:alert(1)", false, "Static repository text hyperlink")]
    [InlineData("file:///C:/test.txt", false, "Static repository text hyperlink")]
    [InlineData("mailto:records@example.test?body=testing", true, "Static repository text hyperlink")]
    [InlineData("https://example.test/invalid\"target", false, "Static repository text hyperlink")]
    [InlineData("", false, "Repository text hyperlink options without a target")]
    [InlineData(SiteUrl, true, "Static repository text hyperlink options")]
    public void NativeRepositorySnapshotRequiresAQualifiedStaticLink(string link, bool email, string diagnostic) {
        using var native = NativeRepositorySnapshot(link, email);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains(diagnostic, failure.Message);
        Assert.Equal(ReportOutputs.TabularXlsx, definition.Compile(ReportOutputs.TabularXlsx).Outputs);
    }

    [Fact]
    public void NativeRepositorySnapshotRejectsAWhitespaceOnlyLiteral() {
        using var native = NativeRepositorySnapshot(SiteUrl, false, literal: " ");
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains("Repository text snapshot literal", failure.Message);
    }

    [Fact]
    public void NativeRepositorySnapshotUsesItsLabelWhenTheScreenTipIsBlank() {
        using var native = NativeRepositorySnapshot(SiteUrl, false, hint: " ");
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)1, "First shipment");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        using var pdf = new MemoryStream();
        definition.Compile(ReportOutputs.Pdf).Prepare(options).Run().SaveAsPdf(pdf);
        using var reopened = PdfDocument.Load(pdf.ToArray());
        var link = Assert.Single(Assert.Single(reopened.Pages).GetLinkAnnotations());
        Assert.Equal(SnapshotText, link.Contents);
    }

    [Fact]
    public void NativeRepositorySnapshotTextBudgetLimitsOnlyThePrintableOutputs() {
        using var native = NativeRepositorySnapshot(SiteUrl, false, hint: new string('A', 4500));
        var limits = new OfficeLegacyImportLimits { MaxTextCharacters = 4000 };
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200, limits);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_LIMIT", failure.Code);
        Assert.Equal(ReportOutputs.TabularXlsx, definition.Compile(ReportOutputs.TabularXlsx).Outputs);
    }

    private static MemoryStream NativeRepositorySnapshot(string target, bool email, string literal = SnapshotText, string hint = SnapshotHint) {
        string reference = "osca:iiop://fixtures.example.test;SCHEMA=\"mor://Crystal Repository/{63b4645b-c36d-4cce-b978-d9664d61f150};VERSION=1\"";
        byte[] geometry = Record(0x009e, Dword(4000), Dword(240), new byte[8], Name("Warehouse label"), Dword(-1),
            Record(0x0151), Record(0x0165), Name(reference),
            Dword(1), Dword(0), Dword(1), [0], Dword(-1), Dword(-1));
        byte[] utf8 = Encoding.UTF8.GetBytes(literal);
        byte[] footer = [
            .. Record(0x00a5, geometry, new byte[8], Word(1), Dword(0), Word(0)),
            .. Record(0x00be, Word(0), Word(0)),
            .. Record(0x00fd, Record(0x00fc, Word(1), [1, 6], Word(1), Word(0), Word(0), Name(string.Empty),
                Name(target), Word(0), Name(string.Empty), Dword(1), Name(hint), [email ? (byte)1 : (byte)0], new byte[6]),
                UnsetTextReferences(14)),
            .. Record(0x00ed, Record(0x00ec, new byte[14], Dword(-1), [0, 0, 0, 20, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
                UnsetTextReferences(11)),
            .. Record(0x00c0, new byte[12], [1], Word(0), Word(1), [0], Dword(65536)),
            .. Record(0x00c2, Dword(utf8.Length + 1), utf8, [0], Dword(0)), .. NativeTextFont(),
            .. Record(0x00c3), .. Record(0x00c1), .. Record(0x00a6)
        ];
        return BlankSectionReport([.. Record(0x0064, Word(11), new byte[5], Name("Shipments")),
            .. DeclarativeDefinition(includeSavedDataSelection: false),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false, pageFooterObject: footer)]);
    }
}
