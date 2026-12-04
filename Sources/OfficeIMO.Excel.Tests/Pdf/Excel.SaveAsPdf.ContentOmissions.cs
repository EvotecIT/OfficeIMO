using System.IO.Compression;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    private static readonly byte[] OmissionProbePng = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");

    [Fact]
    public void SaveAsPdf_ReportsCellsWithNotesAndThreadedCommentsAsOmittedOnce() {
        using var document = CreateOmissionProbeWorkbook(sheet => {
            sheet.SetComment(1, 1, "Legacy note");
            sheet.AddThreadedComment("B1", "Thread");
            sheet.AddThreadedComment("B1", "Second thread on the same cell");
        });

        OfficeConversionReport report = ConvertOmissionProbe(document);

        OfficeDiagnostic diagnostic = Assert.Single(report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.CommentsOmitted);
        Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
        Assert.StartsWith("2 ", diagnostic.Message, StringComparison.Ordinal);
        Assert.True(report.HasLoss);
    }

    [Fact]
    public void SaveAsPdf_ReportsSparklinesAsOmitted() {
        using var document = CreateOmissionProbeWorkbook(sheet => sheet.AddSparklines("A1:C1", "D1"));

        OfficeConversionReport report = ConvertOmissionProbe(document);

        OfficeDiagnostic diagnostic = Assert.Single(report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.SparklinesOmitted);
        Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
        Assert.StartsWith("1 ", diagnostic.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ReportsOnlyOmissionsInsideThePrintArea() {
        using var document = CreateOmissionProbeWorkbook(sheet => {
            sheet.AddSparklines("A1:C1", "D1");
            sheet.AddSparklines("A1:C1", "F5");
            sheet.PageSetup.PrintArea = "A1:D2";
        });

        OfficeConversionReport report = ConvertOmissionProbe(document);

        // The sparkline at F5 is outside the print area, so it was never part of the export.
        Assert.StartsWith("1 ", Assert.Single(report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.SparklinesOmitted).Message, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ReportsInCellPicturesAsOmitted() {
        using var document = CreateOmissionProbeWorkbook(sheet => sheet.SetInCellImage(2, 2, OmissionProbePng, altText: "Badge"));

        byte[] pdf = document.ToPdf(null, out OfficeConversionReport report).ToBytes();

        using (PdfPigDocument read = PdfPigDocument.Open(new MemoryStream(pdf))) {
            Assert.Empty(read.GetPage(1).GetImages());
        }
        OfficeDiagnostic diagnostic = Assert.Single(report.Diagnostics, item => item.Code == "worksheet-image");
        Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
    }

    [Fact]
    public void SaveAsPdf_ReportsEmbeddedObjectsAndFormControlsAsOmitted() {
        byte[] package;
        using (var source = CreateOmissionProbeWorkbook(_ => { })) {
            using var stream = new MemoryStream();
            source.Save(stream);
            package = stream.ToArray();
        }
        package = RewriteOmissionProbeWorksheet(package, xml => xml.Replace("</worksheet>",
            "<oleObjects><oleObject progId=\"Package\" shapeId=\"1025\"/><oleObject progId=\"Package\" shapeId=\"1026\"/></oleObjects>" +
            "<controls><control shapeId=\"1027\" r:id=\"rIdControl1\" name=\"Button 1\" " +
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"/></controls></worksheet>"));

        using var document = ExcelDocument.Load(new MemoryStream(package));
        OfficeConversionReport report = ConvertOmissionProbe(document);

        OfficeDiagnostic objects = Assert.Single(report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.EmbeddedObjectsOmitted);
        Assert.Equal(OfficeConversionLossKind.Omission, objects.LossKind);
        Assert.StartsWith("2 ", objects.Message, StringComparison.Ordinal);
        OfficeDiagnostic controls = Assert.Single(report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.FormControlsOmitted);
        Assert.Equal(OfficeConversionLossKind.Omission, controls.LossKind);
        Assert.StartsWith("1 ", controls.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_CountsObjectsWrittenInBothAlternateContentBranchesOnce() {
        byte[] package;
        using (var source = CreateOmissionProbeWorkbook(_ => { })) {
            using var stream = new MemoryStream();
            source.Save(stream);
            package = stream.ToArray();
        }
        const string mc = "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" " +
            "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"";
        // Excel writes each object and control in a Choice and again in its Fallback.
        package = RewriteOmissionProbeWorksheet(package, xml => xml.Replace("</worksheet>",
            "<oleObjects><mc:AlternateContent " + mc + "><mc:Choice Requires=\"x14\"><oleObject progId=\"Package\" shapeId=\"1025\"><objectPr defaultSize=\"0\"/></oleObject></mc:Choice>" +
            "<mc:Fallback><oleObject progId=\"Package\" shapeId=\"1025\"/></mc:Fallback></mc:AlternateContent></oleObjects>" +
            "<controls><mc:AlternateContent " + mc + "><mc:Choice Requires=\"x14\"><control shapeId=\"1027\" name=\"Button 1\"><controlPr defaultSize=\"0\"/></control></mc:Choice>" +
            "<mc:Fallback><control shapeId=\"1027\" name=\"Button 1\"/></mc:Fallback></mc:AlternateContent></controls></worksheet>"));

        using var document = ExcelDocument.Load(new MemoryStream(package));
        OfficeConversionReport report = ConvertOmissionProbe(document);

        Assert.StartsWith("1 ", Assert.Single(report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.EmbeddedObjectsOmitted).Message, StringComparison.Ordinal);
        Assert.StartsWith("1 ", Assert.Single(report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.FormControlsOmitted).Message, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PlainWorksheetReportsNoContentOmissions() {
        using var document = CreateOmissionProbeWorkbook(_ => { });

        OfficeConversionReport report = ConvertOmissionProbe(document);

        Assert.DoesNotContain(report.Diagnostics, item => item.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void SaveAsPdf_ReportsUnexportedNativeChartsAsOmitted() {
        using var document = CreateOmissionProbeWorkbook(sheet => sheet.AddModernChart(
            new ExcelChartData(new[] { "East", "West" }, new[] { new ExcelChartSeries("Sales", new[] { 1d, 2d }) }),
            row: 3, column: 3, chartType: ExcelModernChartType.Funnel, title: "Funnel"));

        OfficeConversionReport report = ConvertOmissionProbe(document);

        OfficeDiagnostic diagnostic = Assert.Single(report.Diagnostics, item => item.Code == "worksheet-drawing-object");
        Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
    }

    private static ExcelDocument CreateOmissionProbeWorkbook(Action<ExcelSheet> build) {
        ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).SetValue(1);
        sheet.Cell(1, 2).SetValue(2);
        sheet.Cell(1, 3).SetValue(3);
        build(sheet);
        return document;
    }

    private static OfficeConversionReport ConvertOmissionProbe(ExcelDocument document) {
        document.ToPdf(null, out OfficeConversionReport report).ToBytes();
        return report;
    }

    private static byte[] RewriteOmissionProbeWorksheet(byte[] package, Func<string, string> rewrite) {
        using var stream = new MemoryStream();
        stream.Write(package, 0, package.Length);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.Entries.Single(item => item.FullName.StartsWith("xl/worksheets/sheet", StringComparison.Ordinal));
            string name = entry.FullName, text;
            using (var reader = new StreamReader(entry.Open())) text = reader.ReadToEnd();
            string rewritten = rewrite(text);
            Assert.NotEqual(text, rewritten);
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new System.Text.UTF8Encoding(false));
            writer.Write(rewritten);
        }
        return stream.ToArray();
    }
}
