using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Html;
using OfficeIMO.Html;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Html;
using OfficeIMO.Rtf;
using OfficeIMO.Tests;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Html.Tests;

public sealed class HtmlEditableLayoutVisualEvidenceTests {
    [Fact]
    public void DestinationArtifactsReopenAndRenderNativeEditableGeometry() {
        const string html = "<style>" +
            ".positioned{position:absolute;left:32px;top:200px;width:240px;height:72px;background:#dbeafe;z-index:4}" +
            ".grid{display:grid;grid-template-columns:1fr 1fr;width:300px;height:80px;background:#fef3c7}" +
            "</style><p>Ordinary flow</p><div class='positioned'>Editable positioned</div>" +
            "<div class='grid'>Grid content</div>";
        HtmlConversionDocument source = HtmlConversionDocument.Parse(html);

        HtmlToWordResult wordResult = source.ConvertToWordWithEvidence();
        byte[] docx = SaveWord(wordResult.Value);
        using WordDocument word = WordDocument.Load(
            new MemoryStream(docx),
            new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
        WordTextBox positionedWordBox = Assert.Single(word.TextBoxes, box => box.Paragraphs.Any(paragraph =>
            paragraph.Text.Contains("Editable positioned", StringComparison.Ordinal)));
        HtmlRenderMargins margins = new HtmlRenderOptions().Margins;
        Assert.Equal(OfficeColor.Parse("DBEAFE"), positionedWordBox.FillColor);
        Assert.Equal((int)((32D + margins.Left) * 9525D), positionedWordBox.HorizontalPositionOffset?.ToEmus());
        Assert.Equal((int)((200D + margins.Top) * 9525D), positionedWordBox.VerticalPositionOffset?.ToEmus());
        Assert.Equal(240L * 9525L, positionedWordBox.Width.ToEmus());
        Assert.Equal(72L * 9525L, positionedWordBox.Height.ToEmus());
        byte[] wordPng = word.ToImage(new WordImageExportOptions { BackgroundColor = OfficeColor.White }).Bytes;

        HtmlToRtfResult rtfResult = source.ConvertToRtfWithEvidence();
        byte[] rtf = Encoding.ASCII.GetBytes(rtfResult.Value.ToRtf());
        RtfDocument reopenedRtf = RtfDocument.Parse(Encoding.ASCII.GetString(rtf));

        HtmlToExcelResult excelResult = source.ConvertToExcelWithEvidence(
            new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic });
        byte[] xlsx = SaveExcel(excelResult.Value);
        using ExcelDocument excel = ExcelDocument.Load(
            new MemoryStream(xlsx),
            new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
        byte[] excelPng = Assert.Single(excel.Sheets).ToImage(
            new ExcelImageExportOptions { Scope = ExcelImageExportScope.Range, Range = "A1:E16" }).Bytes;

        HtmlToPowerPointResult powerPointResult = source.ConvertToPowerPointWithEvidence(
            new HtmlPowerPointExportOptions { Mode = HtmlImportMode.Generic });
        byte[] pptx = SavePowerPoint(powerPointResult.Value);
        using PowerPointDocument powerPoint = PowerPointDocument.Load(
            new MemoryStream(pptx),
            new PowerPointLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
        PowerPointSlide powerPointSlide = Assert.Single(powerPoint.Slides);
        PowerPointTextBox ordinaryFlow = Assert.Single(powerPointSlide.TextBoxes, box => box.Text == "Ordinary flow");
        PowerPointTextBox positionedBox = Assert.Single(powerPointSlide.TextBoxes, box => box.Text == "Editable positioned");
        PowerPointTextBox gridBox = Assert.Single(powerPointSlide.TextBoxes, box => box.Text == "Grid content");
        Assert.False(Overlaps(ordinaryFlow, gridBox));
        Assert.False(Overlaps(positionedBox, gridBox));
        byte[] powerPointPng = powerPointSlide.ToImage().Bytes;

        WriteEvidenceWhenRequested("editable-layout.docx", docx);
        WriteEvidenceWhenRequested("editable-layout.rtf", rtf);
        WriteEvidenceWhenRequested("editable-layout.xlsx", xlsx);
        WriteEvidenceWhenRequested("editable-layout.pptx", pptx);
        WriteEvidenceWhenRequested("editable-layout-word.png", wordPng);
        if (!string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("OFFICEIMO_HTML_LAYOUT_EVIDENCE_DIR"))) {
            WriteEvidenceWhenRequested("editable-layout-word.pdf", word.ToPdf().ToBytes());
            WriteEvidenceWhenRequested("editable-layout-word.svg", word.ToImage(new WordImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
        }
        WriteEvidenceWhenRequested("editable-layout-excel.png", excelPng);
        WriteEvidenceWhenRequested("editable-layout-powerpoint.png", powerPointPng);

        AssertNativeVisual(wordPng, minimumNonWhitePixels: 150, "DOCX");
        AssertNativeVisual(excelPng, minimumNonWhitePixels: 100, "XLSX");
        AssertNativeVisual(powerPointPng, minimumNonWhitePixels: 100, "PPTX");
        Assert.Contains(reopenedRtf.Paragraphs, paragraph =>
            paragraph.Frame.Width == OfficeLength.Points(180) &&
            paragraph.ToPlainText().Contains("Editable positioned", StringComparison.Ordinal));
    }

    private static byte[] SaveWord(WordDocument document) {
        using (document) {
            using var stream = new MemoryStream();
            document.Save(stream);
            return stream.ToArray();
        }
    }

    private static byte[] SaveExcel(ExcelDocument document) {
        using (document) {
            using var stream = new MemoryStream();
            document.Save(stream);
            return stream.ToArray();
        }
    }

    private static byte[] SavePowerPoint(PowerPointDocument presentation) {
        using (presentation) {
            using var stream = new MemoryStream();
            presentation.Save(stream);
            return stream.ToArray();
        }
    }

    private static void AssertNativeVisual(byte[] png, int minimumNonWhitePixels, string destination) {
        OfficeRasterImage image = VisualBaselineTestSupport.DecodePng(
            png,
            destination + " editable-layout evidence is not a valid PNG.");
        Assert.True(image.Width > 0 && image.Height > 0);
        Assert.True(
            VisualBaselineTestSupport.CountNonWhiteVisiblePixels(image) >= minimumNonWhitePixels,
            destination + " editable-layout evidence did not contain enough rendered content.");
        Assert.True(
            CountPixelsNear(image, OfficeColor.FromRgb(219, 234, 254), tolerance: 12) >= 40,
            destination + " editable-layout evidence did not render the native positioned-region fill.");
    }

    private static int CountPixelsNear(OfficeRasterImage image, OfficeColor expected, int tolerance) {
        int count = 0;
        for (int y = 0; y < image.Height; y++) {
            for (int x = 0; x < image.Width; x++) {
                OfficeColor actual = image.GetPixel(x, y);
                if (Math.Abs(actual.R - expected.R) <= tolerance &&
                    Math.Abs(actual.G - expected.G) <= tolerance &&
                    Math.Abs(actual.B - expected.B) <= tolerance) {
                    count++;
                }
            }
        }
        return count;
    }

    private static bool Overlaps(PowerPointTextBox first, PowerPointTextBox second) =>
        first.Left.ToPoints() < second.Left.ToPoints() + second.Width.ToPoints()
        && first.Left.ToPoints() + first.Width.ToPoints() > second.Left.ToPoints()
        && first.Top.ToPoints() < second.Top.ToPoints() + second.Height.ToPoints()
        && first.Top.ToPoints() + first.Height.ToPoints() > second.Top.ToPoints();

    private static void WriteEvidenceWhenRequested(string fileName, byte[] bytes) {
        string? folder = Environment.GetEnvironmentVariable("OFFICEIMO_HTML_LAYOUT_EVIDENCE_DIR");
        if (string.IsNullOrWhiteSpace(folder)) return;
        Directory.CreateDirectory(folder);
        File.WriteAllBytes(Path.Combine(folder, fileName), bytes);
    }
}
