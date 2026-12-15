using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Reserves_Word_Post_Chart_Paragraph_Spacing() {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeWordChartParagraphSpacing.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeWordChartParagraphSpacing.pdf");
        string spacedPdfPath = Path.Combine(_directoryWithFiles, "PdfNativeWordChartParagraphSpacingExplicit.pdf");
        string beforePdfPath = Path.Combine(_directoryWithFiles, "PdfNativeWordChartParagraphSpacingBefore.pdf");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(420),OfficeIMO.OfficeLength.Points(520)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("BeforeChartSpacingProbe").SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            WordChart chart = document.AddChart(OfficeIMO.OfficeChartType.Pie,
                new OfficeIMO.OfficeChartData(new[] { "Passed", "Failed" }, new[] { new OfficeIMO.OfficeSeries("Values", new double[] { 4, 2 }) }),
                new WordChartOptions { Title = "ChartSpacingProbe", Width = OfficeIMO.OfficeLength.Pixels(360), Height = OfficeIMO.OfficeLength.Pixels(180) });
            document.Paragraphs.Last().SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            document.AddParagraph("AfterChartSpacingProbe");

            document.Save();
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(pdfPath)).Report;
        }

        Assert.DoesNotContain(conversionReport.Warnings, warning => warning.Code == "unsupported-chart");

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        var chartTitle = Assert.Single(words, word => word.Text == "ChartSpacingProbe");
        var afterChart = Assert.Single(words, word => word.Text == "AfterChartSpacingProbe");

        Assert.True(chartTitle.BoundingBox.Bottom > afterChart.BoundingBox.Top);

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("BeforeChartSpacingProbe").SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            WordChart chart = document.AddChart(OfficeIMO.OfficeChartType.Pie,
                new OfficeIMO.OfficeChartData(new[] { "Passed", "Failed" }, new[] { new OfficeIMO.OfficeSeries("Values", new double[] { 4, 2 }) }),
                new WordChartOptions { Title = "ChartSpacingProbe", Width = OfficeIMO.OfficeLength.Pixels(360), Height = OfficeIMO.OfficeLength.Pixels(180) });
            document.Paragraphs.Last().SpacingAfter = global::OfficeIMO.OfficeLength.Points(24D);
            WordParagraph after = document.AddParagraph("AfterChartSpacingProbe");
            after.SpacingBefore = global::OfficeIMO.OfficeLength.Points(12D);
            document.Save();
            document.SaveAsPdf(spacedPdfPath, options);
        }

        using PdfPigDocument spacedPdf = PdfPigDocument.Open(spacedPdfPath);
        var spacedText = Assert.Single(spacedPdf.GetPage(1).GetWords(), word => word.Text == "AfterChartSpacingProbe");
        Assert.InRange(afterChart.BoundingBox.Top - spacedText.BoundingBox.Top, 20D, 28D);

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("BeforeChartSpacingProbe").SpacingAfter = global::OfficeIMO.OfficeLength.Points(12D);
            WordChart chart = document.AddChart(OfficeIMO.OfficeChartType.Pie,
                new OfficeIMO.OfficeChartData(new[] { "Passed", "Failed" }, new[] { new OfficeIMO.OfficeSeries("Values", new double[] { 4, 2 }) }),
                new WordChartOptions { Title = "ChartSpacingProbe", Width = OfficeIMO.OfficeLength.Pixels(360), Height = OfficeIMO.OfficeLength.Pixels(180) });
            document.Paragraphs.Last().SpacingBefore = global::OfficeIMO.OfficeLength.Points(24D);
            document.Paragraphs.Last().SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            document.AddParagraph("AfterChartSpacingProbe");
            document.Save();
            document.SaveAsPdf(beforePdfPath, options);
        }

        using PdfPigDocument beforePdf = PdfPigDocument.Open(beforePdfPath);
        var shiftedChartTitle = Assert.Single(beforePdf.GetPage(1).GetWords(), word => word.Text == "ChartSpacingProbe");
        Assert.InRange(chartTitle.BoundingBox.Top - shiftedChartTitle.BoundingBox.Top, 20D, 28D);

    }
}
