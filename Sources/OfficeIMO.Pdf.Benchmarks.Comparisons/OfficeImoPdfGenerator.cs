using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Benchmarks.Comparisons;

internal static class OfficeImoPdfGenerator {
    internal static byte[] Generate(PdfBenchmarkScenario scenario) {
        var options = new PdfCreateOptions {
            CompressContentStreams = true,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9),
            FileVersion = PdfFileVersion.Pdf17,
            ObjectSerializationMode = PdfObjectSerializationMode.ForwardOnly
        };
        options.RegisterFontFamily(
            PdfStandardFont.Helvetica,
            new PdfEmbeddedFontFamily("Carlito", PdfBenchmarkAssets.CarlitoRegular));

        PdfDocument pdfWithInfo = PdfDocument.Create(pdf => pdf.Content(content => {
            for (int page = 1; page <= scenario.PageCount; page++) {
                content.H1(scenario.PageTitle(page));
                for (int paragraph = 0; paragraph < scenario.ParagraphsPerPage; paragraph++) {
                    string narrative = scenario.Narrative(page, paragraph);
                    content.Paragraph(builder => builder.AddText(narrative));
                }
                content.Table(scenario.TableRows(page));
                if (page < scenario.PageCount) {
                    content.PageBreak();
                }
            }
        }), options);
        pdfWithInfo.UpdateProperties(new PdfDocumentProperties { Title = scenario.Name });
        PdfDocument document = pdfWithInfo;

        return document.ToBytes();
    }

    /// <summary>
    /// The report with the settings miPDFlib's layout uses: A4 with 32 pt margins, the Carlito regular and bold faces,
    /// an 18 pt heading, 9 pt table text with 3 pt cell padding, columns weighted 2:2:1:1 instead of sized from their
    /// content, an outline built from the headings and no loss check on save. Text keeps the default shaping, which
    /// kerns like miPDFlib does.
    /// </summary>
    internal static byte[] GenerateLikeMiPdf(PdfBenchmarkScenario scenario) {
        var options = new PdfCreateOptions {
            CompressContentStreams = true,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9),
            FileVersion = PdfFileVersion.Pdf17,
            ObjectSerializationMode = PdfObjectSerializationMode.ForwardOnly,
            CreateOutlineFromHeadings = true
        };
        options.PageSetup.Size = OfficePageSizes.A4;
        PdfPageSetupMargins margins = options.PageSetup.Margins;
        margins.Left = margins.Top = margins.Right = margins.Bottom = global::OfficeIMO.OfficeLength.Points(32);
        options.RegisterFontFamily(
            PdfStandardFont.Helvetica,
            new PdfEmbeddedFontFamily("Carlito", PdfBenchmarkAssets.CarlitoRegular, PdfBenchmarkAssets.CarlitoBold));
        PdfTableStyle style = options.DefaultTableStyle ?? new PdfTableStyle();
        style.AutoFitColumns = false;
        style.ColumnWidthWeights = new double[] { 2, 2, 1, 1 };
        // miPDFlib's table: 9 pt text in the header and body and 3 pt padding on every side.
        style.FontSize = style.HeaderFontSize = global::OfficeIMO.OfficeLength.Points(9);
        style.CellPaddingX = style.CellPaddingY = global::OfficeIMO.OfficeLength.Points(3);
        style.CellPaddingLeft = style.CellPaddingRight = style.CellPaddingTop = style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(3);
        var heading = new PdfHeadingStyle { FontSize = global::OfficeIMO.OfficeLength.Points(18) };

        PdfDocument pdfWithInfo3 = PdfDocument.Create(pdf => pdf.Content(content => {
            for (int page = 1; page <= scenario.PageCount; page++) {
                content.H1(scenario.PageTitle(page), heading);
                for (int paragraph = 0; paragraph < scenario.ParagraphsPerPage; paragraph++) {
                    string narrative = scenario.Narrative(page, paragraph);
                    content.Paragraph(builder => builder.AddText(narrative));
                }
                content.Table(scenario.TableRows(page), style: style);
                if (page < scenario.PageCount) {
                    content.PageBreak();
                }
            }
        }), options);
        pdfWithInfo3.UpdateProperties(new PdfDocumentProperties { Title = scenario.Name });
        PdfDocument document = pdfWithInfo3;

        return document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
    }

    internal static byte[] GenerateHtml(string html, PdfEmbeddedFontFamily? fontFamily = null) {
        HtmlConversionDocument source = HtmlConversionDocument.Parse(html);
        var options = new HtmlPdfExportOptions();
        if (fontFamily != null) {
            options.PdfOptions.RegisterNamedFontFamily(fontFamily);
            options.PdfOptions.FontFamily = fontFamily.FamilyName;
        }
        using PdfDocument document = source.ToPdf(options);
        return document.ToBytes();
    }
}
