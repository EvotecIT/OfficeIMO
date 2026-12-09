#if !NETFRAMEWORK
using MiPdf.Fonts;
using MiPdf.Layout;
using MiPdf.Rendering;
using MiPdf.Text;
using MiPdfDocument = MiPdf.PdfDocument;

namespace OfficeIMO.Pdf.Benchmarks.Comparisons;

/// <summary>
/// miPDFlib implementations of the shared read, Markdown, generation and page-render contracts. Every method opens
/// or creates its own document, as a caller working from bytes does, and uses the library's default options.
/// </summary>
internal static class MiPdfComparisonEngines {
    /// <summary>Whole-document text, which the library joins with form feeds between pages.</summary>
    internal static PdfReadObservation Read(byte[] pdf) {
        using MiPdfDocument document = MiPdfDocument.Open(pdf);
        return PdfBenchmarkValidation.Observe(document.PageCount, document.ExtractText());
    }

    internal static string ExtractText(byte[] pdf) {
        using MiPdfDocument document = MiPdfDocument.Open(pdf);
        return document.ExtractText();
    }

    internal static IReadOnlyList<string> ExtractPages(byte[] pdf) {
        using MiPdfDocument document = MiPdfDocument.Open(pdf);
        var pages = new string[document.PageCount];
        for (int page = 1; page <= pages.Length; page++) {
            pages[page - 1] = document.GetPage(page).ExtractText();
        }

        return pages;
    }

    /// <summary>Layout analysis and Markdown export of the whole document.</summary>
    internal static string ExtractMarkdown(byte[] pdf) {
        using MiPdfDocument document = MiPdfDocument.Open(pdf);
        return PdfLayoutExport.ToMarkdown(document);
    }

    /// <summary>
    /// Lays out the shared report contract with the embedded Carlito font: one page per scenario page with a level-1
    /// heading, the narrative paragraphs and a four-column table whose first row is the header row.
    /// </summary>
    internal static byte[] Generate(PdfBenchmarkScenario scenario) {
        using MiPdfDocument pdf = MiPdfDocument.Create();
        PdfTrueTypeFont font = PdfTrueTypeFont.FromBytes(PdfBenchmarkAssets.CarlitoRegular);
        using (var layout = new LayoutDocument(pdf, MiPdf.PageSize.A4, new Thickness(32))) {
            for (int page = 1; page <= scenario.PageCount; page++) {
                layout.Add(new Paragraph(scenario.PageTitle(page), font, 18).AsHeading(1));
                for (int paragraph = 0; paragraph < scenario.ParagraphsPerPage; paragraph++) {
                    layout.Add(new Paragraph(scenario.Narrative(page, paragraph), font, 9));
                }

                var table = new Table([2, 2, 1, 1]) {
                    Font = font,
                    HeaderFont = font,
                    FontSize = 9,
                    CellPadding = new Thickness(3)
                };
                IReadOnlyList<string[]> rows = scenario.TableRows(page);
                foreach (string cell in rows[0]) table.AddHeaderCell(cell);
                for (int row = 1; row < rows.Count; row++) {
                    foreach (string cell in rows[row]) table.AddCell(cell);
                }
                layout.Add(table);
                if (page < scenario.PageCount) {
                    layout.NewPage();
                }
            }
        }

        return pdf.ToArray();
    }

    /// <summary>
    /// The report as <see cref="Generate"/> lays it out, with the heading and the header row in Carlito Bold, which
    /// is the face OfficeIMO uses for them.
    /// </summary>
    internal static byte[] GenerateWithBoldHeadings(PdfBenchmarkScenario scenario) {
        using MiPdfDocument pdf = MiPdfDocument.Create();
        PdfTrueTypeFont font = PdfTrueTypeFont.FromBytes(PdfBenchmarkAssets.CarlitoRegular);
        PdfTrueTypeFont bold = PdfTrueTypeFont.FromBytes(PdfBenchmarkAssets.CarlitoBold);
        using (var layout = new LayoutDocument(pdf, MiPdf.PageSize.A4, new Thickness(32))) {
            for (int page = 1; page <= scenario.PageCount; page++) {
                layout.Add(new Paragraph(scenario.PageTitle(page), bold, 18).AsHeading(1));
                for (int paragraph = 0; paragraph < scenario.ParagraphsPerPage; paragraph++) {
                    layout.Add(new Paragraph(scenario.Narrative(page, paragraph), font, 9));
                }

                var table = new Table([2, 2, 1, 1]) {
                    Font = font,
                    HeaderFont = bold,
                    FontSize = 9,
                    CellPadding = new Thickness(3)
                };
                IReadOnlyList<string[]> rows = scenario.TableRows(page);
                foreach (string cell in rows[0]) table.AddHeaderCell(cell);
                for (int row = 1; row < rows.Count; row++) {
                    foreach (string cell in rows[row]) table.AddCell(cell);
                }
                layout.Add(table);
                if (page < scenario.PageCount) {
                    layout.NewPage();
                }
            }
        }

        return pdf.ToArray();
    }

    /// <summary>Renders the first <paramref name="count"/> pages to PNG at 72 DPI times <paramref name="scale"/>.</summary>
    internal static byte[][] RenderPng(byte[] pdf, int count, double scale) {
        using MiPdfDocument document = MiPdfDocument.Open(pdf);
        var options = new PdfRenderOptions { Dpi = 72D * scale };
        var pages = new byte[count][];
        for (int page = 0; page < count; page++) {
            pages[page] = PdfRenderer.RenderToPng(document.GetPage(page + 1), options);
        }

        return pages;
    }
}
#endif
