#if NET10_0_OR_GREATER
using System.Text;
using Meziantou.Framework.Imaging;
using Meziantou.Framework.Imaging.Formats;
using Meziantou.Framework.Pdf.Rendering;
using Meziantou.Framework.WebPlatform.Css.Om;
using Meziantou.Framework.WebPlatform.Dom;
using Meziantou.Framework.WebPlatform.Imaging;
using Meziantou.Framework.WebPlatform.PdfRendering;
using MzPdf = Meziantou.Framework.Pdf;

namespace OfficeIMO.Pdf.Benchmarks.Comparisons;

/// <summary>
/// Meziantou.Framework.Pdf implementations of the shared read, generation, page-render and page-operation contracts,
/// and Meziantou.Framework.WebPlatform.PdfRendering for HTML to PDF. The packages target net10.0 and later, so these
/// lanes exist only in the net10.0 build. Every method opens or creates its own document and keeps the library's
/// defaults unless the shared contract sets a value.
/// </summary>
internal static class MeziantouPdfComparisonEngines {
    internal static PdfReadObservation Read(byte[] pdf) {
        MzPdf.PdfDocument document = MzPdf.PdfDocument.Open(pdf);
        var text = new StringBuilder();
        foreach (MzPdf.PdfPage page in document.Pages) text.Append(page.ExtractText()).Append('\n');
        return PdfBenchmarkValidation.Observe(document.Pages.Count, text.ToString());
    }

    internal static IReadOnlyList<string> ExtractPages(byte[] pdf) {
        MzPdf.PdfDocument document = MzPdf.PdfDocument.Open(pdf);
        var pages = new string[document.Pages.Count];
        for (int page = 0; page < pages.Length; page++) pages[page] = document.Pages[page].ExtractText();
        return pages;
    }

    /// <summary>
    /// Lays out the shared report contract with the flow document: one page per scenario page with a level-1 heading,
    /// the narrative paragraphs and a four-column table whose first row is the header row. Output is tagged by default.
    /// </summary>
    internal static byte[] Generate(PdfBenchmarkScenario scenario) {
        var document = new MzPdf.PdfFlowDocument(new MzPdf.PdfFlowOptions {
            Title = scenario.Name,
            Language = "en-US",
            Font = MzPdf.PdfFont.Load(PdfBenchmarkAssets.CarlitoRegular),
            HeadingFont = MzPdf.PdfFont.Load(PdfBenchmarkAssets.CarlitoBold),
            FontSize = 9,
            MarginLeft = 32,
            MarginTop = 32,
            MarginRight = 32,
            MarginBottom = 32
        });
        for (int page = 1; page <= scenario.PageCount; page++) {
            document.Heading(1, scenario.PageTitle(page));
            for (int paragraph = 0; paragraph < scenario.ParagraphsPerPage; paragraph++) {
                document.Paragraph(scenario.Narrative(page, paragraph));
            }

            IReadOnlyList<string[]> rows = scenario.TableRows(page);
            document.Table(table => {
                table.CellPadding = 3;
                table.Columns([2, 2, 1, 1]);
                table.HeaderRow(rows[0]);
                for (int row = 1; row < rows.Count; row++) table.Row(rows[row]);
            });
            if (page < scenario.PageCount) document.PageBreak();
        }

        return document.Build().ToByteArray();
    }

    /// <summary>Renders the first <paramref name="count"/> pages to PNG at 72 DPI times <paramref name="scale"/>.</summary>
    internal static byte[][] RenderPng(byte[] pdf, int count, double scale) {
        MzPdf.PdfDocument document = MzPdf.PdfDocument.Open(pdf);
        var options = new PdfRenderOptions { Dpi = 72D * scale };
        var encoder = new PngEncoder();
        var pages = new byte[count][];
        for (int page = 0; page < count; page++) {
            using Image<Rgba32> image = PdfRenderer.RenderPage(document.Pages[page], options);
            using var output = new MemoryStream();
            image.Save(output, encoder);
            pages[page] = output.ToArray();
        }

        return pages;
    }

    internal static byte[][] Split(byte[] source, int pagesPerDocument) {
        MzPdf.PdfDocument input = MzPdf.PdfDocument.Open(source);
        int pageCount = input.Pages.Count;
        var outputs = new byte[(pageCount + pagesPerDocument - 1) / pagesPerDocument][];
        for (int part = 0; part < outputs.Length; part++) {
            var output = new MzPdf.PdfDocument();
            int end = Math.Min(pageCount, (part + 1) * pagesPerDocument);
            for (int page = part * pagesPerDocument; page < end; page++) output.Pages.Add(input.Pages[page]);
            outputs[part] = output.ToByteArray();
        }

        return outputs;
    }

    internal static byte[] Merge(byte[][] sources) {
        var output = new MzPdf.PdfDocument();
        foreach (byte[] source in sources) {
            MzPdf.PdfDocument input = MzPdf.PdfDocument.Open(source);
            foreach (MzPdf.PdfPage page in input.Pages) output.Pages.Add(page);
        }

        return output.ToByteArray();
    }

    internal static byte[] Select(byte[] source, int[] pageNumbers) {
        MzPdf.PdfDocument input = MzPdf.PdfDocument.Open(source);
        var output = new MzPdf.PdfDocument();
        foreach (int pageNumber in pageNumbers) output.Pages.Add(input.Pages[pageNumber - 1]);
        return output.ToByteArray();
    }

    /// <summary>
    /// Loads the document into a browsing context, runs its event loop until the embedded fonts and images are loaded,
    /// and prints it as a tagged PDF. The @page rules of the document set the page size and margins.
    /// </summary>
    internal static byte[] GenerateHtml(string html) => GenerateHtml(html, font: null);

    /// <summary>Prints a document that names a font family the caller supplies, added to the document's font set.</summary>
    internal static byte[] GenerateHtml(string html, PdfEmbeddedFontFamily? font) {
        using var context = new BrowsingContext(new BrowsingContextOptions { RenderingBackend = new ImagingRenderingBackend() });
        Document document = context.Navigate("https://benchmark.example/", _ => html);
        if (font != null) {
            document.Fonts.Add(new FontFace(font.FamilyName, PdfBenchmarkAssets.CarlitoRegular));
            document.Fonts.Add(new FontFace(font.FamilyName, PdfBenchmarkAssets.CarlitoBold, new FontFaceDescriptors { Weight = "700" }));
        }

        context.EventLoop.RunUntilIdle();
        return context.PrintToPdf().ToByteArray();
    }
}
#endif
