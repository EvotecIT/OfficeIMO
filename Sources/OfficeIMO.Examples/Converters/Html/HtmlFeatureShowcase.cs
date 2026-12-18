using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;

namespace OfficeIMO.Examples.Html {
    internal static partial class Html {
        /// <summary>Renders the small, self-contained HTML examples used by the website gallery.</summary>
        public static void Example_HtmlFeatureShowcase(string folderPath) {
            string sourceRoot = Path.Combine(AppContext.BaseDirectory, "Converters", "Html", "Content", "Showcase");
            string outputRoot = Path.Combine(folderPath, "HtmlFeatures");
            Directory.CreateDirectory(outputRoot);
            string[] names = Directory.GetFiles(sourceRoot, "*.html")
                .Select(path => Path.GetFileNameWithoutExtension(path)).OrderBy(name => name, StringComparer.Ordinal).ToArray();

            foreach (string name in names) {
                string html = File.ReadAllText(Path.Combine(sourceRoot, name + ".html"));
                var options = new HtmlPdfExportOptions {
                    PageSize = OfficePageSizes.A4.Landscape(),
                    Margins = HtmlRenderMargins.All(24D),
                    BackgroundColor = OfficeColor.White,
                    ConicGradientQualitySegments = 72
                };
                HtmlConversionDocument document = HtmlConversionDocument.Parse(html);
                HtmlRenderDocument rendered = HtmlRenderEngine.Render(document, HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged, options: options)).Document;
                HtmlDiagnostic[] warnings = rendered.NativeDiagnostics
                    .Where(diagnostic => diagnostic.Severity != OfficeDiagnosticSeverity.Information).ToArray();
                // Warnings describe fidelity limits of the managed renderer. Report them and keep
                // writing the showcase; only errors mean the page could not be produced.
                foreach (HtmlDiagnostic warning in warnings) {
                    Console.WriteLine($"{name}: {warning.Severity} {warning.Code}: {warning.Message}");
                }
                if (warnings.Any(diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error)) {
                    throw new InvalidOperationException(name + ": " + string.Join("; ", warnings.Select(diagnostic => diagnostic.Code + ": " + diagnostic.Message)));
                }
                int expectedPages = name == "page-breaks" ? 2 : 1;
                if (rendered.Pages.Count != expectedPages) {
                    throw new InvalidOperationException($"{name}: expected {expectedPages} page(s), found {rendered.Pages.Count}.");
                }

                string stem = Path.Combine(outputRoot, name);
                File.WriteAllText(stem + ".html", html);
                document.SaveAsPdf(stem + ".pdf", options);
                var imageOptions1 = options.Clone();
                imageOptions1.Format = OfficeImageExportFormat.Png;
                imageOptions1.FileConflict = OfficeFileConflictPolicy.Replace;
                document.SaveAsImage(stem + ".png", imageOptions1);
                var imageOptions2 = options.Clone();
                imageOptions2.Format = OfficeImageExportFormat.Svg;
                imageOptions2.FileConflict = OfficeFileConflictPolicy.Replace;
                document.SaveAsImage(stem + ".svg", imageOptions2);
                var inspection = global::OfficeIMO.Pdf.PdfDocument.Load(new System.IO.MemoryStream(File.ReadAllBytes(stem + ".pdf"))).Inspect();
                if (name == "fillable-forms" && inspection.FormFieldCount < 4) {
                    throw new InvalidOperationException($"{name}: expected at least four interactive PDF fields, found {inspection.FormFieldCount}.");
                }
                Console.WriteLine($"{name}: {rendered.Pages.Count} page(s), {inspection.FormFieldCount} fields; HTML, PDF, PNG, SVG written to {outputRoot}");
            }
        }
    }
}
