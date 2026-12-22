using System.Diagnostics;
using System.Globalization;
using System.Text;
using Docnet.Core;
using Docnet.Core.Models;
using Docnet.Core.Readers;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf.Benchmarks.Comparisons;

/// <summary>
/// Renders the same PDF pages to PNG with OfficeIMO, miPDFlib, OneImage.Pdf, Meziantou.Framework.Pdf and PDFium
/// (through Docnet.Core) and compares the results. Every engine renders at 72 DPI times the scale on white and
/// returns complete PNG bytes. The managed libraries use their own PNG encoders; PDFium's pixels are composited on
/// white and encoded with OfficeIMO's. PDFium's render-only time is reported separately. Every page must match
/// OfficeIMO's dimensions and show ink before its timing is reported. The renderers antialias text differently, so
/// agreement with PDFium is a similarity measure rather than an equality gate.
/// </summary>
internal static class PdfPageRenderComparisonRunner {
    private static readonly OfficeRasterEncodingOptions EncodingOptions = new() {
        WriteResolutionMetadata = false,
        Png = new OfficePngEncodeOptions { WritePhysicalResolution = false }
    };

    internal static int Run(string[] args) {
        int pages = ReadInt(args, "--pages", 4);
        int samples = ReadInt(args, "--samples", 5);
        var inputs = new List<(string Name, byte[] Bytes)>();
        PdfBenchmarkScenario scenario = PdfBenchmarkScenario.Get(PdfBenchmarkScale.Medium);
        foreach (PdfBenchmarkProducer producer in Enum.GetValues<PdfBenchmarkProducer>()) {
            inputs.Add((producer + " report", PdfPreparedReadInputs.Resolve(producer, scenario)));
        }
        for (int index = 1; index < args.Length - 1; index++) {
            if (string.Equals(args[index], "--input", StringComparison.OrdinalIgnoreCase)) {
                string path = Path.GetFullPath(args[++index]);
                inputs.Add((Path.GetFileName(path), File.ReadAllBytes(path)));
            }
        }

        (string Name, Func<byte[], int, double, byte[][]> Render)[] engines = [
            ("OfficeIMO", RenderOfficeImo),
            ("miPDFlib", MiPdfComparisonEngines.RenderPng),
            ("OneImage.Pdf", OnePdfPageRenderer.RenderPng),
            ("Meziantou.Framework.Pdf", MeziantouPdfComparisonEngines.RenderPng),
            ("PDFium", static (pdf, count, scale) => RenderPdfium(pdf, count, scale, encode: true, out _))
        ];
        var report = new StringBuilder();
        report.AppendLine($"PDFium through Docnet.Core {VersionOf(typeof(DocLib))}; miPDFlib {VersionOf(typeof(MiPdf.Rendering.PdfRenderer))}; OneImage.Pdf {VersionOf(typeof(OneImage.Pdf.PdfFormat))}; Meziantou.Framework.Pdf {VersionOf(typeof(Meziantou.Framework.Pdf.Rendering.PdfRenderer))}; {pages} pages per input; minimum of {samples} timed samples.");
        report.AppendLine("KiB/page is managed allocation on every thread; PDFium's native memory is not counted. Mean luma difference and pixels within 32 compare each engine with PDFium.");
        report.AppendLine();
        report.AppendLine("| Input | Scale | Pages | Engine | ms/page | KiB/page | Mean luma difference | Pixels within 32 |");
        report.AppendLine("| --- | ---: | ---: | --- | ---: | ---: | ---: | ---: |");
        foreach ((string name, byte[] pdf) in inputs) {
            foreach (double scale in new[] { 1D, 2D }) {
                int count = Math.Min(pages, PdfDocument.Load(new MemoryStream(pdf, writable: false)).Pages.Count);
                byte[][][] rendered = engines.Select(engine => engine.Render(pdf, count, scale)).ToArray();
                var similarity = new (double MeanDifference, double WithinTolerance)[engines.Length];
                var times = new double[engines.Length];
                var allocated = new long[engines.Length];
                for (int engine = 0; engine < engines.Length; engine++) {
                    Compare(name, scale, engines[0].Name, rendered[0], engines[engine].Name, rendered[engine]);
                    similarity[engine] = Compare(name, scale, engines[engine].Name, rendered[engine], engines[^1].Name, rendered[^1]);
                    times[engine] = double.MaxValue;
                    allocated[engine] = long.MaxValue;
                }

                double pdfiumRenderTime = double.MaxValue;
                for (int sample = 0; sample < samples; sample++) {
                    for (int engine = 0; engine < engines.Length; engine++) {
                        GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: true);
                        long before = GC.GetTotalAllocatedBytes(precise: true);
                        var stopwatch = Stopwatch.StartNew();
                        engines[engine].Render(pdf, count, scale);
                        times[engine] = Math.Min(times[engine], stopwatch.Elapsed.TotalMilliseconds);
                        allocated[engine] = Math.Min(allocated[engine], GC.GetTotalAllocatedBytes(precise: true) - before);
                    }

                    RenderPdfium(pdf, count, scale, encode: false, out double renderOnly);
                    pdfiumRenderTime = Math.Min(pdfiumRenderTime, renderOnly);
                }

                for (int engine = 0; engine < engines.Length; engine++) {
                    report.AppendLine(string.Create(CultureInfo.InvariantCulture,
                        $"| {name} | {scale:0.#}x | {count} | {engines[engine].Name} | {times[engine] / count:F1} | {allocated[engine] / 1024D / count:F0} | {similarity[engine].MeanDifference:F2} | {similarity[engine].WithinTolerance:P2} |"));
                }

                report.AppendLine(string.Create(CultureInfo.InvariantCulture,
                    $"| {name} | {scale:0.#}x | {count} | PDFium (render only) | {pdfiumRenderTime / count:F1} | | | |"));
            }
        }
        Console.Write(report.ToString());
        string? output = ReadOption(args, "--output");
        if (output != null) File.WriteAllText(Path.GetFullPath(output), report.ToString());
        return 0;
    }

    private static byte[][] RenderOfficeImo(byte[] pdf, int count, double scale) {
        IReadOnlyList<PdfPageRenderResult> results = PdfDocument.Load(new MemoryStream(pdf, writable: false)).Render.Pages(
            new PdfImageExportOptions {
                PageSelector = OfficePageSelector.Parse("1-" + count),
                Format = OfficeImageExportFormat.Png,
                // The scale is pixels per point, as in PDFium; image export counts from 96 DPI.
                Scale = scale * 72D / 96D,
                BackgroundColor = OfficeIMO.OfficeColor.White,
                MaxOutputs = count,
                ContinueOnError = false
            });
        return results.Select(result => result.Bytes ?? throw new InvalidDataException($"OfficeIMO did not render page {result.PageNumber}.")).ToArray();
    }

    private static byte[][] RenderPdfium(byte[] pdf, int count, double scale, bool encode, out double renderMilliseconds) {
        var pagesOut = new byte[count][];
        renderMilliseconds = 0D;
        using IDocReader document = DocLib.Instance.GetDocReader(pdf, new PageDimensions(scale));
        for (int page = 0; page < count; page++) {
            var stopwatch = Stopwatch.StartNew();
            using IPageReader reader = document.GetPageReader(page);
            byte[] bgra = reader.GetImage(RenderFlags.RenderAnnotations);
            int width = reader.GetPageWidth(), height = reader.GetPageHeight();
            renderMilliseconds += stopwatch.Elapsed.TotalMilliseconds;
            if (!encode) continue;
            // PDFium leaves unpainted pixels transparent; composite on white like the OfficeIMO lane.
            var rgba = new byte[bgra.Length];
            for (int index = 0; index < bgra.Length; index += 4) {
                int alpha = bgra[index + 3], inverse = 255 - alpha;
                rgba[index] = (byte)((bgra[index + 2] * alpha + 255 * inverse + 127) / 255);
                rgba[index + 1] = (byte)((bgra[index + 1] * alpha + 255 * inverse + 127) / 255);
                rgba[index + 2] = (byte)((bgra[index] * alpha + 255 * inverse + 127) / 255);
                rgba[index + 3] = 255;
            }
            pagesOut[page] = OfficeRasterImageEncoder.Encode(OfficeRasterImage.FromRgba32(width, height, rgba), OfficeImageExportFormat.Png, EncodingOptions);
        }
        return pagesOut;
    }

    // Mean absolute luma difference (0-255) and the share of pixels whose luma differs by at most 32.
    private static (double MeanDifference, double WithinTolerance) Compare(
        string name, double scale, string leftEngine, byte[][] leftPages, string rightEngine, byte[][] rightPages) {
        long difference = 0L, within = 0L, pixels = 0L;
        for (int page = 0; page < leftPages.Length; page++) {
            OfficeRasterImage left = OfficeRasterImageDecoder.Decode(leftPages[page]);
            OfficeRasterImage right = OfficeRasterImageDecoder.Decode(rightPages[page]);
            // Engines round fractional page sizes up or to nearest. Compare the shared area.
            if (Math.Abs(left.Width - right.Width) > 1 || Math.Abs(left.Height - right.Height) > 1) {
                throw new InvalidDataException(
                    $"{name} page {page + 1} at {scale}x: {leftEngine} {left.Width}x{left.Height} and {rightEngine} {right.Width}x{right.Height} differ.");
            }
            byte[] a = left.GetPixels(), b = right.GetPixels();
            RequireInk(a, $"{leftEngine} {name} page {page + 1}");
            RequireInk(b, $"{rightEngine} {name} page {page + 1}");
            int width = Math.Min(left.Width, right.Width), height = Math.Min(left.Height, right.Height);
            for (int y = 0; y < height; y++) {
                for (int x = 0; x < width; x++) {
                    int delta = Math.Abs(Luma(a, (y * left.Width + x) * 4) - Luma(b, (y * right.Width + x) * 4));
                    difference += delta;
                    if (delta <= 32) within++;
                    pixels++;
                }
            }
        }
        return ((double)difference / pixels, (double)within / pixels);
    }

    private static void RequireInk(byte[] rgba, string label) {
        long ink = 0L;
        for (int index = 0; index < rgba.Length; index += 4) if (Luma(rgba, index) < 224) ink++;
        if (ink * 1000L < rgba.Length / 4) throw new InvalidDataException(label + " rendered blank.");
    }

    // Luma of the pixel composited onto white, so a renderer that leaves unpainted pixels transparent is compared and
    // checked for ink the same way as one that paints an opaque white page.
    private static int Luma(byte[] rgba, int offset) {
        int luma = (rgba[offset] * 299 + rgba[offset + 1] * 587 + rgba[offset + 2] * 114) / 1000;
        int alpha = rgba[offset + 3];
        return (luma * alpha + 255 * (255 - alpha) + 127) / 255;
    }

    private static Version? VersionOf(Type type) => type.Assembly.GetName().Version;

    private static int ReadInt(string[] args, string option, int fallback) {
        string? value = ReadOption(args, option);
        return value == null ? fallback : int.Parse(value, CultureInfo.InvariantCulture);
    }

    private static string? ReadOption(string[] args, string option) {
        for (int index = 1; index < args.Length - 1; index++) {
            if (string.Equals(args[index], option, StringComparison.OrdinalIgnoreCase)) return args[index + 1];
        }
        return null;
    }
}
