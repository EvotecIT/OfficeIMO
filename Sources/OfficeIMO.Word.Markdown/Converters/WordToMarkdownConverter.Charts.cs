using OfficeIMO.Drawing;
using OfficeIMO.Markdown;

namespace OfficeIMO.Word.Markdown {
    internal partial class WordToMarkdownConverter {
        private bool TryCreateChartSvgFallbackBlock(
            WordChart chart,
            WordMarkdownExportOptions options,
            out IMarkdownBlock block) {
            block = null!;

            if (!chart.TryGetOfficeSnapshot(out var snapshot)) {
                options.Warn("Word chart could not be rendered as an SVG Markdown image because its cached chart data could not be read.");
                return false;
            }

            try {
                OfficeChartSnapshot officeSnapshot = snapshot;
                OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(officeSnapshot, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false, Culture = options.Culture });
                OfficeDrawingQualityReport quality = OfficeDrawingQualityAnalyzer.Analyze(drawing);
                if (quality.HasIssues) {
                    options.Warn("Rendered Word chart '" + GetChartDisplayName(snapshot) + "' with shared drawing quality warnings: " + FormatQualityIssues(quality));
                }

                byte[] svgBytes = OfficeDrawingSvgExporter.ToSvgBytes(drawing);
                string displayName = GetChartDisplayName(snapshot);
                string source = options.VisualFallbackMode == WordMarkdownVisualFallbackMode.SvgFile
                    ? WriteVisualFallbackSvgResource(svgBytes, displayName, options)
                    : "data:image/svg+xml;base64," + System.Convert.ToBase64String(svgBytes);
                string alt = string.IsNullOrWhiteSpace(snapshot.Title) ? "Word chart" : snapshot.Title!;
                var sequence = new InlineSequence { AutoSpacing = false };
                sequence.AddRaw(new ImageInline(alt, source, title: null, plainAltText: alt));
                block = new ParagraphBlock(sequence);
                options.Warn("Rendered Word chart '" + displayName + "' as an SVG Markdown image fallback.");
                return true;
            } catch (Exception ex) {
                options.Warn("Word chart could not be rendered as an SVG Markdown image fallback. " + ex.Message);
                return false;
            }
        }

    }
}
