using OfficeIMO.Drawing;
using OfficeIMO.Markdown;
using OmdListItem = OfficeIMO.Markdown.ListItem;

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

        // The title and names of a chart, or the nodes of a SmartArt diagram, as a paragraph and a list.
        private static void AddGraphicWords(List<IMarkdownBlock> blocks, WordGraphicText graphic, WordMarkdownExportOptions options) {
            var list = new UnorderedListBlock();
            string? title = graphic.Chart?.Title;
            if (graphic.Chart is { } chart) {
                foreach ((string label, IReadOnlyList<string> texts) in new[] {
                             ("Axis titles", chart.AxisTitles), ("Series", chart.Series), ("Categories", chart.Categories) }) {
                    if (texts.Count > 0) list.AddItem(OmdListItem.Text(label + ": " + string.Join("; ", texts)));
                }
            }
            foreach (string node in graphic.Nodes) list.AddItem(OmdListItem.Text(node));
            if (title == null && list.Items.Count == 0) {
                if (CreateUnsupportedContentBlock(options, graphic.Kind) is { } placeholder) blocks.Add(placeholder);
                return;
            }

            ReportOmission(options, graphic.Chart != null
                ? "A Word chart was written as its title and names; its values and appearance were left out of Markdown."
                : "A Word SmartArt diagram was written as a list of its text; its layout was left out of Markdown.", graphic.Kind);
            if (title != null) blocks.Add(new ParagraphBlock(CreateInlineSequence().Text(title)));
            if (list.Items.Count > 0) blocks.Add(list);
        }
    }
}
