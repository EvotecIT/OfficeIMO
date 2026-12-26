using System.Diagnostics;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.Markup.PowerPoint;

internal sealed partial class OfficeMarkupPowerPointExporter {
    private static IReadOnlyList<OfficeMarkupDiagnostic> ExportBlock(
        PowerPointSlide slide,
        OfficeMarkupBlock block,
        MarkupPowerPointExportOptions options,
        SlideCanvasMetrics metrics,
        LayoutCursor cursor,
        OfficeMarkupStyleResolver styleResolver) {
        switch (block) {
            case OfficeMarkupHeadingBlock heading:
                AddText(slide, heading.Text, cursor, height: heading.Level <= 2 ? 0.45 : 0.34, styleResolver.Resolve(heading));
                break;
            case OfficeMarkupParagraphBlock paragraph:
                AddText(slide, paragraph.Text, cursor, height: EstimateTextHeight(paragraph.Text), styleResolver.Resolve(paragraph));
                break;
            case OfficeMarkupCodeBlock code:
                AddCode(slide, code.Content, cursor, styleResolver.Resolve(code));
                break;
            case OfficeMarkupRawMarkdownBlock raw:
                if (options.IncludeUnsupportedBlocksAsText) {
                    AddText(slide, raw.Markdown, cursor, height: EstimateTextHeight(raw.Markdown), styleResolver.Resolve("caption"));
                }

                break;
            case OfficeMarkupListBlock list:
                return AddList(slide, list, cursor, options, metrics, styleResolver);
            case OfficeMarkupImageBlock image:
                return AddImage(slide, image, cursor, options, metrics);
            case OfficeMarkupTableBlock table:
                AddTable(slide, table, cursor);
                break;
            case OfficeMarkupDiagramBlock diagram:
                return AddDiagram(slide, diagram, cursor, options, metrics, styleResolver);
            case OfficeMarkupChartBlock chart:
                AddChart(slide, chart, cursor, options, metrics);
                break;
            case OfficeMarkupTextBoxBlock textBox:
                AddTextBox(slide, textBox, cursor, metrics, styleResolver);
                break;
            case OfficeMarkupCardBlock card:
                AddCard(slide, card, cursor, metrics, styleResolver);
                break;
            case OfficeMarkupColumnsBlock:
            case OfficeMarkupColumnBlock:
                break;
            case OfficeMarkupExtensionBlock extension:
                ExportExtension(slide, extension, options, metrics, cursor, styleResolver);
                break;
            default:
                if (options.IncludeUnsupportedBlocksAsText) {
                    AddText(slide, block.Kind.ToString(), cursor, height: 0.4, styleResolver.Resolve("caption"));
                }

                break;
        }
        return Array.Empty<OfficeMarkupDiagnostic>();
    }

    private static void ExportExtension(
        PowerPointSlide slide,
        OfficeMarkupExtensionBlock extension,
        MarkupPowerPointExportOptions options,
        SlideCanvasMetrics metrics,
        LayoutCursor cursor,
        OfficeMarkupStyleResolver styleResolver) {
        switch (Normalize(extension.Command)) {
            case "textbox":
                AddTextBox(slide, extension.Body, null, extension.Attributes, cursor, metrics, styleResolver.Resolve(extension));
                break;
            case "card":
                AddCard(slide, GetAttribute(extension.Attributes, "title"), extension.Body, null, extension.Attributes, cursor, metrics, styleResolver.Resolve(extension));
                break;
            case "column":
            case "left":
            case "right":
            case "columns":
                break;
            default:
                if (options.IncludeUnsupportedBlocksAsText && !string.IsNullOrWhiteSpace(extension.Body)) {
                    AddText(slide, extension.Body.Trim(), cursor, height: EstimateTextHeight(extension.Body), styleResolver.Resolve(extension));
                }

                break;
        }
    }

    private static void AddText(PowerPointSlide slide, string text, LayoutCursor cursor, double height, OfficeMarkupResolvedStyle? style = null) {
        if (string.IsNullOrWhiteSpace(text)) {
            return;
        }

        var actualHeight = Math.Max(0.28, Math.Min(height, cursor.RemainingHeight));
        var textBox = slide.AddTextBox(text.Trim(),global::OfficeIMO.OfficeLength.Inches(cursor.Left),global::OfficeIMO.OfficeLength.Inches(cursor.Top),global::OfficeIMO.OfficeLength.Inches(cursor.Width),global::OfficeIMO.OfficeLength.Inches(actualHeight));
        ApplyTextStyle(textBox, style);
        cursor.Advance(actualHeight);
    }

    // Code keeps its indentation and a font in which its columns line up.
    private static void AddCode(PowerPointSlide slide, string code, LayoutCursor cursor, OfficeMarkupResolvedStyle? style) {
        if (string.IsNullOrWhiteSpace(code)) {
            return;
        }

        int lines = code.TrimEnd().Split('\n').Length;
        double height = Math.Max(0.28, Math.Min(0.24 * lines + 0.2, cursor.RemainingHeight));
        var textBox = slide.AddTextBox(code.Trim('\r', '\n').TrimEnd(), OfficeLength.Inches(cursor.Left), OfficeLength.Inches(cursor.Top),
            OfficeLength.Inches(cursor.Width), OfficeLength.Inches(height));
        ApplyTextStyle(textBox, style);
        textBox.FontFamily = "Courier New";
        cursor.Advance(height);
    }

    private static void AddTextBox(PowerPointSlide slide, OfficeMarkupTextBoxBlock textBox, LayoutCursor cursor, SlideCanvasMetrics metrics, OfficeMarkupStyleResolver styleResolver) =>
        AddTextBox(slide, textBox.Text, textBox.Placement, textBox.Attributes, cursor, metrics, styleResolver.Resolve(textBox));

    private static void AddTextBox(
        PowerPointSlide slide,
        string text,
        OfficeMarkupPlacement? placement,
        IReadOnlyDictionary<string, string> attributes,
        LayoutCursor cursor,
        SlideCanvasMetrics metrics,
        OfficeMarkupResolvedStyle? style) {
        var box = ResolveBox(placement, attributes, cursor, 0.62, metrics);
        var textBox = slide.AddTextBox(text.Trim(),global::OfficeIMO.OfficeLength.Inches(box.Left),global::OfficeIMO.OfficeLength.Inches(box.Top),global::OfficeIMO.OfficeLength.Inches(box.Width),global::OfficeIMO.OfficeLength.Inches(box.Height));
        ApplyTextStyle(textBox, style);
        if (!HasExplicitPlacement(placement, attributes)) {
            cursor.Advance(box.Height);
        }
    }

    private static void AddCard(PowerPointSlide slide, OfficeMarkupCardBlock card, LayoutCursor cursor, SlideCanvasMetrics metrics, OfficeMarkupStyleResolver styleResolver) =>
        AddCard(slide, card.Title, card.Body, card.Placement, card.Attributes, cursor, metrics, styleResolver.Resolve(card));

    private static void AddCard(
        PowerPointSlide slide,
        string? title,
        string body,
        OfficeMarkupPlacement? placement,
        IReadOnlyDictionary<string, string> attributes,
        LayoutCursor cursor,
        SlideCanvasMetrics metrics,
        OfficeMarkupResolvedStyle? style) {
        var text = string.IsNullOrWhiteSpace(title)
            ? body.Trim()
            : title!.Trim() + Environment.NewLine + body.Trim();
        if (string.IsNullOrWhiteSpace(text)) {
            return;
        }

        var box = ResolveBox(placement, attributes, cursor, Math.Min(1.25, cursor.RemainingHeight), metrics);
        AddPanel(slide, box, style, "OfficeIMO Markup Card Panel");
        var textBox = slide.AddTextBox(text,global::OfficeIMO.OfficeLength.Inches(box.Left),global::OfficeIMO.OfficeLength.Inches(box.Top),global::OfficeIMO.OfficeLength.Inches(box.Width),global::OfficeIMO.OfficeLength.Inches(box.Height));
        ApplyTextStyle(textBox, style);
        if (!HasExplicitPlacement(placement, attributes)) {
            cursor.Advance(box.Height);
        }
    }

    private static IReadOnlyList<OfficeMarkupDiagnostic> AddList(PowerPointSlide slide, OfficeMarkupListBlock list, LayoutCursor cursor,
        MarkupPowerPointExportOptions options, SlideCanvasMetrics metrics, OfficeMarkupStyleResolver styleResolver) {
        if (!OfficeMarkupListTraversal.IsTextOnly(list)) {
            var diagnostics = new List<OfficeMarkupDiagnostic>();
            for (int index = 0; index < list.Items.Count; index++) {
                var item = list.Items[index];
                var lead = new OfficeMarkupListBlock(list.Ordered, list.Start + index);
                lead.AddItem(new OfficeMarkupListItem(item.Text, item.IsTask, item.IsChecked));
                diagnostics.AddRange(AddList(slide, lead, cursor, options, metrics, styleResolver));
                foreach (var child in OfficeMarkupListTraversal.ContentBlocks(item)) {
                    diagnostics.AddRange(ExportBlock(slide, child, options, metrics, cursor, styleResolver));
                }
            }
            return diagnostics;
        }
        var style = styleResolver.Resolve("body", list.Attributes);
        var items = list.Items.Select(item => item.Text).Where(text => !string.IsNullOrWhiteSpace(text)).ToList();
        if (items.Count == 0) {
            return Array.Empty<OfficeMarkupDiagnostic>();
        }

        var height = Math.Max(0.45, Math.Min(cursor.RemainingHeight, 0.28 * items.Count + 0.25));
        var box = slide.AddTextBox(string.Empty,global::OfficeIMO.OfficeLength.Inches(cursor.Left),global::OfficeIMO.OfficeLength.Inches(cursor.Top),global::OfficeIMO.OfficeLength.Inches(cursor.Width),global::OfficeIMO.OfficeLength.Inches(height));
        box.Clear();
        if (list.Ordered) {
            box.SetNumberedList(items, list.Start);
        } else {
            box.SetBullets(items);
        }

        ApplyTextStyle(box, style);
        cursor.Advance(height);
        return Array.Empty<OfficeMarkupDiagnostic>();
    }

    private static IReadOnlyList<OfficeMarkupDiagnostic> AddDiagram(
        PowerPointSlide slide,
        OfficeMarkupDiagramBlock diagram,
        LayoutCursor cursor,
        MarkupPowerPointExportOptions options,
        SlideCanvasMetrics metrics,
        OfficeMarkupStyleResolver styleResolver) {
        var box = ResolveBox(diagram.Placement, diagram.Attributes, cursor, Math.Min(2.4, cursor.RemainingHeight), metrics);
        if (ShouldAddVisualPanel(diagram.Attributes, defaultValue: true)) {
            AddVisualPanel(slide, box, metrics, "OfficeIMO Markup Diagram Panel");
        }

        if (OfficeMarkupMermaidRenderer.TryRenderPng(diagram, options, out var imagePath)) {
            try {
                AddImage(slide, imagePath, box, GetAttribute(diagram.Attributes, "fit"));
                if (!HasExplicitPlacement(diagram.Placement, diagram.Attributes)) {
                    cursor.Advance(box.Height);
                }

                return Array.Empty<OfficeMarkupDiagnostic>();
            } finally {
                TryDelete(imagePath);
            }
        }

        if (options.IncludeUnsupportedBlocksAsText) {
            var text = $"{diagram.Language} diagram\n{diagram.Content}";
            var textBox = slide.AddTextBox(text.Trim(),global::OfficeIMO.OfficeLength.Inches(box.Left),global::OfficeIMO.OfficeLength.Inches(box.Top),global::OfficeIMO.OfficeLength.Inches(box.Width),global::OfficeIMO.OfficeLength.Inches(box.Height));
            ApplyTextStyle(textBox, styleResolver.Resolve("caption"));
            if (!HasExplicitPlacement(diagram.Placement, diagram.Attributes)) {
                cursor.Advance(box.Height);
            }
        }
        return new[] { new OfficeMarkupDiagnostic(
            OfficeDiagnosticSeverity.Warning,
            options.IncludeUnsupportedBlocksAsText
                ? "Diagram image was not rendered; source text fallback is used."
                : "Diagram content is omitted because its image was not rendered.",
            diagram,
            options.IncludeUnsupportedBlocksAsText && !diagram.RenderAsImage
                ? OfficeConversionLossKind.Approximation
                : OfficeConversionLossKind.Omission) };
    }
}
