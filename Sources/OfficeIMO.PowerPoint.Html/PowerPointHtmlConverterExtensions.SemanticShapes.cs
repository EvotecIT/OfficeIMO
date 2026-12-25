using OfficeIMO.Html;
using OfficeIMO.OpenXml.Internal;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.Html;

public static partial class PowerPointHtmlConverterExtensions {
    private static void AppendSemanticShapes(StringBuilder body, PptCore.PowerPointSlide slide, PowerPointHtmlExportOptions options, IList<HtmlDiagnostic> diagnostics) {
        foreach (PptCore.PowerPointShape shape in slide.EnumerateShownShapes(options.IncludeHiddenShapes)) {
            if (shape is PptCore.PowerPointTextBox textBox) {
                IReadOnlyList<PptCore.PowerPointParagraph> paragraphs = textBox.Paragraphs;
                if (paragraphs.All(paragraph => paragraph.ShownInlineNodes.All(node => string.IsNullOrEmpty(node.Text)))) {
                    continue;
                }

                body.Append("<p");
                AppendSemanticShapeAttributes(body, textBox, "text");
                body.Append('>');
                AppendSemanticParagraphContent(body, paragraphs, textBox.TextListStyleElement, textBox.TextMasterStyleElement);
                body.Append("</p>");
            } else if (shape is PptCore.PowerPointTable table && options.IncludeTables) {
                AppendTable(body, table, includeShapeMetadata: true, diagnostics);
            }
        }
    }

    private static void AppendSemanticParagraphContent(
        StringBuilder body,
        IReadOnlyList<PptCore.PowerPointParagraph> paragraphs,
        OfficeXmlNode listStyle,
        OfficeXmlNode masterTextStyle,
        IReadOnlyList<OfficeXmlNode>? tableTextStyles = null) {
        for (int paragraphIndex = 0; paragraphIndex < paragraphs.Count; paragraphIndex++) {
            PptCore.PowerPointParagraph paragraph = paragraphs[paragraphIndex];
            if (paragraphIndex > 0) body.Append("<br data-officeimo-powerpoint-paragraph-break=\"true\">");
            foreach (PptCore.PowerPointParagraphInline node in paragraph.ShownInlineNodes) {
                if (node.Kind == PptCore.PowerPointParagraphInlineKind.Run && node.Run != null) {
                    foreach (PptCore.PowerPointEffectiveTextSegment segment in PptCore.PowerPointEffectiveRunStyleResolver.ResolveSegments(
                                 node.Run, paragraph, listStyle, masterTextStyle, tableTextStyles)) {
                        AppendSemanticTextRun(body, node.Run, segment.Style, segment.Text);
                    }
                } else if (node.IsEquation) {
                    body.Append("<span data-officeimo-powerpoint-run=\"true\"");
                    PptCore.PowerPointEffectiveRunStyle style = PptCore.PowerPointEffectiveRunStyleResolver.ResolveEquation(
                        paragraph, listStyle, masterTextStyle, tableTextStyles);
                    AppendSemanticTextStyleAttributes(body, null, style);
                    body.Append('>');
                    AppendSemanticTextRunContent(body, null, style, node.Text);
                    body.Append("</span>");
                } else if (node.Kind == PptCore.PowerPointParagraphInlineKind.LineBreak) {
                    body.Append("<br data-officeimo-powerpoint-inline-break=\"true\">");
                } else if (node.Kind == PptCore.PowerPointParagraphInlineKind.Field) {
                    body.Append("<span data-officeimo-powerpoint-field=\"true\"");
                    if (!string.IsNullOrWhiteSpace(node.FieldId)) {
                        body.Append(" data-officeimo-powerpoint-field-id=\"")
                            .Append(OfficeHtmlText.EscapeAttribute(node.FieldId!))
                            .Append('"');
                    }
                    if (!string.IsNullOrWhiteSpace(node.FieldType)) {
                        body.Append(" data-officeimo-powerpoint-field-type=\"")
                            .Append(OfficeHtmlText.EscapeAttribute(node.FieldType!))
                            .Append('"');
                    }
                    PptCore.PowerPointEffectiveRunStyle effective = default;
                    if (node.Run != null) {
                        effective = PptCore.PowerPointEffectiveRunStyleResolver.Resolve(
                            node.Run, paragraph, listStyle, masterTextStyle, tableTextStyles);
                        AppendSemanticTextStyleAttributes(body, node.Run, effective);
                    }
                    body.Append('>');
                    if (node.Run != null) AppendSemanticTextRunContent(body, node.Run, effective);
                    else body.Append(OfficeHtmlText.Escape(node.Text));
                    body.Append("</span>");
                }
            }
        }
    }

    private static bool RequiresSemanticTableCellContent(
        PptCore.PowerPointTableCell cell,
        IReadOnlyList<OfficeXmlNode> tableTextStyles) {
        IReadOnlyList<PptCore.PowerPointParagraph> paragraphs = cell.Paragraphs;
        if (paragraphs.Count != 1) return true;
        IReadOnlyList<PptCore.PowerPointParagraphInline> nodes = paragraphs[0].ShownInlineNodes;
        if (nodes.Count != 1 || nodes[0].Kind != PptCore.PowerPointParagraphInlineKind.Run || nodes[0].Run == null) {
            return true;
        }

        PptCore.PowerPointTextRun run = nodes[0].Run!;
        PptCore.PowerPointEffectiveRunStyle effective = PptCore.PowerPointEffectiveRunStyleResolver.Resolve(
            run, paragraphs[0], cell.TextListStyleElement, cell.TextMasterStyleElement, tableTextStyles);
        return effective.Bold == true || effective.Italic == true
            || effective.UnderlineStyle is { } underline && underline != PptCore.PowerPointUnderlineStyle.None
            || effective.StrikeStyle is { } strike && strike != OfficeTextDecorationStyle.None
            || effective.Capitalization is { } capitalization && capitalization != OfficeCapitalization.None
            || effective.BaselinePercent.HasValue
            || effective.FontSizePoints.HasValue || !string.IsNullOrWhiteSpace(effective.FontName)
            || !string.IsNullOrWhiteSpace(effective.Color)
            || !string.IsNullOrWhiteSpace(effective.Language)
               && !string.Equals(effective.Language, PptCore.PowerPointTableTextDefaults.Language, StringComparison.OrdinalIgnoreCase)
            || run.Hyperlink != null;
    }

    private static void AppendSemanticTextRun(
        StringBuilder body,
        PptCore.PowerPointTextRun run,
        PptCore.PowerPointEffectiveRunStyle effective,
        string? text = null) {
        body.Append("<span data-officeimo-powerpoint-run=\"true\"");
        AppendSemanticTextStyleAttributes(body, run, effective);
        body.Append('>');
        AppendSemanticTextRunContent(body, run, effective, text);
        body.Append("</span>");
    }

    private static void AppendSemanticTextStyleAttributes(
        StringBuilder body,
        PptCore.PowerPointTextRun? run,
        PptCore.PowerPointEffectiveRunStyle effective) {
        var css = new StringBuilder();
        AppendCss(css, "font-weight", effective.Bold == true ? "700" : null);
        AppendCss(css, "font-style", effective.Italic == true ? "italic" : null);
        AppendCss(css, "font-family", !string.IsNullOrWhiteSpace(effective.FontName)
            ? OfficeHtmlText.CssFontFamily(effective.FontName!) : null);
        AppendCss(css, "font-size", effective.FontSizePoints.HasValue
            ? effective.FontSizePoints.Value.ToString("0.###", CultureInfo.InvariantCulture) + "pt" : null);
        AppendCss(css, "color", !string.IsNullOrWhiteSpace(effective.Color) ? "#" + effective.Color!.TrimStart('#') : null);
        AppendCss(css, "vertical-align", effective.BaselinePercent switch {
            > 0D => "super",
            < 0D => "sub",
            _ => null
        });
        AppendCss(css, "font-variant", effective.Capitalization == OfficeCapitalization.SmallCaps ? "small-caps" : null);
        AppendCss(css, "text-transform", effective.Capitalization == OfficeCapitalization.AllCaps ? "uppercase" : null);

        if (css.Length > 0) {
            body.Append(" style=\"")
                .Append(OfficeHtmlText.EscapeAttribute(css.ToString()))
                .Append('"');
        }
        if (effective.UnderlineStyle.HasValue) {
            body.Append(" data-officeimo-powerpoint-underline=\"")
                .Append(OfficeHtmlText.EscapeAttribute(effective.UnderlineStyle.Value.ToString()))
                .Append('"');
        }
        if (effective.StrikeStyle.HasValue) {
            body.Append(" data-officeimo-powerpoint-strike=\"")
                .Append(OfficeHtmlText.EscapeAttribute(effective.StrikeStyle.Value.ToString()))
                .Append('"');
        }
        if (effective.Capitalization.HasValue) {
            body.Append(" data-officeimo-powerpoint-capitalization=\"")
                .Append(OfficeHtmlText.EscapeAttribute(effective.Capitalization.Value.ToString()))
                .Append('"');
        }
        if (effective.BaselinePercent.HasValue) {
            body.Append(" data-officeimo-powerpoint-baseline-percent=\"")
                .Append(effective.BaselinePercent.Value.ToString("0.###", CultureInfo.InvariantCulture))
                .Append('"');
        }
        if (!string.IsNullOrWhiteSpace(effective.FontName)) {
            body.Append(" data-officeimo-powerpoint-font-family=\"")
                .Append(OfficeHtmlText.EscapeAttribute(effective.FontName!))
                .Append('"');
        }
        if (!string.IsNullOrWhiteSpace(effective.Language)) {
            body.Append(" data-officeimo-powerpoint-language=\"")
                .Append(OfficeHtmlText.EscapeAttribute(effective.Language!))
                .Append('"');
        }
        if (run?.Hyperlink != null) {
            body.Append(" data-officeimo-powerpoint-hyperlink=\"")
                .Append(OfficeHtmlText.EscapeAttribute(run.Hyperlink.ToString()))
                .Append('"');
            body.Append(" data-officeimo-powerpoint-hyperlink-use-text-color=\"")
                .Append(run.HyperlinkUsesTextColor ? "true" : "false").Append('"');
        }
    }

    private static void AppendSemanticTextRunContent(
        StringBuilder body,
        PptCore.PowerPointTextRun? run,
        PptCore.PowerPointEffectiveRunStyle effective,
        string? text = null) {
        string hyperlink = HtmlUrlPolicyEvaluator.ResolveUrl(
            run?.Hyperlink?.ToString(),
            null,
            HtmlUrlPolicy.CreateHyperlinkProfile());
        if (hyperlink.Length > 0) {
            body.Append("<a href=\"")
                .Append(OfficeHtmlText.EscapeAttribute(hyperlink))
                .Append("\">");
        }
        AppendPowerPointDecorationStart(body, "underline", GetPowerPointUnderlineCssStyle(effective.UnderlineStyle?.ToOfficeStyle()));
        AppendPowerPointDecorationStart(body, "line-through", GetPowerPointStrikeCssStyle(effective.StrikeStyle));
        body.Append(OfficeHtmlText.Escape(text ?? run?.Text ?? string.Empty));
        AppendPowerPointDecorationEnd(body, effective.StrikeStyle.HasValue && effective.StrikeStyle.Value != OfficeTextDecorationStyle.None);
        AppendPowerPointDecorationEnd(body, effective.UnderlineStyle.HasValue && effective.UnderlineStyle.Value != PptCore.PowerPointUnderlineStyle.None);
        if (hyperlink.Length > 0) body.Append("</a>");
    }

    private static string? GetPowerPointUnderlineCssStyle(OfficeIMO.OfficeTextDecorationStyle? underline) => underline switch {
            OfficeIMO.OfficeTextDecorationStyle.Double or OfficeIMO.OfficeTextDecorationStyle.WavyDouble => "double",
            OfficeIMO.OfficeTextDecorationStyle.Dotted or OfficeIMO.OfficeTextDecorationStyle.DottedHeavy => "dotted",
            OfficeIMO.OfficeTextDecorationStyle.Dashed or OfficeIMO.OfficeTextDecorationStyle.DashedHeavy or
                OfficeIMO.OfficeTextDecorationStyle.DashedLong or OfficeIMO.OfficeTextDecorationStyle.DashedLongHeavy or
                OfficeIMO.OfficeTextDecorationStyle.DotDash or OfficeIMO.OfficeTextDecorationStyle.DotDashHeavy or
                OfficeIMO.OfficeTextDecorationStyle.DotDotDash or OfficeIMO.OfficeTextDecorationStyle.DotDotDashHeavy => "dashed",
            OfficeIMO.OfficeTextDecorationStyle.Wavy or OfficeIMO.OfficeTextDecorationStyle.WavyHeavy => "wavy",
            OfficeIMO.OfficeTextDecorationStyle.None or null => null,
            _ => "solid"
        };

    private static string? GetPowerPointStrikeCssStyle(OfficeTextDecorationStyle? strike) => strike switch {
        OfficeTextDecorationStyle.Double => "double",
        OfficeTextDecorationStyle.Single => "solid",
        _ => null
    };

    private static void AppendPowerPointDecorationStart(StringBuilder body, string line, string? style) {
        if (style == null) return;
        body.Append("<span style=\"text-decoration-line:")
            .Append(line)
            .Append(";text-decoration-style:")
            .Append(style)
            .Append("\">");
    }

    private static void AppendPowerPointDecorationEnd(StringBuilder body, bool enabled) {
        if (enabled) body.Append("</span>");
    }

    private static void AppendCss(StringBuilder css, string name, string? value) {
        if (string.IsNullOrWhiteSpace(value)) return;
        if (css.Length > 0) css.Append(';');
        css.Append(name).Append(':').Append(value);
    }

    // The frame of a shape on the slide in points; a shape in a group stores it in the coordinates of the group.
    private static (double Left, double Top, double Width, double Height, double Rotation, bool HorizontalFlip, bool VerticalFlip)
        GetSlidePlacement(PptCore.PowerPointShape shape) =>
        shape.IsNestedOnSlide && PptCore.PowerPointGroupGeometry.TryGetSlideFrame(shape, out var frame)
            ? frame
            : (shape.Left.ToPoints(), shape.Top.ToPoints(), shape.Width.ToPoints(), shape.Height.ToPoints(),
                shape.Rotation ?? 0D, shape.HorizontalFlip == true, shape.VerticalFlip == true);

    private static void AppendPlacementAttributes(StringBuilder body, PptCore.PowerPointShape shape, (double Left, double Top, double Width, double Height,
        double Rotation, bool HorizontalFlip, bool VerticalFlip) placement) {
        AppendDataAttribute(body, "data-officeimo-left", placement.Left, omitWhenZero: false);
        AppendDataAttribute(body, "data-officeimo-top", placement.Top, omitWhenZero: false);
        AppendDataAttribute(body, "data-officeimo-width", placement.Width, omitWhenZero: false);
        AppendDataAttribute(body, "data-officeimo-height", placement.Height, omitWhenZero: false);
        AppendDataAttribute(body, "data-officeimo-rotation", placement.Rotation);
        AppendDataAttribute(body, "data-officeimo-flip-horizontal", placement.HorizontalFlip);
        AppendDataAttribute(body, "data-officeimo-flip-vertical", placement.VerticalFlip);
        AppendDataAttribute(body, "data-officeimo-hidden", shape.IsHiddenOnSlide);
    }

    private static void AppendSemanticShapeAttributes(StringBuilder body, PptCore.PowerPointShape shape, string kind) {
        body.Append(" data-officeimo-layer-kind=\"")
            .Append(kind)
            .Append("\" data-officeimo-layer-index=\"")
            .Append(shape.SlideLayerIndex.ToString(CultureInfo.InvariantCulture))
            .Append('"');
        AppendPlacementAttributes(body, shape, GetSlidePlacement(shape));
    }
}
