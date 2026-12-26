using AngleSharp.Dom;
using OfficeIMO.Html;
using OfficeIMO.Drawing;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.Html;

public static partial class HtmlPowerPointConverterExtensions {
    private static void ImportSemanticShapes(
        IElement section,
        HtmlSemanticSection? semanticSection,
        PptCore.PowerPointSlide slide,
        HtmlPowerPointExportOptions options,
        HtmlToPowerPointResult result,
        HtmlImportBudget budget) {
        var items = new List<PowerPointSemanticImportItem>();
        int fallbackOrder = 0;

        foreach (IElement element in section.Children) {
            if (IsElement(element, "p")) {
                items.Add(CreateSemanticImportItem(element, PowerPointSemanticImportKind.TextBox, fallbackOrder++));
            } else if (options.ImportTables && IsElement(element, "table")) {
                items.Add(CreateSemanticImportItem(element, PowerPointSemanticImportKind.Table, fallbackOrder++));
            }
        }

        if (options.IncludeImages) {
            foreach (IElement item in section.QuerySelectorAll("section.officeimo-images li")) {
                items.Add(CreateSemanticImportItem(item, PowerPointSemanticImportKind.Picture, fallbackOrder++));
            }
        }

        if (options.ImportChartInventory) {
            // A list inside an item holds the words of its chart.
            foreach (IElement item in section.QuerySelectorAll("section.officeimo-charts li").Where(item => item.ParentElement?.Closest("li, section.officeimo-charts") is not { LocalName: "li" })) {
                items.Add(CreateSemanticImportItem(item, PowerPointSemanticImportKind.Chart, fallbackOrder++));
            }
        }

        double contentTop = 48D;
        double pictureTop = 140D;
        double chartTop = 220D;
        HtmlSemanticBlock[] semanticTextBlocks = semanticSection?.Blocks
            .Where(block => block.Kind == HtmlSemanticBlockKind.Paragraph)
            .ToArray() ?? Array.Empty<HtmlSemanticBlock>();
        int semanticTextIndex = 0;
        foreach (PowerPointSemanticImportItem item in items.OrderBy(item => item.FallbackOrder)) {
            if (item.Kind != PowerPointSemanticImportKind.TextBox) continue;
            item.SemanticBlock = semanticTextIndex < semanticTextBlocks.Length
                ? semanticTextBlocks[semanticTextIndex]
                : null;
            semanticTextIndex++;
        }
        HtmlSemanticBlock[] semanticTableBlocks = semanticSection?.Blocks
            .Where(block => block.Kind == HtmlSemanticBlockKind.Table)
            .ToArray() ?? Array.Empty<HtmlSemanticBlock>();
        int semanticTableIndex = 0;
        foreach (PowerPointSemanticImportItem item in items.OrderBy(item => item.FallbackOrder)) {
            if (item.Kind != PowerPointSemanticImportKind.Table) continue;
            item.SemanticBlock = semanticTableIndex < semanticTableBlocks.Length
                ? semanticTableBlocks[semanticTableIndex]
                : null;
            semanticTableIndex++;
        }
        foreach (PowerPointSemanticImportItem item in items
            .OrderBy(item => item.LayerIndex ?? item.FallbackOrder)
            .ThenBy(item => item.FallbackOrder)) {
            switch (item.Kind) {
                case PowerPointSemanticImportKind.TextBox:
                    contentTop = ImportSemanticTextBox(item.Element, item.SemanticBlock, slide, contentTop, result, budget, options);
                    break;
                case PowerPointSemanticImportKind.Table:
                    contentTop = ImportTable(item.Element, slide, contentTop, result, budget, options, item.SemanticBlock);
                    break;
                case PowerPointSemanticImportKind.Picture:
                    ImportPicture(item.Element, slide, result, budget, options, ref pictureTop);
                    break;
                case PowerPointSemanticImportKind.Chart:
                    ImportChart(item.Element, slide, result, budget, ref chartTop);
                    break;
            }
        }
    }

    private static PowerPointSemanticImportItem CreateSemanticImportItem(
        IElement element,
        PowerPointSemanticImportKind kind,
        int fallbackOrder) =>
        new(element, kind, ReadOptionalIntAttribute(element, "data-officeimo-layer-index"), fallbackOrder);

    private static double ImportSemanticTextBox(
        IElement paragraph,
        HtmlSemanticBlock? semanticBlock,
        PptCore.PowerPointSlide slide,
        double fallbackTop,
        HtmlToPowerPointResult result,
        HtmlImportBudget budget,
        HtmlPowerPointExportOptions options) {
        string text = PreserveText(ReadTextWithBreaks(paragraph));
        return ImportTextBox(paragraph, text, slide, fallbackTop, result, budget, 48D, options, semanticBlock);
    }

    private static double ImportTextBox(
        IElement? source,
        string text,
        PptCore.PowerPointSlide slide,
        double fallbackTop,
        HtmlToPowerPointResult result,
        HtmlImportBudget budget,
        double fallbackHeight,
        HtmlPowerPointExportOptions options,
        HtmlSemanticBlock? semanticBlock = null,
        IReadOnlyList<HtmlSemanticRun>? semanticRuns = null) {
        if (text.Length == 0) {
            return fallbackTop;
        }

        if (!budget.IsMetadataWithinLimit(text, out string metadataLimit)) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticMetadataLimitExceeded,
                "A slide text block was omitted because it exceeded the shared field limit.",
                lossKind: OfficeConversionLossKind.Omission, detail: metadataLimit);
            return fallbackTop;
        }

        if (!budget.TryReserveShape(out string shapeLimit)) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.TargetLimitExceeded,
                "A slide text block was omitted because the shared shape limit was reached.",
                lossKind: OfficeConversionLossKind.Omission, detail: shapeLimit);
            return fallbackTop;
        }

        double left = 64D;
        double top = fallbackTop;
        double width = 620D;
        double height = fallbackHeight;
        if (source != null) {
            ReadSemanticShapeGeometry(source, left, top, width, height, budget, result,
                out left, out top, out width, out height);
        }
        PptCore.PowerPointTextBox textBox = slide.AddTextBox(text,global::OfficeIMO.OfficeLength.Points(left),global::OfficeIMO.OfficeLength.Points(top),global::OfficeIMO.OfficeLength.Points(width),global::OfficeIMO.OfficeLength.Points(height));
        if (semanticBlock?.Kind == HtmlSemanticBlockKind.List) {
            ApplySemanticList(textBox, semanticBlock, result,
                options.NormalizedHyperlinkUrlPolicy ?? options.HyperlinkUrlPolicy);
        } else if (source != null && TryApplyTargetSemanticRuns(textBox, source, options.HyperlinkUrlPolicy)) {
        } else if (semanticBlock != null && semanticBlock.Runs.Count > 0) {
            ApplySemanticRuns(textBox, semanticBlock.Runs,
                options.NormalizedHyperlinkUrlPolicy ?? options.HyperlinkUrlPolicy);
        } else if (semanticRuns?.Count > 0) {
            ApplySemanticRuns(textBox, semanticRuns,
                options.NormalizedHyperlinkUrlPolicy ?? options.HyperlinkUrlPolicy);
        }
        if (source != null) ApplyShapeTransforms(source, textBox, budget, result);
        result.TextBoxes++;
        return Math.Max(fallbackTop + 58D, top + height + 10D);
    }

    private static string ReadTextWithBreaks(IElement source) {
        var text = new StringBuilder();
        foreach (INode node in source.ChildNodes) {
            if (node is IElement element && IsElement(element, "br")) text.Append('\n');
            else text.Append(node.TextContent);
        }
        return text.ToString();
    }

    private static bool TryApplyTargetSemanticRuns(PptCore.PowerPointTextBox textBox, IElement source, HtmlUrlPolicy hyperlinkPolicy) {
        if (!TryReadTargetSemanticInlines(source, allowLegacyParagraphBreaks: true, out List<List<TargetSemanticInline>> paragraphs)) {
            return false;
        }

        string paragraphText = string.Join("\n", paragraphs.Select(items =>
            string.Concat(items.Where(item => !item.IsLineBreak).Select(item => item.Text))));
        textBox.Text = paragraphText;
        return ApplyTargetSemanticInlines(textBox.Paragraphs, paragraphs, hyperlinkPolicy);
    }

    private static bool TryApplyTargetSemanticRuns(PptCore.PowerPointTableCell cell, IElement source, HtmlUrlPolicy hyperlinkPolicy) {
        IElement[] inlineElements = source.Children
            .Where(element => IsElement(element, "span") || IsElement(element, "br"))
            .ToArray();
        if (inlineElements.Length == 0
            || inlineElements.Any(element => IsElement(element, "span")
                ? !string.Equals(element.GetAttribute("data-officeimo-powerpoint-run"), "true", StringComparison.OrdinalIgnoreCase)
                  && !string.Equals(element.GetAttribute("data-officeimo-powerpoint-field"), "true", StringComparison.OrdinalIgnoreCase)
                : !element.HasAttribute("data-officeimo-powerpoint-paragraph-break")
                  && !element.HasAttribute("data-officeimo-powerpoint-inline-break"))) {
            return false;
        }
        if (!TryReadTargetSemanticInlines(source, allowLegacyParagraphBreaks: false, out List<List<TargetSemanticInline>> paragraphs)) {
            return false;
        }

        cell.SetParagraphs(paragraphs.Select(items =>
            string.Concat(items.Where(item => !item.IsLineBreak).Select(item => item.Text))));
        return ApplyTargetSemanticInlines(cell.Paragraphs, paragraphs, hyperlinkPolicy);
    }

    private static bool TryReadTargetSemanticInlines(
        IElement source,
        bool allowLegacyParagraphBreaks,
        out List<List<TargetSemanticInline>> paragraphs) {
        paragraphs = new List<List<TargetSemanticInline>> { new List<TargetSemanticInline>() };
        bool hasExplicitBreakMarkers = source.Children.Any(element => IsElement(element, "br")
            && (element.HasAttribute("data-officeimo-powerpoint-paragraph-break")
                || element.HasAttribute("data-officeimo-powerpoint-inline-break")));
        bool legacyTargetBreaksAreParagraphs = allowLegacyParagraphBreaks && !hasExplicitBreakMarkers
            && string.Equals(source.GetAttribute("data-officeimo-layer-kind"), "text", StringComparison.OrdinalIgnoreCase)
            && source.Children.Where(element => !IsElement(element, "br")).All(element => IsElement(element, "span"));
        foreach (INode child in source.ChildNodes) {
            if (child is IElement element && IsElement(element, "br")) {
                bool paragraphBreak = bool.TryParse(
                    element.GetAttribute("data-officeimo-powerpoint-paragraph-break"), out bool marked) && marked;
                paragraphBreak |= legacyTargetBreaksAreParagraphs;
                if (paragraphBreak) paragraphs.Add(new List<TargetSemanticInline>());
                else paragraphs[paragraphs.Count - 1].Add(TargetSemanticInline.LineBreak());
            } else if (child is IElement span && IsElement(span, "span")) {
                // Ordinary HTML spans use the shared computed semantic runs below.
                // This path restores explicitly authored native run/field metadata.
                if (!string.Equals(span.GetAttribute("data-officeimo-powerpoint-run"), "true", StringComparison.OrdinalIgnoreCase)
                    && !string.Equals(span.GetAttribute("data-officeimo-powerpoint-field"), "true", StringComparison.OrdinalIgnoreCase)) {
                    return false;
                }
                paragraphs[paragraphs.Count - 1].Add(TargetSemanticInline.FromSpan(span));
            } else if (!string.IsNullOrEmpty(child.TextContent)) {
                return false;
            }
        }
        if (paragraphs.All(items => items.Count == 0)) return false;

        string projected = string.Join("\n", paragraphs.Select(items => string.Concat(items.Select(item => item.Text))));
        if (!string.Equals(projected, ReadTextWithBreaks(source), StringComparison.Ordinal)) return false;
        return true;
    }

    private static bool ApplyTargetSemanticInlines(
        IReadOnlyList<PptCore.PowerPointParagraph> targetParagraphs,
        IReadOnlyList<List<TargetSemanticInline>> paragraphs,
        HtmlUrlPolicy hyperlinkPolicy) {
        if (targetParagraphs.Count != paragraphs.Count) return false;
        int paragraphCount = paragraphs.Count;
        for (int paragraphIndex = 0; paragraphIndex < paragraphCount; paragraphIndex++) {
            IReadOnlyList<TargetSemanticInline> items = paragraphs[paragraphIndex];
            PptCore.PowerPointParagraph paragraph = targetParagraphs[paragraphIndex];
            paragraph.ClearInlineContent();
            foreach (TargetSemanticInline item in items) {
                if (item.IsLineBreak) {
                    paragraph.AddLineBreak();
                    continue;
                }
                IElement span = item.Span!;
                string fieldMarker = span.GetAttribute("data-officeimo-powerpoint-field") ?? string.Empty;
                string fieldType = span.GetAttribute("data-officeimo-powerpoint-field-type") ?? string.Empty;
                if (bool.TryParse(fieldMarker, out bool isField) && isField && !string.IsNullOrWhiteSpace(fieldType)) {
                    ApplyTargetSemanticRun(paragraph.AddField(fieldType, span.TextContent,
                        span.GetAttribute("data-officeimo-powerpoint-field-id")), span, hyperlinkPolicy);
                } else {
                    PptCore.PowerPointTextRun target = paragraph.AddText(span.TextContent);
                    ApplyTargetSemanticRun(target, span, hyperlinkPolicy);
                }
            }
        }
        return true;
    }

    private static void ApplyTargetSemanticRun(PptCore.PowerPointTextRun target, IElement source, HtmlUrlPolicy hyperlinkPolicy) {
        IReadOnlyDictionary<string, string> css = ParseTargetInlineStyle(source.GetAttribute("style"));
        target.Text = source.TextContent;
        target.Bold = TryGetTargetCss(css, "font-weight", out string weight)
            && (weight.Equals("bold", StringComparison.OrdinalIgnoreCase)
                || int.TryParse(weight, NumberStyles.Integer, CultureInfo.InvariantCulture, out int numericWeight) && numericWeight >= 600);
        target.Italic = TryGetTargetCss(css, "font-style", out string fontStyle)
            && (fontStyle.Equals("italic", StringComparison.OrdinalIgnoreCase) || fontStyle.Equals("oblique", StringComparison.OrdinalIgnoreCase));
        target.UnderlineStyle = ResolveTargetUnderline(source, css);
        target.StrikethroughStyle = ResolveTargetStrike(source, css);
        target.BaselinePercent = ResolveTargetBaseline(source, css);
        if (Enum.TryParse(source.GetAttribute("data-officeimo-powerpoint-capitalization"), true,
                out OfficeCapitalization capitalization)
            && Enum.IsDefined(typeof(OfficeCapitalization), capitalization)) {
            target.Capitalization = capitalization;
        } else if (TryGetTargetCss(css, "font-variant", out string variant)
                   && variant.IndexOf("small-caps", StringComparison.OrdinalIgnoreCase) >= 0) {
            target.Capitalization = OfficeCapitalization.SmallCaps;
        } else if (TryGetTargetCss(css, "text-transform", out string transform)
                   && transform.Equals("uppercase", StringComparison.OrdinalIgnoreCase)) {
            target.Capitalization = OfficeCapitalization.AllCaps;
        }
        string exactFontFamily = source.GetAttribute("data-officeimo-powerpoint-font-family") ?? string.Empty;
        if (!string.IsNullOrWhiteSpace(exactFontFamily)) target.FontFamily = exactFontFamily;
        else if (TryGetTargetCss(css, "font-family", out string family)) target.FontFamily = NormalizeSemanticFontName(family);
        if (TryParseSemanticPixels(TryGetTargetCss(css, "font-size", out string size) ? size : null, out double pixels)) {
            target.FontSize = global::OfficeIMO.OfficeLength.Points(Math.Max(1D, pixels * 0.75D));
        }
        if (TryGetTargetCss(css, "color", out string color)) {
            string normalized = NormalizeSemanticColor(color);
            if (global::OfficeIMO.OfficeColor.TryParse(normalized, OfficeColorSyntax.Hex, out global::OfficeIMO.OfficeColor parsedColor)) target.Color = parsedColor;
        }
        string language = source.GetAttribute("data-officeimo-powerpoint-language") ?? string.Empty;
        if (!string.IsNullOrWhiteSpace(language)) target.Language = language;
        string hyperlink = source.GetAttribute("data-officeimo-powerpoint-hyperlink") ?? string.Empty;
        string allowedHyperlink = HtmlUrlPolicyEvaluator.ResolveUrl(hyperlink, null, hyperlinkPolicy);
        if (!string.IsNullOrWhiteSpace(allowedHyperlink)
            && Uri.TryCreate(allowedHyperlink, UriKind.RelativeOrAbsolute, out Uri? targetUri)) {
            target.Hyperlink = targetUri;
            if (bool.TryParse(source.GetAttribute("data-officeimo-powerpoint-hyperlink-use-text-color"), out bool useTextColor)) {
                target.HyperlinkUsesTextColor = useTextColor;
            }
        }
    }

    private static OfficeIMO.OfficeTextDecorationStyle? ResolveTargetUnderline(IElement source, IReadOnlyDictionary<string, string> css) {
        if (Enum.TryParse(source.GetAttribute("data-officeimo-powerpoint-underline"), true,
                out OfficeIMO.OfficeTextDecorationStyle native)
            && Enum.IsDefined(typeof(OfficeIMO.OfficeTextDecorationStyle), native)) return native;
        if (!HasTargetDecoration(css, "underline")) return null;
        return TryGetTargetCss(css, "text-decoration-style", out string style) ? style.ToLowerInvariant() switch {
            "double" => OfficeIMO.OfficeTextDecorationStyle.Double,
            "dotted" => OfficeIMO.OfficeTextDecorationStyle.Dotted,
            "dashed" => OfficeIMO.OfficeTextDecorationStyle.Dashed,
            "wavy" => OfficeIMO.OfficeTextDecorationStyle.Wavy,
            _ => OfficeIMO.OfficeTextDecorationStyle.Single
        } : OfficeIMO.OfficeTextDecorationStyle.Single;
    }

    private static OfficeTextDecorationStyle? ResolveTargetStrike(IElement source, IReadOnlyDictionary<string, string> css) {
        if (Enum.TryParse(source.GetAttribute("data-officeimo-powerpoint-strike"), true,
                out OfficeTextDecorationStyle native)
            && native is OfficeTextDecorationStyle.None or OfficeTextDecorationStyle.Single or OfficeTextDecorationStyle.Double) return native;
        if (!HasTargetDecoration(css, "line-through")) return null;
        return TryGetTargetCss(css, "text-decoration-style", out string style)
               && style.Equals("double", StringComparison.OrdinalIgnoreCase)
            ? OfficeTextDecorationStyle.Double
            : OfficeTextDecorationStyle.Single;
    }

    private static double? ResolveTargetBaseline(IElement source, IReadOnlyDictionary<string, string> css) {
        if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(source.GetAttribute("data-officeimo-powerpoint-baseline-percent"), NumberStyles.Float, CultureInfo.InvariantCulture, out double native) && native >= -100D && native <= 100D) return native;
        if (!TryGetTargetCss(css, "vertical-align", out string vertical)) return null;
        if (vertical.Equals("super", StringComparison.OrdinalIgnoreCase)) return 30D;
        if (vertical.Equals("sub", StringComparison.OrdinalIgnoreCase)) return -25D;
        return null;
    }

    private static IReadOnlyDictionary<string, string> ParseTargetInlineStyle(string? value) {
        return HtmlRenderCssValues.ParseInlineStyleDeclarations(value);
    }

    private static bool TryGetTargetCss(IReadOnlyDictionary<string, string> css, string name, out string value) =>
        css.TryGetValue(name, out value!);

    private static bool HasTargetDecoration(IReadOnlyDictionary<string, string> css, string value) =>
        (TryGetTargetCss(css, "text-decoration-line", out string lines) || TryGetTargetCss(css, "text-decoration", out lines))
        && lines.Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries)
            .Any(item => item.Equals(value, StringComparison.OrdinalIgnoreCase));

    private static void ApplySemanticList(
        PptCore.PowerPointTextBox textBox,
        HtmlSemanticBlock list,
        HtmlToPowerPointResult result,
        HtmlUrlPolicy hyperlinkPolicy) {
        var items = new List<SemanticListItem>();
        AppendSemanticListItems(list, 0, items, result);
        if (items.Count == 0) return;
        // Further lines of an item are paragraphs of their own, indented like the item but without its marker.
        var lines = items.SelectMany(item => SplitSemanticLines(item.Block.Runs)
            .Select((runs, line) => (Item: item, Runs: runs, StartsItem: line == 0))).ToList();
        textBox.Text = string.Join("\n", lines.Select(line => GetSemanticText(line.Runs)));
        IReadOnlyList<PptCore.PowerPointParagraph> paragraphs = textBox.Paragraphs;
        for (int index = 0; index < Math.Min(lines.Count, paragraphs.Count); index++) {
            SemanticListItem item = lines[index].Item;
            PptCore.PowerPointParagraph paragraph = paragraphs[index];
            if (!lines[index].StartsItem) {
                paragraph.Level = Math.Min(8, item.Level);
                ApplySemanticRuns(paragraph, lines[index].Runs, hyperlinkPolicy);
                continue;
            }
            if (item.Ordered) {
                if (item.ShouldRestart) {
                    paragraph.Numbered(item.Ordinal ?? 1);
                } else {
                    paragraph.Numbered(PptCore.PowerPointNumberingScheme.ArabicPeriod);
                }
            } else {
                paragraph.Bullet();
            }
            paragraph.Level = Math.Min(8, item.Level);
            ApplySemanticRuns(paragraph, lines[index].Runs, hyperlinkPolicy);
        }
    }

    private static string GetSemanticText(IEnumerable<HtmlSemanticRun> runs) => string.Concat(runs.Select(run => run.Text));

    private static List<List<HtmlSemanticRun>> SplitSemanticLines(IReadOnlyList<HtmlSemanticRun> runs) {
        var lines = new List<List<HtmlSemanticRun>> { new() };
        foreach (HtmlSemanticRun run in runs) {
            if (run.IsLineBreak) {
                lines.Add(new());
                continue;
            }
            string[] parts = run.Text.Replace("\r\n", "\n").Split('\n');
            for (int index = 0; index < parts.Length; index++) {
                if (index > 0) lines.Add(new());
                if (parts[index].Length > 0) lines[lines.Count - 1].Add(parts.Length == 1 ? run : run.WithText(parts[index]));
            }
        }
        return lines;
    }

    private static void AppendSemanticListItems(
        HtmlSemanticBlock list,
        int level,
        ICollection<SemanticListItem> result,
        HtmlToPowerPointResult conversionResult) {
        int? previousOrdinal = null;
        foreach (HtmlSemanticBlock item in list.Children) {
            int? ordinal = list.Ordered
                ? NormalizePowerPointListOrdinal(item.ListItem?.Ordinal ?? 1, conversionResult)
                : null;
            bool shouldRestart = list.Ordered && (!previousOrdinal.HasValue
                || item.ListItem?.ExplicitOrdinal.HasValue == true
                || list.List?.IsReversed == true
                || (long)ordinal.GetValueOrDefault() != (long)previousOrdinal.Value + 1L);
            result.Add(new SemanticListItem(item, list.Ordered, ordinal, shouldRestart, level));
            previousOrdinal = ordinal;
            foreach (HtmlSemanticBlock nested in item.Children.Where(child => child.Kind == HtmlSemanticBlockKind.List)) {
                AppendSemanticListItems(nested, level + 1, result, conversionResult);
            }
        }
    }

    private static int NormalizePowerPointListOrdinal(int ordinal, HtmlToPowerPointResult result) {
        const int minimum = 1;
        const int maximum = 32767;
        int normalized = Math.Max(minimum, Math.Min(maximum, ordinal));
        if (normalized != ordinal) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.ContentApproximated,
                "An HTML list ordinal outside PowerPoint's supported range was clamped to "
                + normalized.ToString(CultureInfo.InvariantCulture) + ".",
                lossKind: OfficeConversionLossKind.Approximation,
                source: "list ordinal",
                detail: "Ordinal=" + ordinal.ToString(CultureInfo.InvariantCulture) + "; Supported=1..32767");
        }
        return normalized;
    }

    private static void ApplySemanticRuns(PptCore.PowerPointParagraph paragraph, IReadOnlyList<HtmlSemanticRun> runs,
        HtmlUrlPolicy hyperlinkPolicy) {
        if (runs.Count == 0) return;
        paragraph.Text = string.Concat(runs.Select(run => run.Text));
        IReadOnlyList<PptCore.PowerPointTextRun> targetRuns = paragraph.Runs;
        PptCore.PowerPointTextRun first = targetRuns[0];
        ApplySemanticRun(first, runs[0], hyperlinkPolicy);
        for (int index = 1; index < runs.Count; index++) {
            HtmlSemanticRun source = runs[index];
            PptCore.PowerPointTextRun target = paragraph.AddText(source.Text);
            ApplySemanticRun(target, source, hyperlinkPolicy);
        }
    }

    private static void ApplySemanticRun(
        PptCore.PowerPointTextRun target,
        HtmlSemanticRun source,
        HtmlUrlPolicy hyperlinkPolicy,
        bool preserveTargetText = false) {
        if (!preserveTargetText) target.Text = source.Text;
        target.Bold = source.Bold;
        target.Italic = source.Italic;
        target.UnderlineStyle = ResolvePowerPointUnderline(source);
        target.StrikethroughStyle = ResolvePowerPointStrike(source);
        target.BaselinePercent = ResolvePowerPointBaseline(source);
        if (source.DataAttributes.TryGetValue("data-officeimo-powerpoint-capitalization", out string? exactCapitalization)
            && Enum.TryParse(exactCapitalization, ignoreCase: true, out OfficeCapitalization capitalization)
            && Enum.IsDefined(typeof(OfficeCapitalization), capitalization)) {
            target.Capitalization = capitalization;
        } else {
            string fontVariant = source.Style?.GetValue("font-variant") ?? string.Empty;
            string textTransform = source.Style?.GetValue("text-transform") ?? string.Empty;
            if (fontVariant.IndexOf("small-caps", StringComparison.OrdinalIgnoreCase) >= 0) {
                target.Capitalization = OfficeCapitalization.SmallCaps;
            } else if (string.Equals(textTransform.Trim(), "uppercase", StringComparison.OrdinalIgnoreCase)) {
                target.Capitalization = OfficeCapitalization.AllCaps;
            }
        }
        string color = NormalizeSemanticColor(source.Style?.GetValue("color"));
        if (global::OfficeIMO.OfficeColor.TryParse(color, OfficeColorSyntax.Hex, out global::OfficeIMO.OfficeColor parsedColor)) target.Color = parsedColor;
        string fontName = NormalizeSemanticFontName(source.Style?.GetValue("font-family"));
        if (fontName.Length > 0) target.FontFamily = fontName;
        if (TryParseSemanticPixels(source.Style?.GetValue("font-size"), out double pixels)) {
            target.FontSize = global::OfficeIMO.OfficeLength.Points(Math.Max(1D, pixels * 0.75D));
        }
        string resolvedHyperlink = HtmlUrlPolicyEvaluator.ResolveUrl(source.Hyperlink, null, hyperlinkPolicy);
        if (!string.IsNullOrWhiteSpace(resolvedHyperlink)
            && Uri.TryCreate(resolvedHyperlink, UriKind.RelativeOrAbsolute, out Uri? hyperlink)) {
            target.Hyperlink = hyperlink;
            if (source.DataAttributes.TryGetValue("data-officeimo-powerpoint-hyperlink-use-text-color", out string? colorPolicy)
                && bool.TryParse(colorPolicy, out bool useTextColor)) {
                target.HyperlinkUsesTextColor = useTextColor;
            }
        }
    }

    private static void ApplySemanticRuns(PptCore.PowerPointTextBox textBox, IReadOnlyList<HtmlSemanticRun> runs,
        HtmlUrlPolicy hyperlinkPolicy) {
        if (runs.Count == 1) {
            foreach (PptCore.PowerPointParagraph paragraph in textBox.Paragraphs) {
                foreach (PptCore.PowerPointTextRun run in paragraph.Runs) {
                    ApplySemanticRun(run, runs[0], hyperlinkPolicy, preserveTargetText: true);
                }
            }
            return;
        }

        List<List<HtmlSemanticRun>> paragraphRuns = SplitSemanticLines(runs);
        IReadOnlyList<PptCore.PowerPointParagraph> targetParagraphs = textBox.Paragraphs;
        if (targetParagraphs.Count != paragraphRuns.Count) {
            textBox.Text = string.Join("\n", paragraphRuns.Select(items => GetSemanticText(items)));
            targetParagraphs = textBox.Paragraphs;
        }
        if (targetParagraphs.Count != paragraphRuns.Count) return;
        for (int index = 0; index < Math.Min(targetParagraphs.Count, paragraphRuns.Count); index++) {
            ApplySemanticRuns(targetParagraphs[index], paragraphRuns[index], hyperlinkPolicy);
        }
    }

    private static OfficeIMO.OfficeTextDecorationStyle? ResolvePowerPointUnderline(HtmlSemanticRun source) {
        if (source.DataAttributes.TryGetValue("data-officeimo-powerpoint-underline", out string? exact)
            && Enum.TryParse(exact, ignoreCase: true, out OfficeIMO.OfficeTextDecorationStyle native)
            && Enum.IsDefined(typeof(OfficeIMO.OfficeTextDecorationStyle), native)) return native;
        return source.UnderlineStyle switch {
            OfficeTextDecorationStyle.None => null,
            OfficeTextDecorationStyle.Double => OfficeIMO.OfficeTextDecorationStyle.Double,
            OfficeTextDecorationStyle.Dotted => OfficeIMO.OfficeTextDecorationStyle.Dotted,
            OfficeTextDecorationStyle.Dashed => OfficeIMO.OfficeTextDecorationStyle.Dashed,
            OfficeTextDecorationStyle.Wavy => OfficeIMO.OfficeTextDecorationStyle.Wavy,
            OfficeTextDecorationStyle.Words => OfficeIMO.OfficeTextDecorationStyle.Words,
            OfficeTextDecorationStyle.Thick => OfficeIMO.OfficeTextDecorationStyle.Thick,
            OfficeTextDecorationStyle.DottedHeavy => OfficeIMO.OfficeTextDecorationStyle.DottedHeavy,
            OfficeTextDecorationStyle.DashedHeavy => OfficeIMO.OfficeTextDecorationStyle.DashedHeavy,
            OfficeTextDecorationStyle.DashedLong => OfficeIMO.OfficeTextDecorationStyle.DashedLong,
            OfficeTextDecorationStyle.DashedLongHeavy => OfficeIMO.OfficeTextDecorationStyle.DashedLongHeavy,
            OfficeTextDecorationStyle.DotDash => OfficeIMO.OfficeTextDecorationStyle.DotDash,
            OfficeTextDecorationStyle.DotDashHeavy => OfficeIMO.OfficeTextDecorationStyle.DotDashHeavy,
            OfficeTextDecorationStyle.DotDotDash => OfficeIMO.OfficeTextDecorationStyle.DotDotDash,
            OfficeTextDecorationStyle.DotDotDashHeavy => OfficeIMO.OfficeTextDecorationStyle.DotDotDashHeavy,
            OfficeTextDecorationStyle.WavyHeavy => OfficeIMO.OfficeTextDecorationStyle.WavyHeavy,
            OfficeTextDecorationStyle.WavyDouble => OfficeIMO.OfficeTextDecorationStyle.WavyDouble,
            _ => OfficeIMO.OfficeTextDecorationStyle.Single
        };
    }

    private static OfficeTextDecorationStyle? ResolvePowerPointStrike(HtmlSemanticRun source) {
        if (source.DataAttributes.TryGetValue("data-officeimo-powerpoint-strike", out string? exact)
            && Enum.TryParse(exact, ignoreCase: true, out OfficeTextDecorationStyle native)
            && native is OfficeTextDecorationStyle.None or OfficeTextDecorationStyle.Single or OfficeTextDecorationStyle.Double) return native;
        return source.StrikethroughStyle switch {
            OfficeTextDecorationStyle.None => null,
            OfficeTextDecorationStyle.Double => OfficeTextDecorationStyle.Double,
            _ => OfficeTextDecorationStyle.Single
        };
    }

    private static double? ResolvePowerPointBaseline(HtmlSemanticRun source) {
        if (source.DataAttributes.TryGetValue("data-officeimo-powerpoint-baseline-percent", out string? exact)
            && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(exact, NumberStyles.Float, CultureInfo.InvariantCulture, out double native)
            && native >= -100D && native <= 100D) return native;
        return source.Baseline switch {
            OfficeTextBaseline.Superscript => 30D,
            OfficeTextBaseline.Subscript => -25D,
            _ => (double?)null
        };
    }

    private static string NormalizeSemanticColor(string? value) {
        string color = (value ?? string.Empty).Trim();
        if (color.Length == 7 && color[0] == '#') return color.Substring(1).ToUpperInvariant();
        if (color.Length == 4 && color[0] == '#') {
            return string.Concat(char.ToUpperInvariant(color[1]), char.ToUpperInvariant(color[1]),
                char.ToUpperInvariant(color[2]), char.ToUpperInvariant(color[2]),
                char.ToUpperInvariant(color[3]), char.ToUpperInvariant(color[3]));
        }
        return string.Empty;
    }

    private static string NormalizeSemanticFontName(string? value) {
        string source = (value ?? string.Empty).Trim();
        if (source.Length == 0) return string.Empty;
        char quote = source[0] is '\'' or '"' ? source[0] : '\0';
        var result = new StringBuilder(source.Length);
        for (int index = quote == '\0' ? 0 : 1; index < source.Length; index++) {
            char character = source[index];
            if (quote != '\0' && character == quote) break;
            if (quote == '\0' && character == ',') break;
            if (character == '\\' && index + 1 < source.Length) {
                result.Append(source[++index]);
            } else {
                result.Append(character);
            }
        }
        return result.ToString().Trim();
    }

    private static bool TryParseSemanticPixels(string? value, out double pixels) {
        pixels = 0D;
        string text = (value ?? string.Empty).Trim();
        bool points = text.EndsWith("pt", StringComparison.OrdinalIgnoreCase);
        if (!points && !text.EndsWith("px", StringComparison.OrdinalIgnoreCase)) return false;
        if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text.Substring(0, text.Length - 2), NumberStyles.Float, CultureInfo.InvariantCulture, out pixels) || pixels <= 0D) return false;
        if (points) pixels /= 0.75D;
        return true;
    }

    private sealed class SemanticListItem {
        internal SemanticListItem(HtmlSemanticBlock block, bool ordered, int? ordinal, bool shouldRestart, int level) {
            Block = block;
            Ordered = ordered;
            Ordinal = ordinal;
            ShouldRestart = shouldRestart;
            Level = level;
        }
        internal HtmlSemanticBlock Block { get; }
        internal bool Ordered { get; }
        internal int? Ordinal { get; }
        internal bool ShouldRestart { get; }
        internal int Level { get; }
    }

    private sealed class TargetSemanticInline {
        private TargetSemanticInline(IElement? span, bool isLineBreak) {
            Span = span;
            IsLineBreak = isLineBreak;
        }

        internal IElement? Span { get; }
        internal bool IsLineBreak { get; }
        internal string Text => IsLineBreak ? "\n" : Span?.TextContent ?? string.Empty;
        internal static TargetSemanticInline FromSpan(IElement span) => new(span, false);
        internal static TargetSemanticInline LineBreak() => new(null, true);
    }

    private static void ReadSemanticShapeGeometry(
        IElement element,
        double fallbackLeft,
        double fallbackTop,
        double fallbackWidth,
        double fallbackHeight,
        HtmlImportBudget budget,
        HtmlToPowerPointResult result,
        out double left,
        out double top,
        out double width,
        out double height) {
        left = NormalizeGeometry(ReadOptionalDoubleAttribute(element, "data-officeimo-left") ?? fallbackLeft, fallbackLeft, -budget.Limits.MaxAbsoluteGeometry, budget, result, "shape left");
        top = NormalizeGeometry(ReadOptionalDoubleAttribute(element, "data-officeimo-top") ?? fallbackTop, fallbackTop, -budget.Limits.MaxAbsoluteGeometry, budget, result, "shape top");
        width = NormalizeGeometry(ReadOptionalDoubleAttribute(element, "data-officeimo-width") ?? fallbackWidth, fallbackWidth, 1D, budget, result, "shape width");
        height = NormalizeGeometry(ReadOptionalDoubleAttribute(element, "data-officeimo-height") ?? fallbackHeight, fallbackHeight, 1D, budget, result, "shape height");
    }

    private sealed class PowerPointSemanticImportItem {
        internal PowerPointSemanticImportItem(
            IElement element,
            PowerPointSemanticImportKind kind,
            int? layerIndex,
            int fallbackOrder) {
            Element = element;
            Kind = kind;
            LayerIndex = layerIndex;
            FallbackOrder = fallbackOrder;
        }

        internal IElement Element { get; }

        internal PowerPointSemanticImportKind Kind { get; }

        internal int? LayerIndex { get; }

        internal int FallbackOrder { get; }

        internal HtmlSemanticBlock? SemanticBlock { get; set; }
    }

    private enum PowerPointSemanticImportKind {
        TextBox,
        Table,
        Picture,
        Chart
    }
}
