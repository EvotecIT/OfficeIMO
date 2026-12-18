using System.Diagnostics;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.Markup.PowerPoint;

internal sealed partial class OfficeMarkupPowerPointExporter {
    private static bool ShouldRenderSlideTitle(OfficeMarkupSlideBlock slideBlock) {
        if (slideBlock == null || string.IsNullOrWhiteSpace(slideBlock.Title)) {
            return false;
        }

        // Blank slides are explicit-placement canvases; keep the semantic title in the AST
        // without drawing an extra title that collides with authored textboxes/charts.
        return !string.Equals(Normalize(slideBlock.Layout ?? string.Empty), "blank", StringComparison.Ordinal);
    }

    private static bool ShouldUseDesignerCanvas(OfficeMarkupSlideBlock slideBlock) {
        if (slideBlock == null || HasExplicitBackground(slideBlock)) {
            return false;
        }

        var layout = Normalize(slideBlock.Layout ?? string.Empty);
        return layout.Length == 0
            || layout == "titleandcontent"
            || layout == "content"
            || layout == "twocolumns";
    }

    private static PowerPointDeckDesign CreateDeckDesign(OfficeMarkupDocument document, OfficeTheme? theme) {
        var accent = ToPowerPointColor(GetMetadata(document, "accent")
            ?? GetMetadata(document, "accent-color")
            ?? GetMetadata(document, "brand-color")
            ?? DefaultAccentForTheme(GetMetadata(document, "theme")))
            ?? "2563EB";
        var seed = GetMetadata(document, "title")
            ?? GetMetadata(document, "name")
            ?? "OfficeIMO Markup";
        var themeName = GetMetadata(document, "theme") ?? "OfficeIMO Markup";
        var footerLeft = GetMetadata(document, "footer-left") ?? "OfficeIMO Markup";
        var footerRight = GetMetadata(document, "footer-right") ?? GetMetadata(document, "author");
        var eyebrow = GetMetadata(document, "eyebrow");

        var design = PowerPointDeckDesign.FromBrand(
            OfficeColor.Parse(accent),
            seed,
            ParseDesignMood(GetMetadata(document, "mood") ?? GetMetadata(document, "design-mood")),
            name: themeName,
            eyebrow: eyebrow,
            footerLeft: footerLeft,
            footerRight: footerRight);
        if (theme != null) {
            var appearance = design.Theme;
            appearance.Name = theme.Name;
            appearance.HeadingFontFamily = theme.Fonts.Heading.Family;
            appearance.BodyFontFamily = theme.Fonts.Body.Family;
            appearance.BackgroundColor = theme.Palette.Background;
            appearance.PrimaryTextColor = theme.Palette.Text;
            appearance.SecondaryTextColor = theme.Palette.TextMuted;
            appearance.MutedTextColor = theme.Palette.TextMuted;
            appearance.SurfaceColor = theme.Surfaces.Surface;
            appearance.PanelColor = theme.Surfaces.Surface;
            appearance.PanelBorderColor = theme.Surfaces.Rule;
            appearance.AccentColor = theme.Palette.Accent1;
            appearance.Accent2Color = theme.Palette.Accent2;
            appearance.Accent3Color = theme.Palette.Accent3;
            appearance.AccentDarkColor = theme.Palette.Accent1;
            appearance.AccentLightColor = theme.Surfaces.Accent1Tint;
            appearance.WarningColor = theme.Palette.Warning;
        }
        return design;
    }

    private static PowerPointDesignMood ParseDesignMood(string? value) {
        switch (Normalize(value ?? string.Empty)) {
            case "editorial":
                return PowerPointDesignMood.Editorial;
            case "energetic":
            case "energy":
                return PowerPointDesignMood.Energetic;
            case "minimal":
            case "minimalist":
                return PowerPointDesignMood.Minimal;
            default:
                return PowerPointDesignMood.Corporate;
        }
    }

    private static string DefaultAccentForTheme(string? themeName) {
        switch (Normalize(themeName ?? string.Empty)) {
            case "evotecmodern":
                return "2563EB";
            case "modernblue":
                return "0098C8";
            default:
                return "2563EB";
        }
    }

    private static string? GetMetadata(OfficeMarkupDocument document, string name) {
        string? value = null;
        document.FrontMatter?.TryGetValue(name, out value);
        return string.IsNullOrWhiteSpace(value) ? null : value!.Trim();
    }

    private static bool HasExplicitBackground(OfficeMarkupSlideBlock slideBlock) =>
        !string.IsNullOrWhiteSpace(slideBlock.Background);

    private static bool IsDarkBackground(string? background, PowerPointDesignTheme theme) {
        var color = ParseBackgroundColor(background, theme);
        if (!OfficeColor.TryParse(color, out var paint) || paint.IsThemeRole) return false;
        return ((paint.R * 299) + (paint.G * 587) + (paint.B * 114)) / 1000 < 128;
    }

    private static bool HasAnyExplicitPlacement(IEnumerable<OfficeMarkupBlock> blocks) =>
        blocks.Any(block => HasExplicitPlacement(block));

    private static bool TryCollectSemanticColumns(
        IReadOnlyList<OfficeMarkupBlock> blocks,
        out string? subtitle,
        out OfficeMarkupBlock? columnsBlock,
        out List<List<OfficeMarkupBlock>> columns) {
        subtitle = null;
        columnsBlock = null;
        columns = new List<List<OfficeMarkupBlock>>();

        if (blocks.Count == 0) {
            return false;
        }

        var index = 0;
        if (blocks[0] is OfficeMarkupParagraphBlock paragraph && !string.IsNullOrWhiteSpace(paragraph.Text)) {
            subtitle = paragraph.Text.Trim();
            index++;
        }

        if (index >= blocks.Count || !IsColumns(blocks[index])) {
            return false;
        }

        columnsBlock = blocks[index];
        index++;
        while (index < blocks.Count) {
            var current = blocks[index];
            if (!IsColumn(current)) {
                return false;
            }

            var columnBlocks = new List<OfficeMarkupBlock>();
            columnBlocks.AddRange(GetColumnBlocks(current));

            index++;
            while (index < blocks.Count && !IsColumn(blocks[index])) {
                columnBlocks.Add(blocks[index]);
                index++;
            }

            columns.Add(columnBlocks);
        }

        return columns.Count > 0;
    }

    private static string? ExtractSingleSubtitle(IReadOnlyList<OfficeMarkupBlock> blocks) {
        if (blocks.Count == 0) {
            return null;
        }

        return blocks.Count == 1 && blocks[0] is OfficeMarkupParagraphBlock paragraph
            ? paragraph.Text
            : null;
    }

    private static PowerPointCardContent CreateCardContent(OfficeMarkupCardBlock card) {
        var title = string.IsNullOrWhiteSpace(card.Title) ? FirstNonEmptyLine(card.Body) ?? "Card" : card.Title!;
        var items = ExtractListLines(card.Body, title).ToList();
        return new PowerPointCardContent(title, items, ToPowerPointColor(GetAttribute(card.Attributes, "accent")) is { } accent ? OfficeColor.Parse(accent) : null);
    }

    private static PowerPointProcessStep CreateProcessStep(string text, int number) {
        var value = (text ?? string.Empty).Trim();
        var separator = value.IndexOf(':');
        if (separator > 0 && separator < value.Length - 1) {
            return new PowerPointProcessStep(
                value.Substring(0, separator).Trim(),
                value.Substring(separator + 1).Trim(),
                number.ToString(CultureInfo.InvariantCulture));
        }

        return new PowerPointProcessStep(value, " ", number.ToString(CultureInfo.InvariantCulture));
    }

    private static string? FirstNonEmptyLine(string value) =>
        value.Replace("\r\n", "\n").Replace('\r', '\n')
            .Split('\n')
            .Select(line => line.Trim().TrimStart('-', '*').Trim())
            .FirstOrDefault(line => !string.IsNullOrWhiteSpace(line));

    private static IEnumerable<string> ExtractListLines(string value, string title) {
        foreach (var rawLine in value.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n')) {
            var line = rawLine.Trim();
            if (line.StartsWith("- ", StringComparison.Ordinal) || line.StartsWith("* ", StringComparison.Ordinal)) {
                yield return line.Substring(2).Trim();
            } else if (!string.IsNullOrWhiteSpace(line) && !string.Equals(line, title, StringComparison.OrdinalIgnoreCase)) {
                yield return line;
            }
        }
    }

    private static void AddMarkupCanvas(
        PowerPointSlide slide,
        PowerPointDesignTheme theme,
        OfficeMarkupSlideBlock slideBlock,
        SlideCanvasMetrics metrics,
        bool strong = false) {
        if (!HasExplicitBackground(slideBlock)) {
            slide.BackgroundColor = (strong ? theme.SurfaceColor : theme.BackgroundColor);
        }

        var wash = slide.AddShape(
            OfficePresetShapeType.Parallelogram,
            OfficeIMO.OfficeLength.Inches(metrics.Horizontal(strong ? 6.95 : 8.18)),
            OfficeIMO.OfficeLength.Inches(metrics.Vertical(-0.12)),
            OfficeIMO.OfficeLength.Inches(metrics.Horizontal(strong ? 2.95 : 1.96)),
            OfficeIMO.OfficeLength.Inches(metrics.Vertical(SlideHeight + 0.34)),
            "OfficeIMO Markup Canvas Wash");
        wash.FillColor = theme.AccentLightColor;
        wash.FillOpacity = strong ? 0.92D : 0.76D;
        wash.StrokeColor = theme.AccentLightColor;
        wash.StrokeWidth = global::OfficeIMO.OfficeLength.Points(0);

        var rail = slide.AddShape(
            OfficePresetShapeType.Rectangle,
            OfficeIMO.OfficeLength.Inches(metrics.Horizontal(strong ? 9.72 : 9.82)),
            OfficeIMO.OfficeLength.Inches(0),
            OfficeIMO.OfficeLength.Inches(metrics.Horizontal(strong ? 0.12 : 0.08)),
            OfficeIMO.OfficeLength.Inches(metrics.Height),
            "OfficeIMO Markup Canvas Rail");
        rail.FillColor = theme.AccentColor;
        rail.FillOpacity = strong ? 1D : 0.84D;
        rail.StrokeColor = theme.AccentColor;
        rail.StrokeWidth = global::OfficeIMO.OfficeLength.Points(0);

        var rule = slide.AddShape(
            OfficePresetShapeType.Rectangle,
            OfficeIMO.OfficeLength.Inches(metrics.Horizontal(0.72)),
            OfficeIMO.OfficeLength.Inches(metrics.Vertical(strong ? 1.78 : 0.98)),
            OfficeIMO.OfficeLength.Inches(metrics.Horizontal(strong ? 1.2 : 0.82)),
            OfficeIMO.OfficeLength.Inches(metrics.Vertical(0.035)),
            "OfficeIMO Markup Canvas Rule");
        rule.FillColor = theme.AccentColor;
        rule.StrokeColor = theme.AccentColor;
        rule.StrokeWidth = global::OfficeIMO.OfficeLength.Points(0);
    }

    private static void AddSummaryCards(PowerPointSlide slide, PowerPointDesignTheme theme, IReadOnlyList<string> items, SlideCanvasMetrics metrics) {
        var count = Math.Min(4, items.Count);
        var gap = metrics.Horizontal(0.22);
        var left = metrics.Horizontal(0.72);
        var top = metrics.Vertical(2.28);
        var totalWidth = metrics.Horizontal(8.28);
        var cardWidth = (totalWidth - (gap * (count - 1))) / count;
        var cardHeight = metrics.Vertical(1.62);

        for (var index = 0; index < count; index++) {
            var x = left + index * (cardWidth + gap);
            var card = slide.AddShape(
                OfficePresetShapeType.Rectangle,
                OfficeIMO.OfficeLength.Inches(x),
                OfficeIMO.OfficeLength.Inches(top),
                OfficeIMO.OfficeLength.Inches(cardWidth),
                OfficeIMO.OfficeLength.Inches(cardHeight),
                "OfficeIMO Markup Summary Card");
            card.FillColor = theme.PanelColor;
            card.StrokeColor = theme.PanelBorderColor;
            card.StrokeWidth = global::OfficeIMO.OfficeLength.Points(0.75);

            var accent = slide.AddShape(
                OfficePresetShapeType.Rectangle,
                OfficeIMO.OfficeLength.Inches(x),
                OfficeIMO.OfficeLength.Inches(top),
                OfficeIMO.OfficeLength.Inches(cardWidth),
                OfficeIMO.OfficeLength.Inches(metrics.Vertical(0.08)),
                "OfficeIMO Markup Summary Card Accent");
            accent.FillColor = (index % 2 == 0 ? theme.AccentColor : theme.WarningColor);
            accent.StrokeColor = accent.FillColor;
            accent.StrokeWidth = global::OfficeIMO.OfficeLength.Points(0);

            var number = slide.AddTextBox((index + 1).ToString("00", CultureInfo.InvariantCulture),global::OfficeIMO.OfficeLength.Inches(x + metrics.Horizontal(0.18)),global::OfficeIMO.OfficeLength.Inches(top + metrics.Vertical(0.25)),global::OfficeIMO.OfficeLength.Inches(metrics.Horizontal(0.52)),global::OfficeIMO.OfficeLength.Inches(metrics.Vertical(0.3)));
            ApplyTextStyle(number, new OfficeMarkupResolvedStyle {
                FontFamily = theme.HeadingFontFamily,
                FontSize = 10,
                Bold = true,
                TextColor = theme.AccentColor.ToString()
            });

            var text = slide.AddTextBox(items[index],global::OfficeIMO.OfficeLength.Inches(x + metrics.Horizontal(0.18)),global::OfficeIMO.OfficeLength.Inches(top + metrics.Vertical(0.65)),global::OfficeIMO.OfficeLength.Inches(cardWidth - metrics.Horizontal(0.36)),global::OfficeIMO.OfficeLength.Inches(metrics.Vertical(0.68)));
            ApplyTextStyle(text, new OfficeMarkupResolvedStyle {
                FontFamily = theme.BodyFontFamily,
                FontSize = 14,
                Bold = true,
                TextColor = theme.PrimaryTextColor.ToString()
            });
        }
    }

    private static bool SupportsDesignerColumnBlocks(IEnumerable<OfficeMarkupBlock> blocks) =>
        blocks.All(block =>
            block is OfficeMarkupHeadingBlock
            || block is OfficeMarkupParagraphBlock
            || block is OfficeMarkupListBlock list && OfficeMarkupListTraversal.IsTextOnly(list));

    private static bool HasSemanticDesignerPlacementOverrides(IEnumerable<OfficeMarkupBlock> blocks) =>
        blocks.Any(block => HasSemanticDesignerPlacementOverride(block));

    private static bool HasSemanticDesignerPlacementOverride(OfficeMarkupBlock block) {
        if (IsColumn(block)) {
            return HasSemanticDesignerColumnPlacementOverride(GetPlacement(block), block.Attributes);
        }

        return HasExplicitPlacement(block);
    }

    private static bool HasSemanticDesignerColumnPlacementOverride(OfficeMarkupPlacement? placement, IReadOnlyDictionary<string, string> attributes) =>
        placement?.HasValue == true
        || attributes.ContainsKey("x")
        || attributes.ContainsKey("y")
        || attributes.ContainsKey("h")
        || attributes.ContainsKey("height");

    private static void AddDesignerColumnRegion(
        PowerPointSlide slide,
        PowerPointDesignTheme theme,
        OfficeRect bounds,
        IReadOnlyList<OfficeMarkupBlock> blocks,
        OfficeMarkupStyleResolver styleResolver,
        int columnIndex) {
        var textOnlyOptions = new MarkupPowerPointExportOptions {
            IncludeUnsupportedBlocksAsText = false,
            MermaidDiagramsAsImages = false
        };

        var panel = slide.AddRectangle(bounds.Left, bounds.Top, bounds.Width, bounds.Height,
            "OfficeIMO Markup Semantic Column Panel");
        panel.FillColor = theme.PanelColor;
        panel.StrokeColor = theme.PanelBorderColor;
        panel.StrokeWidth = global::OfficeIMO.OfficeLength.Points(0.85);

        var accent = slide.AddRectangle(bounds.Left, bounds.Top, bounds.Width, OfficeIMO.OfficeLength.Centimeters(0.14),
            "OfficeIMO Markup Semantic Column Accent");
        accent.FillColor = (columnIndex % 2 == 0 ? theme.AccentColor : theme.Accent2Color);
        accent.StrokeColor = accent.FillColor;
        accent.StrokeWidth = global::OfficeIMO.OfficeLength.Points(0);

        var cursor = new LayoutCursor(
            bounds.Left.ToInches() + 0.18,
            bounds.Top.ToInches() + 0.28,
            Math.Max(0.6, bounds.Width.ToInches() - 0.36),
            Math.Max(0.8, bounds.Height.ToInches() - 0.42));

        var startIndex = 0;
        if (blocks.Count > 0 && blocks[0] is OfficeMarkupHeadingBlock heading) {
            var headingBox = slide.AddTextBox(heading.Text,global::OfficeIMO.OfficeLength.Inches(cursor.Left),global::OfficeIMO.OfficeLength.Inches(cursor.Top),global::OfficeIMO.OfficeLength.Inches(cursor.Width),global::OfficeIMO.OfficeLength.Inches(0.42));
            ApplyTextStyle(headingBox, new OfficeMarkupResolvedStyle {
                FontFamily = theme.HeadingFontFamily,
                FontSize = 18,
                Bold = true,
                TextColor = theme.PrimaryTextColor.ToString()
            });

            var rule = slide.AddShape(
                OfficePresetShapeType.Rectangle,
                OfficeIMO.OfficeLength.Inches(cursor.Left),
                OfficeIMO.OfficeLength.Inches(cursor.Top + 0.47),
                OfficeIMO.OfficeLength.Inches(Math.Min(1.2, cursor.Width)),
                OfficeIMO.OfficeLength.Inches(0.03),
                "OfficeIMO Markup Semantic Column Rule");
            rule.FillColor = theme.AccentColor;
            rule.StrokeColor = theme.AccentColor;
            rule.StrokeWidth = global::OfficeIMO.OfficeLength.Points(0);

            cursor.Advance(0.58);
            startIndex = 1;
        }

        for (var index = startIndex; index < blocks.Count; index++) {
            ExportBlock(slide, blocks[index], textOnlyOptions, new SlideCanvasMetrics(SlideWidth, SlideHeight), cursor, styleResolver);
        }
    }
}
