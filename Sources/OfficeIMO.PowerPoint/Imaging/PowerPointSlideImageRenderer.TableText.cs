using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

internal static partial class PowerPointSlideImageRenderer {
    /// <summary>The height that the text of a cell takes with its margins, or zero without text.</summary>
    private static double MeasureTableCellHeight(PowerPointTableCell cell, IReadOnlyList<OfficeXmlNode> textStyles, double cellWidth,
        PowerPointShapeBoundsMapping mapping, OfficeXmlNode colorScheme, Func<string?, double, string?, OfficeFontStyle, double> measure) {
        string text = ResolvePowerPointDisplayText(cell);
        (double left, double top, double right, double bottom) = ResolveTableCellMargins(cell, mapping);
        double textWidth = cellWidth - left - right;
        if (textWidth <= 0D) return 0D;

        // Letters that reach below the last line do not make the row higher.
        double height = 0D;
        List<PowerPointParagraph> paragraphs = cell.Paragraphs.ToList();
        if (string.IsNullOrEmpty(text) && paragraphs.Count == 1) {
            // An empty cell is as high as a line in the size of its paragraph mark.
            double size = ResolveTableCellParagraphFont(cell, textStyles, paragraphs[0], mapping).Size;
            height = ResolveTableCellParagraphLineHeight(paragraphs[0], size, mapping);
        } else if (ShouldRenderTableCellParagraphFlow(paragraphs)) {
            foreach (PowerPointParagraphDrawing paragraph in CreateTableCellParagraphDrawings(cell, textStyles, paragraphs,
                new PowerPointParagraphNumberingState(), textWidth, mapping, colorScheme, measure)) height += paragraph.TotalHeight;
        } else {
            List<OfficeRichTextRun> runs = CreateRichTextRuns(cell, textStyles, colorScheme, mapping);
            if (ShouldRenderRichText(runs) || paragraphs.Any(HasEquation)) {
                double size = runs.Max(run => run.FontSize.ToPoints());
                height = EstimateParagraphRichTextHeight(runs, size, size * OfficeDrawingTextLayout.ResolveLineHeightFactor(null, size),
                    textWidth, OfficeTextParagraphIndent.Empty, out _, measure);
            } else {
                OfficeFontInfo font = CreateFont(cell, textStyles, mapping);
                height = EstimateParagraphTextHeight(text, font, font.Size * OfficeDrawingTextLayout.ResolveLineHeightFactor(null, font.Size),
                    textWidth, OfficeTextParagraphIndent.Empty, out _, measure);
            }
        }
        return height + top + bottom;
    }

    private static (double Left, double Top, double Right, double Bottom) ResolveTableCellMargins(PowerPointTableCell cell, PowerPointShapeBoundsMapping mapping) =>
        (mapping.MapHorizontalLength(cell.PaddingLeft?.ToPoints() ?? 7.2D), mapping.MapVerticalLength(cell.PaddingTop?.ToPoints() ?? 3.6D),
            mapping.MapHorizontalLength(cell.PaddingRight?.ToPoints() ?? 7.2D), mapping.MapVerticalLength(cell.PaddingBottom?.ToPoints() ?? 3.6D));

    private static void AddTableCellText(
        OfficeDrawing drawing,
        PowerPointTable table,
        PowerPointTableCell cell,
        IReadOnlyList<OfficeXmlNode> textStyles,
        double cellLeft,
        double cellTop,
        double cellWidth,
        double cellHeight,
        double tableLeft,
        double tableTop,
        double tableWidth,
        double tableHeight,
        List<OfficeDiagnostic> diagnostics,
        PowerPointShapeBoundsMapping mapping,
        OfficeXmlNode colorScheme) {
        string text = ResolvePowerPointDisplayText(cell);
        if (string.IsNullOrEmpty(text)) {
            return;
        }

        AddSmallCapsApproximationDiagnosticIfNeeded(table, cell, diagnostics);
        AddWavyDoubleUnderlineApproximationDiagnosticIfNeeded(table, cell, diagnostics);
        AddBaselineApproximationDiagnosticIfNeeded(table, cell, diagnostics);

        (double marginLeft, double marginTop, double marginRight, double marginBottom) = ResolveTableCellMargins(cell, mapping);
        double textWidth = cellWidth - marginLeft - marginRight;
        double textHeight = cellHeight - marginTop - marginBottom;
        if (textWidth <= 0D || textHeight <= 0D) {
            AddUnsupportedShapeDiagnostic(diagnostics, table, "Skipped PowerPoint table cell text because the cell margins leave no renderable drawing area.");
            return;
        }

        if (TryAddTableCellParagraphFlow(
            drawing,
            table,
            cell,
            textStyles,
            cellLeft,
            cellTop,
            cellWidth,
            cellHeight,
            textWidth,
            textHeight,
            marginLeft,
            marginTop,
            tableLeft,
            tableTop,
            tableWidth,
            tableHeight,
            mapping,
            colorScheme,
            diagnostics)) {
            return;
        }

        var padding = new OfficeTextPadding(marginLeft, marginTop, marginRight, marginBottom);
        List<OfficeRichTextRun> richRuns = CreateRichTextRuns(cell, textStyles, colorScheme, mapping);
        if (ShouldRenderRichText(richRuns) || cell.Paragraphs.Any(HasEquation)) {
            drawing.AddRichText(
                richRuns,
                cellLeft,
                cellTop,
                cellWidth,
                cellHeight,
                MapTextAlignment(cell.HorizontalAlignment),
                verticalAlignment: MapTextVerticalAlignment(cell.VerticalAlignment),
                rotationDegrees: table.Rotation ?? 0D,
                rotationCenterX: tableLeft + (tableWidth / 2D),
                rotationCenterY: tableTop + (tableHeight / 2D),
                wrapText: true,
                flipHorizontal: table.HorizontalFlip == true,
                flipVertical: table.VerticalFlip == true,
                padding: padding);
            return;
        }

        drawing.AddText(
            text,
            cellLeft,
            cellTop,
            cellWidth,
            cellHeight,
            CreateFont(cell, textStyles, mapping),
            ResolveTableCellTextRunColor(FirstShownRun(cell), cell, textStyles, null, colorScheme),
            MapTextAlignment(cell.HorizontalAlignment),
            verticalAlignment: MapTextVerticalAlignment(cell.VerticalAlignment),
            rotationDegrees: table.Rotation ?? 0D,
            rotationCenterX: tableLeft + (tableWidth / 2D),
            rotationCenterY: tableTop + (tableHeight / 2D),
            wrapText: true,
            flipHorizontal: table.HorizontalFlip == true,
            flipVertical: table.VerticalFlip == true,
            padding: padding);
    }

    /// <summary>The size of a run, or the size it inherits from its cell's list style and the master.</summary>
    private static double ResolveTableCellFontSize(PowerPointTextRun? run, PowerPointParagraph? paragraph, PowerPointTableCell cell) =>
        run?.FontSize?.ToPoints() ?? ResolveInheritedStyle(run, paragraph, cell).FontSizePoints ?? PowerPointTextDefaults.DefaultFontSizePoints;

    private static PowerPointEffectiveRunStyle ResolveInheritedStyle(PowerPointTextRun? run, PowerPointParagraph? paragraph,
        PowerPointTableCell cell, IReadOnlyList<OfficeXmlNode>? textStyles = null) {
        paragraph ??= cell.Paragraphs.FirstOrDefault();
        if (paragraph == null) return default;
        // PowerPoint drops the runs without text of a cell, so their style doesn't count.
        return run == null
            ? PowerPointEffectiveRunStyleResolver.ResolveParagraph(paragraph, TableCellListStyle(cell), TableCellMasterStyle(cell), textStyles, ignoresEmptyRuns: true)
            : PowerPointEffectiveRunStyleResolver.Resolve(run, paragraph, TableCellListStyle(cell), TableCellMasterStyle(cell), textStyles);
    }

    private static OfficeFontInfo CreateFont(PowerPointTableCell cell, IReadOnlyList<OfficeXmlNode> textStyles, PowerPointShapeBoundsMapping mapping) {
        PowerPointTextRun? firstRun = FirstShownRun(cell);
        PowerPointEffectiveRunStyle inherited = ResolveInheritedStyle(firstRun, null, cell, textStyles);
        OfficeFontStyle style = OfficeFontStyle.Regular;
        if (inherited.Bold ?? cell.Bold) {
            style |= OfficeFontStyle.Bold;
        }

        if (inherited.Italic ?? cell.Italic) {
            style |= OfficeFontStyle.Italic;
        }

        return new OfficeFontInfo(
            ResolveThemeFontReference(firstRun?.FontFamily ?? cell.FontFamily,
                firstRun, null, cell) ?? inherited.FontName ?? "Calibri",
            mapping.MapFontSize(ResolveTableCellFontSize(firstRun, null, cell)),
            style);
    }

    private static List<OfficeRichTextRun> CreateRichTextRuns(PowerPointTableCell cell, IReadOnlyList<OfficeXmlNode> textStyles, OfficeXmlNode colorScheme, PowerPointShapeBoundsMapping mapping) {
        var richRuns = new List<OfficeRichTextRun>();
        if (cell.Element.Child(D, "txBody").IsNone) {
            return richRuns;
        }

        foreach (PowerPointParagraph paragraphModel in cell.Paragraphs) {
            IReadOnlyList<PowerPointParagraphInline> inlineNodes = paragraphModel.ShownInlineNodes;
            bool paragraphHasVisibleText = inlineNodes.Any(node => !string.IsNullOrEmpty(node.Text));
            if (!paragraphHasVisibleText) {
                continue;
            }

            if (richRuns.Count > 0) {
                richRuns.Add(CreateRichTextRun(Environment.NewLine, null, cell, textStyles, paragraphModel, colorScheme, mapping));
            }

            for (int inlineIndex = 0; inlineIndex < inlineNodes.Count; inlineIndex++) {
                PowerPointParagraphInline inline = inlineNodes[inlineIndex];
                string runText = inline.Text;
                if (string.IsNullOrEmpty(runText)) {
                    continue;
                }

                richRuns.Add(CreateRichTextRun(inline, cell, textStyles, paragraphModel, colorScheme, mapping));
            }
        }

        return richRuns;
    }

    // The plain-text paths take their style from the first run, which says nothing about an equation.
    private static bool HasEquation(PowerPointParagraph paragraph) => paragraph.ShownInlineNodes.Any(node => node.IsEquation);

    private static OfficeRichTextRun CreateRichTextRun(PowerPointParagraphInline inline, PowerPointTableCell cell, IReadOnlyList<OfficeXmlNode> textStyles, PowerPointParagraph paragraph,
        OfficeXmlNode colorScheme, PowerPointShapeBoundsMapping mapping) {
        if (!inline.IsEquation) return CreateRichTextRun(inline.Text, inline.Run, cell, textStyles, paragraph, colorScheme, mapping);
        PowerPointEffectiveRunStyle style = PowerPointEffectiveRunStyleResolver.ResolveEquation(paragraph, cell.TextListStyleElement, default, textStyles);
        PowerPointEffectiveRunStyle inherited = PowerPointEffectiveRunStyleResolver.ResolveEquation(paragraph,
            cell.TextListStyleElement, TableCellMasterStyle(cell), textStyles);
        return new OfficeRichTextRun(inline.Text,
            OfficeLength.Points(mapping.MapFontSize(inherited.FontSizePoints ?? PowerPointTextDefaults.DefaultFontSizePoints)),
            style.Color == null ? OfficeColor.Black : ResolveTableCellTextRunColor(null, cell, textStyles, paragraph, colorScheme),
            style.Bold == true, style.Italic == true,
            style.UnderlineStyle is { } line && line != PowerPointUnderlineStyle.None,
            inherited.FontName ?? "Calibri",
            style.StrikeStyle is { } strike && strike != OfficeTextDecorationStyle.None,
            ResolveTableCellTextRunBackgroundColor(null, cell, paragraph, colorScheme), MapUnderlineStyle(style.UnderlineStyle?.ToOfficeStyle()), MapStrikeStyle(style.StrikeStyle),
            MapBaseline(style.BaselinePercent));
    }

    private static OfficeRichTextRun CreateRichTextRun(string text, PowerPointTextRun? run, PowerPointTableCell cell, IReadOnlyList<OfficeXmlNode> textStyles, OfficeXmlNode colorScheme, PowerPointShapeBoundsMapping mapping) {
        return CreateRichTextRun(text, run, cell, textStyles, paragraph: null, colorScheme, mapping, markerRun: false);
    }

    private static OfficeRichTextRun CreateRichTextRun(string text, PowerPointTextRun? run, PowerPointTableCell cell, IReadOnlyList<OfficeXmlNode> textStyles, PowerPointParagraph? paragraph, OfficeXmlNode colorScheme, PowerPointShapeBoundsMapping mapping, bool markerRun = false) {
        OfficeColor color = ResolveTableCellTextRunColor(run, cell, textStyles, paragraph, colorScheme);
        PowerPointEffectiveRunStyle inherited = ResolveInheritedStyle(run, paragraph, cell, textStyles);
        if (markerRun && paragraph != null)
            color = ResolveTableCellBulletColor(paragraph, cell, colorScheme, color);
        OfficeColor? backgroundColor = ResolveTableCellTextRunBackgroundColor(run, cell, paragraph, colorScheme);
        Uri? hyperlink = markerRun ? null : run?.Hyperlink;
        return new OfficeRichTextRun(
            ResolvePowerPointDisplayText(text, run, paragraph, markerRun),
            OfficeLength.Points(mapping.MapFontSize((markerRun ? paragraph?.BulletSize?.ToPoints() : null) ?? ResolveTableCellFontSize(run, paragraph, cell))),
            color,
            inherited.Bold == true,
            inherited.Italic == true,
            markerRun ? run?.Underline == true : run != null && run.ShownUnderlineStyle != OfficeTextDecorationStyle.None,
            ResolveThemeFontReference(
                (markerRun ? paragraph?.BulletFontFamily : null) ?? run?.FontFamily ?? cell.FontFamily,
                run, paragraph, cell) ?? inherited.FontName ?? "Calibri",
            run?.Strikethrough == true,
            backgroundColor,
            MapUnderlineStyle(markerRun ? run?.UnderlineStyle : run?.ShownUnderlineStyle),
            MapStrikeStyle(run?.StrikethroughStyle),
            MapBaseline(ResolvePowerPointBaselinePercent(run, paragraph))) {
            LinkUri = hyperlink is { IsAbsoluteUri: true } ? hyperlink.AbsoluteUri : null,
            LinkDestinationName = PowerPointHyperlinkResolver.TryParseSlideFragment(hyperlink, out int targetSlide)
                ? PowerPointHyperlinkResolver.GetSlideDestinationName(targetSlide) : null,
            DecorationColor = run?.Strikethrough == true ? null : PowerPointEffectiveRunStyleResolver.ResolveUnderlineColor(run)
        };
    }

    private static string ResolvePowerPointDisplayText(PowerPointTableCell cell) {
        IReadOnlyList<PowerPointParagraph> paragraphs = cell.Paragraphs;
        if (!paragraphs.Any(paragraph => paragraph.ShownInlineNodes.Any(node => node.IsEquation || node.Run != null &&
                ResolvePowerPointCapitalization(node.Run, paragraph) is OfficeCapitalization.AllCaps or OfficeCapitalization.SmallCaps))) {
            return cell.Text;
        }

        return string.Join(Environment.NewLine, paragraphs.Select(paragraph =>
            string.Concat(paragraph.ShownInlineNodes.Select(node =>
                node.Run == null ? node.Text : ResolvePowerPointDisplayText(node.Text, node.Run, paragraph)))));
    }

    private static void AddSmallCapsApproximationDiagnosticIfNeeded(
        PowerPointTable table,
        PowerPointTableCell cell,
        List<OfficeDiagnostic> diagnostics) {
        bool hasSmallCaps = cell.Paragraphs.Any(paragraph => paragraph.ShownInlineNodes.Any(node => node.Run != null &&
            ResolvePowerPointCapitalization(node.Run, paragraph) == OfficeCapitalization.SmallCaps && !string.IsNullOrEmpty(node.Text)));
        if (!hasSmallCaps) return;

        diagnostics.Add(OfficeImageExportDiagnostics.Create(
            OfficeDiagnosticSeverity.Warning,
            PowerPointImageExportDiagnosticCodes.SmallCapsApproximated,
            "Rendered native PowerPoint table-cell small caps as uppercase glyphs; reduced small-cap glyph sizing is approximated.",
            DescribeShape(table),
            OfficeConversionLossKind.Approximation));
    }

    private static void AddBaselineApproximationDiagnosticIfNeeded(
        PowerPointTable table,
        PowerPointTableCell cell,
        List<OfficeDiagnostic> diagnostics) {
        if (!cell.Paragraphs.Any(paragraph => paragraph.ShownInlineNodes.Any(node => node.Run != null &&
                IsPowerPointBaselineApproximated(ResolvePowerPointBaselinePercent(node.Run, paragraph))))) {
            return;
        }

        diagnostics.Add(OfficeImageExportDiagnostics.Create(
            OfficeDiagnosticSeverity.Warning,
            PowerPointImageExportDiagnosticCodes.BaselinePercentApproximated,
            "Rendered a native PowerPoint table-cell baseline percentage using the shared superscript or subscript geometry; the exact authored percentage is not representable.",
            DescribeShape(table),
            OfficeConversionLossKind.Approximation));
    }

    private static void AddWavyDoubleUnderlineApproximationDiagnosticIfNeeded(
        PowerPointTable table,
        PowerPointTableCell cell,
        List<OfficeDiagnostic> diagnostics) {
        bool hasWavyDoubleUnderline = cell.Paragraphs
            .SelectMany(paragraph => paragraph.ShownInlineNodes)
            .Any(node => node.Run?.UnderlineStyle == OfficeTextDecorationStyle.WavyDouble && !string.IsNullOrEmpty(node.Text));
        if (!hasWavyDoubleUnderline) return;

        diagnostics.Add(OfficeImageExportDiagnostics.Create(
            OfficeDiagnosticSeverity.Warning,
            PowerPointImageExportDiagnosticCodes.WavyDoubleUnderlineApproximated,
            "Rendered native PowerPoint table-cell double-wavy underline as a double solid underline because the shared Drawing model cannot represent the compound pattern.",
            DescribeShape(table),
            OfficeConversionLossKind.Approximation));
    }

    /// <summary>The color of a run: its own, or that of its paragraph, the cell's list style or the table style.</summary>
    private static OfficeColor ResolveTableCellTextRunColor(PowerPointTextRun? run, PowerPointTableCell cell, IReadOnlyList<OfficeXmlNode> textStyles,
        PowerPointParagraph? paragraph, OfficeXmlNode colorScheme) {
        OfficeXmlNode colorMap = GetSlideColorMap(TableCellSlide(cell));
        if (OfficeXmlThemeColors.ResolveColor(RunSolidFill(run), colorScheme, colorMap: colorMap) is { } own) return own;
        OfficeXmlNode paragraphProperties = (paragraph ?? (run == null ? cell.Paragraphs.FirstOrDefault() : FindRunParagraph(cell.Paragraphs, run)))
            ?.PropertiesElement ?? default;
        OfficeXmlNode listStyle = TableCellListStyle(cell);
        foreach (OfficeXmlNode source in new[] {
                     paragraphProperties, LevelParagraphProperties(listStyle, paragraphProperties.Int32Attribute("lvl") ?? 0), listStyle.Child(D, "defPPr")
                 }) {
            if (OfficeXmlThemeColors.ResolveColor(source.Child(D, "defRPr").Child(D, "solidFill"), colorScheme, colorMap: colorMap) is { } color) return color;
        }
        foreach (OfficeXmlNode style in textStyles) {
            if (ResolveTableStyleTextColor(style, colorScheme, colorMap) is { } color) return color;
        }
        return OfficeXmlThemeColors.ResolveColor(RunSolidFill(FirstShownRun(cell)), colorScheme, colorMap: colorMap) ?? OfficeColor.Black;
    }

    private static PowerPointTextRun? FirstShownRun(PowerPointTableCell cell) => cell.Paragraphs
        .SelectMany(paragraph => paragraph.ShownInlineNodes)
        .FirstOrDefault(node => node.Run != null && !string.IsNullOrEmpty(node.Text))?.Run;

    /// <summary>The run's <c>a:rPr/a:solidFill</c>, or none.</summary>
    private static OfficeXmlNode RunSolidFill(PowerPointTextRun? run) =>
        run == null ? default : run.PropertiesElement.Child(D, "solidFill");

    /// <summary>The slide the cell's table is on, or none for a table of a layout or master.</summary>
    private static PowerPointPartRef TableCellSlide(PowerPointTableCell cell) {
        PowerPointPartRef slide = cell.SlidePartRef;
        return slide.Kind == PowerPointPartKind.Slide ? slide : default;
    }

    private static OfficeColor? ResolveTableCellTextRunBackgroundColor(PowerPointTextRun? run, PowerPointTableCell cell,
        PowerPointParagraph? paragraph, OfficeXmlNode colorScheme) {
        if (run != null) paragraph ??= FindRunParagraph(cell.Paragraphs, run);
        return OfficeXmlThemeColors.ResolveColor(
            ResolveTableCellHighlightElement(run, paragraph, cell), colorScheme,
            colorMap: GetSlideColorMap(TableCellSlide(cell)));
    }

    /// <summary>
    /// Resolves bullet paint of a table-cell paragraph from its own and its cell's list defaults, honoring an explicit
    /// return to text color.
    /// </summary>
    private static OfficeColor ResolveTableCellBulletColor(PowerPointParagraph paragraph, PowerPointTableCell cell,
        OfficeXmlNode colorScheme, OfficeColor textColor) {
        OfficeXmlNode paragraphProperties = paragraph.PropertiesElement;
        int level = paragraphProperties.Int32Attribute("lvl") ?? 0;
        OfficeXmlNode listStyle = cell.Element.Child(D, "txBody").Child(D, "lstStyle");
        OfficeXmlNode colorMap = GetSlideColorMap(TableCellOwnerSlide(cell));
        foreach (OfficeXmlNode source in new[] {
                     paragraphProperties,
                     LevelParagraphProperties(listStyle, level),
                     listStyle.Child(D, "defPPr")
                 }) {
            if (!source.Child(D, "buClrTx").IsNone) return textColor;
            OfficeXmlNode bullet = source.Child(D, "buClr");
            if (!bullet.IsNone && OfficeXmlThemeColors.ResolveColor(bullet, colorScheme, colorMap: colorMap) is { } color) return color;
        }
        return textColor;
    }

    /// <summary>The part that holds the cell's table when it is a slide, or none.</summary>
    private static PowerPointPartRef TableCellOwnerSlide(PowerPointTableCell cell) {
        PowerPointPartRef owner = cell.OwnerPartRef;
        return owner.Kind == PowerPointPartKind.Slide ? owner : default;
    }

    /// <summary>
    /// The paragraph properties of a list style for a zero-based level (<c>a:lvl1pPr</c> to <c>a:lvl9pPr</c>), or none.
    /// </summary>
    private static OfficeXmlNode LevelParagraphProperties(OfficeXmlNode listStyle, int level) =>
        level is >= 0 and <= 8
            ? listStyle.Child(D, "lvl" + (level + 1).ToString(CultureInfo.InvariantCulture) + "pPr")
            : default;
}
