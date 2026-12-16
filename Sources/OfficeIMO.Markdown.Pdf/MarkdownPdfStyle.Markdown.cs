using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Markdown.Pdf;

public sealed partial class MarkdownPdfStyle {
    /// <summary>Creates a PDF-specific profile from a shared Markdown visual theme.</summary>
    internal static MarkdownPdfStyle FromMarkdownTheme(MarkdownVisualTheme theme) {
        ArgumentNullException.ThrowIfNull(theme);

        MarkdownPdfStyle pdfTheme = Create(theme.Kind);
        pdfTheme.Name = theme.Name;
        ApplySharedPalette(pdfTheme, theme.PaletteSnapshot, theme.TableSnapshot);
        if (theme.EffectiveSourceTheme is { } source) {
            ApplyOfficeTheme(pdfTheme, source);
            PdfCore.PdfTableStyle table = pdfTheme.TableStyleSnapshot;
            table.CellPaddingLeft = theme.TableSnapshot.CellPaddingX;
            table.CellPaddingRight = theme.TableSnapshot.CellPaddingX;
            pdfTheme.TableStyle = table;
        }
        return pdfTheme;
    }

    private static void ApplyOfficeTheme(MarkdownPdfStyle style, OfficeTheme source) {
        PdfCore.PdfTheme native = PdfCore.PdfTheme.FromOfficeTheme(source);
        style.SourceTheme = source;
        style.DocumentTheme = native;
        style.TableStyle = native.TableStyle;
        style.FrontMatterTableStyle = native.TableStyle;
        style.DocumentHeaderTitleFontSize = source.TypeScale.Title;
        style.DocumentHeaderSubtitleFontSize = source.TypeScale.Heading3;
        style.DocumentHeaderMetadataFontSize = source.TypeScale.Caption;
        style.DocumentHeaderTitleColor = source.TextStyle.TitleColor.Resolve(source);
        style.DocumentHeaderSubtitleColor = source.TextStyle.SubtitleColor.Resolve(source);
        style.DocumentHeaderMetadataColor = source.Palette.TextMuted.Resolve(source);
        style.DocumentHeaderRuleColor = source.TextStyle.TitleRule.Color.Resolve(source);
        style.LinkColor = source.TextStyle.LinkColor.Resolve(source);
        style.TocLinkColor = source.TextStyle.LinkColor.Resolve(source);
        style.TocTitleColor = source.TextStyle.HeadingColor.Resolve(source);
        style.CodeBlockFontSize = source.TypeScale.Body;
        style.CodeBlockLabelFontSize = source.TypeScale.Caption;
        style.SemanticBlockFontSize = source.TypeScale.Body;
        style.SemanticBlockLabelFontSize = source.TypeScale.Caption;
        style.CodeBlockPanelStyle = ApplyOfficePanelSpacing(style.CodeBlockPanelStyleSnapshot, source);
        style.SemanticBlockPanelStyle = ApplyOfficePanelSpacing(style.SemanticBlockPanelStyleSnapshot, source);
        style.QuotePanelStyle = ApplyOfficePanelSpacing(style.QuotePanelStyleSnapshot, source);
        style.CalloutPanelStyle = ApplyOfficePanelSpacing(style.CalloutPanelStyle!, source);
        style.DetailsPanelStyle = ApplyOfficePanelSpacing(style.DetailsPanelStyleSnapshot, source);
        style.TocPanelStyle = ApplyOfficePanelSpacing(style.TocPanelStyleSnapshot, source);
        PdfCore.PdfTableStyle checklist = style.ChecklistTableStyleSnapshot;
        checklist.FontSize = source.TypeScale.Body;
        checklist.LineHeight = source.TextStyle.LineSpacing;
        checklist.SpacingBefore = source.Spacing.ParagraphBefore;
        checklist.SpacingAfter = source.Spacing.ParagraphAfter;
        style.ChecklistTableStyle = checklist;
        style.DefinitionListTableStyle = native.TableStyle;
    }

    private static PdfCore.PdfPanelStyle ApplyOfficePanelSpacing(PdfCore.PdfPanelStyle panel, OfficeTheme source) {
        panel.SpacingBefore = source.Spacing.ParagraphBefore;
        panel.SpacingAfter = source.Spacing.ParagraphAfter;
        return panel;
    }

    private static void ApplySharedPalette(MarkdownPdfStyle pdfTheme, MarkdownVisualPalette palette, MarkdownTableVisualStyle table) {
        global::OfficeIMO.OfficeColor accent = ToPdfColorOrNull(palette.Accent) ?? pdfTheme.LinkColorSnapshot;
        global::OfficeIMO.OfficeColor heading = ToPdfColorOrNull(palette.Heading) ?? pdfTheme.DocumentHeaderTitleColorSnapshot;
        global::OfficeIMO.OfficeColor text = ToPdfColorOrNull(palette.Text) ?? pdfTheme.CodeBlockTextColorSnapshot;
        global::OfficeIMO.OfficeColor muted = ToPdfColorOrNull(palette.MutedText) ?? pdfTheme.DocumentHeaderMetadataColorSnapshot;
        global::OfficeIMO.OfficeColor? surface = ToPdfColorOrNull(palette.Surface);
        global::OfficeIMO.OfficeColor? border = ToPdfColorOrNull(palette.Border);

        ApplySharedDocumentTheme(pdfTheme, heading, text);
        ApplySharedPageBackground(pdfTheme, palette.Background);
        pdfTheme.DocumentHeaderTitleColor = heading;
        pdfTheme.DocumentHeaderSubtitleColor = accent;
        pdfTheme.DocumentHeaderMetadataColor = muted;
        pdfTheme.DocumentHeaderRuleColor = accent;
        pdfTheme.TocTitleColor = heading;
        pdfTheme.TocLinkColor = accent;
        pdfTheme.TocTextColor = muted;
        pdfTheme.LinkColor = accent;
        pdfTheme.CodeBlockTextColor = text;
        pdfTheme.CodeBlockLabelColor = accent;
        pdfTheme.SemanticBlockTextColor = text;
        pdfTheme.SemanticBlockLabelColor = accent;
        pdfTheme.ChecklistCheckedIconColor = ToPdfColor(OfficeColor.Parse("SeaGreen"));
        pdfTheme.ChecklistUncheckedIconColor = muted;
        pdfTheme.ChecklistCheckedTextColor = muted;
        pdfTheme.ChecklistUncheckedTextColor = text;
        pdfTheme.ChecklistCheckedFillColor = surface;

        PdfCore.PdfTableStyle tableStyle = pdfTheme.TableStyleSnapshot;
        tableStyle.BorderColor = border;
        tableStyle.RowSeparatorColor = border;
        tableStyle.HeaderFill = table.EmphasizeHeader ? ToPdfColorOrNull(palette.TableHeaderBackground) : null;
        tableStyle.HeaderTextColor = table.EmphasizeHeader ? ToPdfColorOrNull(palette.TableHeaderText) : null;
        tableStyle.TextColor = text;
        tableStyle.BandedRowFill = table.UseRowStripes ? ToPdfColorOrNull(palette.TableStripeBackground) : null;
        tableStyle.BorderWidth = table.BorderWidth;
        tableStyle.CellPaddingLeft = table.CellPaddingX;
        tableStyle.CellPaddingRight = table.CellPaddingX;
        tableStyle.CellPaddingTop = table.CellPaddingY;
        tableStyle.CellPaddingBottom = table.CellPaddingY;
        pdfTheme.TableStyle = tableStyle;

        PdfCore.PdfTableStyle frontMatterStyle = pdfTheme.FrontMatterTableStyleSnapshot;
        frontMatterStyle.BorderColor = border;
        frontMatterStyle.RowSeparatorColor = border;
        frontMatterStyle.HeaderFill = surface;
        frontMatterStyle.HeaderTextColor = heading;
        frontMatterStyle.TextColor = text;
        pdfTheme.FrontMatterTableStyle = frontMatterStyle;

        pdfTheme.CodeBlockPanelStyle = PanelFromShared(palette.CodeBackground, palette.Border, table.BorderWidth.ToPoints(), 9, 7, 4, 8);
        pdfTheme.SemanticBlockPanelStyle = PanelFromShared(palette.Surface, palette.Accent, table.BorderWidth.ToPoints(), 9, 7, 4, 8);
        pdfTheme.QuotePanelStyle = PanelWithLeftRuleFromShared(palette.Background, palette.Border, palette.Accent, 0.0, 3, 10, 8, 2, 9);
        pdfTheme.CalloutPanelStyle = PanelFromShared(palette.Surface, palette.Accent, Math.Max(0.7, table.BorderWidth.ToPoints()), 10, 8, 4, 9);
        pdfTheme.TocPanelStyle = PanelWithLeftRuleFromShared(palette.Surface, palette.Border, palette.Accent, table.BorderWidth.ToPoints(), 3, 11, 8, 4, 10);
        MarkdownPdfFigureStyle figureStyle = MarkdownPdfFigureStyle.Framed(surface ?? global::OfficeIMO.OfficeColor.White, border ?? global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.9D, 0.9D, 0.9D), accent, muted, table.BorderWidth.ToPoints());
        if (surface == null && figureStyle.PdfPanelStyle != null) {
            PdfCore.PdfPanelStyle panelStyle = figureStyle.PdfPanelStyle;
            panelStyle.Background = null;
            figureStyle.PdfPanelStyle = panelStyle;
        }

        pdfTheme.FigureStyle = figureStyle;
    }

    private static void ApplySharedPageBackground(MarkdownPdfStyle pdfTheme, OfficeColor background) {
        if (background.A == 0) {
            pdfTheme.PageDecoration = null;
            return;
        }

        MarkdownPdfPageDecoration decoration = pdfTheme.PageDecoration ?? new MarkdownPdfPageDecoration();
        decoration.BackgroundColor = ToPdfColor(background);
        pdfTheme.PageDecoration = decoration;
    }

    private static void ApplySharedDocumentTheme(MarkdownPdfStyle pdfTheme, global::OfficeIMO.OfficeColor heading, global::OfficeIMO.OfficeColor text) {
        PdfCore.PdfTheme documentTheme = pdfTheme.DocumentThemeSnapshot ?? PdfCore.PdfTheme.WordLike();
        PdfCore.PdfTextStyle textStyle = documentTheme.TextStyle ?? new PdfCore.PdfTextStyle();
        textStyle.Color = text;
        documentTheme.TextStyle = textStyle;

        PdfCore.PdfHeadingStyles headingStyles = documentTheme.HeadingStyles ?? new PdfCore.PdfHeadingStyles();
        ApplyHeadingColor(headingStyles, 1, heading);
        ApplyHeadingColor(headingStyles, 2, heading);
        ApplyHeadingColor(headingStyles, 3, heading);
        documentTheme.HeadingStyles = headingStyles;
        pdfTheme.DocumentTheme = documentTheme;
    }

    private static void ApplyHeadingColor(PdfCore.PdfHeadingStyles headingStyles, int level, global::OfficeIMO.OfficeColor color) {
        PdfCore.PdfHeadingStyle style = level switch {
            1 => headingStyles.Level1 ?? new PdfCore.PdfHeadingStyle(),
            2 => headingStyles.Level2 ?? new PdfCore.PdfHeadingStyle(),
            _ => headingStyles.Level3 ?? new PdfCore.PdfHeadingStyle()
        };
        style.Color = color;
        switch (level) {
            case 1:
                headingStyles.Level1 = style;
                break;
            case 2:
                headingStyles.Level2 = style;
                break;
            default:
                headingStyles.Level3 = style;
                break;
        }
    }

    private static PdfCore.PdfPanelStyle PanelFromShared(OfficeColor background, OfficeColor border, double borderWidth, double paddingX, double paddingY, double spacingBefore, double spacingAfter) => new PdfCore.PdfPanelStyle {
        Background = ToPdfColorOrNull(background),
        BorderColor = ToPdfColorOrNull(border),
        BorderWidth = global::OfficeIMO.OfficeLength.Points(borderWidth),
        Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(paddingX), global::OfficeIMO.OfficeLength.Points(paddingY), global::OfficeIMO.OfficeLength.Points(paddingX), global::OfficeIMO.OfficeLength.Points(paddingY)),
        SpacingBefore = global::OfficeIMO.OfficeLength.Points(spacingBefore),
        SpacingAfter = global::OfficeIMO.OfficeLength.Points(spacingAfter),
        KeepTogether = false
    };

    private static PdfCore.PdfPanelStyle PanelWithLeftRuleFromShared(OfficeColor background, OfficeColor border, OfficeColor left, double borderWidth, double leftWidth, double paddingX, double paddingY, double spacingBefore, double spacingAfter) {
        PdfCore.PdfPanelStyle style = PanelFromShared(background, border, borderWidth, paddingX, paddingY, spacingBefore, spacingAfter);
        style.LeftBorder = new PdfCore.PdfPanelBorder {
            Color = ToPdfColorOrNull(left),
            Width = global::OfficeIMO.OfficeLength.Points(leftWidth)
        };
        return style;
    }

    private static global::OfficeIMO.OfficeColor ToPdfColor(OfficeColor color) => global::OfficeIMO.OfficeColor.FromRgb(color.R, color.G, color.B);

    private static global::OfficeIMO.OfficeColor? ToPdfColorOrNull(OfficeColor color) => color.A == 0 ? null : ToPdfColor(color);
}
