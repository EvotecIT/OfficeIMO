using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Rtf.Pdf;

internal static partial class RtfPdfConverter {
    private const double MaxParagraphBorderSpacePoints = 31D;

    /// <summary>Adds one paragraph with its borders, shading and contextual spacing.</summary>
    private static void AddParagraph(RtfDocument document, RtfParagraph source, PdfCore.PdfDocument pdf, IReadOnlyList<PdfCore.PdfTextRun> runs,
        PdfCore.PdfCreateOptions pageOptions, RtfPdfExportOptions options, IRtfBlock? previous = null, IRtfBlock? next = null) {
        (PdfCore.PdfParagraphStyle style, OfficeAlignment align, PdfCore.PdfPanelStyle? panel) = PrepareParagraph(document, source, runs, pageOptions, options, previous, next);
        if (panel == null) pdf.Paragraph(builder => builder.AddRuns(runs), align, style: style);
        else pdf.Panel(content => content.Paragraph(builder => builder.AddRuns(runs), align, style: style), panel);
    }

    /// <summary>Resolves the layout of one paragraph, with a panel when it has borders or shading.</summary>
    private static (PdfCore.PdfParagraphStyle Style, OfficeAlignment Alignment, PdfCore.PdfPanelStyle? Panel) PrepareParagraph(RtfDocument document,
        RtfParagraph source, IReadOnlyList<PdfCore.PdfTextRun> runs, PdfCore.PdfCreateOptions pageOptions, RtfPdfExportOptions options, IRtfBlock? previous, IRtfBlock? next, bool inCell = false) {
        PdfCore.PdfParagraphStyle style = RtfPdfMapping.ToPdfParagraphStyle(document, source, runs, pageOptions);
        RtfParagraph paragraph = document.GetParagraphFormatting(source);
        OfficeAlignment align = RtfPdfMapping.ToPdfAlign(paragraph.Alignment);
        RtfParagraph? before = previous is RtfParagraph previousParagraph ? document.GetParagraphFormatting(previousParagraph) : null;
        RtfParagraph? after = next is RtfParagraph nextParagraph ? document.GetParagraphFormatting(nextParagraph) : null;
        ApplyAdjacentSpacing(document, source, paragraph, previous as RtfParagraph, next as RtfParagraph, style, pageOptions, options);
        // A cell reads missing spacing as none. Automatic spacing parts paragraphs, so none follows the last one.
        if (inCell) style.SpacingAfter ??= OfficeLength.Points(next == null ? 0D : PdfCore.PdfWriter.GetAutomaticParagraphSpacingAfter(style, pageOptions));

        OfficeColor? background = GetParagraphBackground(document, paragraph);
        bool hasBorder = HasVisibleBorder(paragraph);
        if (!background.HasValue && !hasBorder) return (style, align, null);

        // Matching neighbours share one frame: Word draws no line between them and fills the space.
        bool joinsPrevious = before != null && !paragraph.PageBreakBefore && SharesFrame(document, before, paragraph);
        bool joinsNext = after != null && !after.PageBreakBefore && SharesFrame(document, paragraph, after);
        double spacingBefore = style.SpacingBefore?.ToPoints() ?? 0D;
        // Automatic spacing follows the line height, which only the engine would settle for a plain paragraph.
        double spacingAfter = style.SpacingAfter?.ToPoints() ?? PdfCore.PdfWriter.GetAutomaticParagraphSpacingAfter(style, pageOptions);
        double leftInset = style.IndentStart.ToPoints() + Math.Min(style.FirstLineIndent.ToPoints(), 0D);
        double rightInset = style.IndentEnd.ToPoints();
        var panel = new PdfCore.PdfPanelStyle {
            Background = background,
            BorderColor = null,
            BorderWidth = OfficeLength.Zero,
            Padding = OfficeInsets.Uniform(OfficeLength.Zero),
            PaddingTopOverride = joinsPrevious ? GetSharedPadding(paragraph.BetweenBorder) : GetBorderPadding(paragraph.TopBorder),
            PaddingBottomOverride = joinsNext ? GetBorderPadding(paragraph.BetweenBorder) : GetBorderPadding(paragraph.BottomBorder),
            LeftInset = OfficeLength.Points(leftInset),
            RightInset = OfficeLength.Points(rightInset),
            FitInsetsToFrame = true,
            RepeatFragmentDecoration = !hasBorder,
            AllowTrailingPaddingOverflow = hasBorder && !joinsPrevious,
            BorderContinuesWithNext = hasBorder && joinsNext,
            TopBorder = joinsPrevious ? null : CreatePanelBorder(document, paragraph.TopBorder, vertical: false),
            BottomBorder = CreatePanelBorder(document, joinsNext ? paragraph.BetweenBorder : paragraph.BottomBorder, vertical: false),
            LeftBorder = CreatePanelBorder(document, paragraph.LeftBorder, vertical: true),
            RightBorder = CreatePanelBorder(document, paragraph.RightBorder, vertical: true),
            SpacingBefore = OfficeLength.Points(joinsPrevious ? 0D : spacingBefore),
            SpacingAfter = OfficeLength.Points(joinsNext ? 0D : spacingAfter),
            ClipSpacingAfterAtFrameEnd = true,
            KeepWithNext = style.KeepWithNext,
            Alignment = align == OfficeAlignment.Justify ? OfficeAlignment.Left : align
        };
        style.IndentStart -= panel.LeftInset;
        style.IndentEnd -= panel.RightInset;
        style.SpacingBefore = OfficeLength.Points(joinsPrevious ? spacingBefore : 0D);
        style.SpacingAfter = OfficeLength.Points(joinsNext ? spacingAfter : 0D);
        return (style, align, panel);
    }

    private static bool IsDecorated(RtfDocument document, RtfParagraph source) {
        RtfParagraph paragraph = document.GetParagraphFormatting(source);
        return HasVisibleBorder(paragraph) || GetParagraphBackground(document, paragraph).HasValue;
    }

    /// <summary>Settles the space towards the neighbouring paragraphs, which the PDF engine adds up.</summary>
    private static void ApplyAdjacentSpacing(RtfDocument document, RtfParagraph source, RtfParagraph paragraph, RtfParagraph? above, RtfParagraph? below,
        PdfCore.PdfParagraphStyle style, PdfCore.PdfCreateOptions pageOptions, RtfPdfExportOptions options) {
        // Automatic spacing follows the size of the text, so the next paragraph needs the distance found here.
        options.SpacingAfterParagraphs[source] = style.SpacingAfter?.ToPoints() ?? PdfCore.PdfWriter.GetAutomaticParagraphSpacingAfter(style, pageOptions);
        RtfParagraph? previous = above == null ? null : document.GetParagraphFormatting(above);
        RtfParagraph? next = below == null ? null : document.GetParagraphFormatting(below);
        // Paragraphs of one style drop the space between them when they ask for it.
        bool contextual = paragraph.ContextualSpacing == true;
        if (contextual && next != null && SameStyle(paragraph, next)) style.SpacingAfter = OfficeLength.Zero;
        if (previous == null) return;
        if (contextual && SameStyle(paragraph, previous)) {
            style.SpacingBefore = OfficeLength.Zero;
        } else if (document.Settings.CollapsesParagraphSpacing == true && style.SpacingBefore is { } before && !paragraph.PageBreakBefore) {
            // The larger of the two distances counts, and the previous paragraph already left its own.
            if (!options.SpacingAfterParagraphs.TryGetValue(above!, out double left) || previous.ContextualSpacing == true && SameStyle(paragraph, previous)) left = 0D;
            style.SpacingBefore = OfficeLength.Points(Math.Max(0D, before.ToPoints() - left));
        }

        static bool SameStyle(RtfParagraph first, RtfParagraph second) => (first.StyleId ?? 0) == (second.StyleId ?? 0);
    }

    /// <summary>Whether a page break, column break or picture follows the last text, so the next paragraph starts apart from it.</summary>
    private static bool EndsApart(IRtfBlock? block) => block is RtfParagraph paragraph && paragraph.Inlines.Reverse()
        .FirstOrDefault(static inline => inline is not (RtfBookmarkMarker or RtfRun { Text.Length: 0 })) is RtfImage or
            RtfBreak { Kind: RtfBreakKind.Page or RtfBreakKind.SoftPage or RtfBreakKind.Column };

    private static bool StartsWithPicture(RtfDocument document, IRtfBlock? block) => block is RtfParagraph { ListText: null } paragraph &&
        paragraph.Inlines.FirstOrDefault(static inline => inline is not (RtfBookmarkMarker or RtfRun { Text.Length: 0 })) is RtfImage &&
        document.ResolveListFormatting(paragraph) == null;

    private static OfficeColor? GetParagraphBackground(RtfDocument document, RtfParagraph paragraph) => RtfPdfMapping.ToPdfShading(document,
        paragraph.BackgroundColorIndex, paragraph.ShadingForegroundColorIndex, paragraph.ShadingPatternPercent);

    private static bool IsVisible(RtfParagraphBorder border) => border.Style != RtfBorderStyle.None;

    private static bool HasVisibleBorder(RtfParagraph paragraph) => IsVisible(paragraph.TopBorder) || IsVisible(paragraph.LeftBorder) ||
        IsVisible(paragraph.BottomBorder) || IsVisible(paragraph.RightBorder) || IsVisible(paragraph.BetweenBorder);

    private static double GetBorderWidth(RtfParagraphBorder border) => border.Width is { } width && width > OfficeLength.Zero ? width.ToPoints() : 0.5D;

    /// <summary>How deep the border paints: a double border has two lines with a gap between them.</summary>
    private static double GetBorderThickness(RtfParagraphBorder border) {
        double width = GetBorderWidth(border);
        return border.Style == RtfBorderStyle.Double ? width + PdfCore.PdfCellBorderSide.DoubleTrackGap(width) : width;
    }

    private static double GetBorderSpace(RtfParagraphBorder border) =>
        Math.Max(0D, Math.Min(border.Space?.ToPoints() ?? 0D, MaxParagraphBorderSpacePoints));

    private static double GetBorderPadding(RtfParagraphBorder border) => IsVisible(border) ? GetBorderSpace(border) + GetBorderThickness(border) : 0D;

    /// <summary>Text below a shared line keeps the same distance from it as the text above.</summary>
    private static double GetSharedPadding(RtfParagraphBorder between) => IsVisible(between) ? GetBorderSpace(between) : 0D;

    private static PdfCore.PdfPanelBorder? CreatePanelBorder(RtfDocument document, RtfParagraphBorder border, bool vertical) {
        if (!IsVisible(border)) return null;
        double thickness = GetBorderThickness(border);
        return new PdfCore.PdfPanelBorder {
            Color = RtfPdfMapping.ToPdfColor(document, border.ColorIndex) ?? OfficeColor.Black,
            Width = OfficeLength.Points(GetBorderWidth(border)),
            DashStyle = RtfPdfMapping.ToPdfDashStyle(border.Style),
            LineStyle = border.Style == RtfBorderStyle.Double ? PdfCore.PdfCellBorderLineStyle.TwoLine : PdfCore.PdfCellBorderLineStyle.Standard,
            // Side lines stand outside the text; top and bottom lines lie inside the padding reserved for them.
            Offset = OfficeLength.Points(vertical ? GetBorderSpace(border) + thickness / 2D : -thickness / 2D)
        };
    }

    private static bool SharesFrame(RtfDocument document, RtfParagraph first, RtfParagraph second) =>
        GetFrameStart(first) == GetFrameStart(second) &&
        (first.RightIndentTwips ?? 0) == (second.RightIndentTwips ?? 0) &&
        Nullable.Equals(GetParagraphBackground(document, first), GetParagraphBackground(document, second)) &&
        SameBorder(first.TopBorder, second.TopBorder) && SameBorder(first.LeftBorder, second.LeftBorder) &&
        SameBorder(first.BottomBorder, second.BottomBorder) && SameBorder(first.RightBorder, second.RightBorder) &&
        SameBorder(first.BetweenBorder, second.BetweenBorder);

    private static int GetFrameStart(RtfParagraph paragraph) => (paragraph.LeftIndentTwips ?? 0) + Math.Min(paragraph.FirstLineIndentTwips ?? 0, 0);

    private static bool SameBorder(RtfParagraphBorder first, RtfParagraphBorder second) => first.Style == second.Style &&
        (first.Style == RtfBorderStyle.None || GetBorderWidth(first) == GetBorderWidth(second) && GetBorderSpace(first) == GetBorderSpace(second) &&
            first.ColorIndex == second.ColorIndex);

    /// <summary>Cells that the PDF engine cannot lay out as ordered blocks draw no decoration around their single paragraphs.</summary>
    private static void ReportCellParagraphDecorations(RtfDocument document, RtfParagraph source, RtfPdfExportOptions options) {
        if (!IsDecorated(document, source)) return;
        AddConversionWarning(options, "CellParagraphDecorationsOmitted", "TableCell/Paragraph",
            "Borders and shading of RTF paragraphs are not drawn in vertically merged table rows, in tables inside columns or under a table style that rules them out.", RtfConversionAction.Omitted);
    }
}
