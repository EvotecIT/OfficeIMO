using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Rtf.Pdf;

internal static partial class RtfPdfConverter {
    private const double MaxParagraphBorderSpacePoints = 31D;

    /// <summary>Adds one paragraph with its borders, shading and contextual spacing.</summary>
    private static void AddParagraph(RtfDocument document, RtfParagraph source, PdfCore.PdfDocument pdf, IReadOnlyList<PdfCore.PdfTextRun> runs,
        PdfCore.PdfCreateOptions pageOptions, RtfPdfExportOptions options, IRtfBlock? previous = null, IRtfBlock? next = null) {
        PdfCore.PdfParagraphStyle style = RtfPdfMapping.ToPdfParagraphStyle(document, source, runs, pageOptions);
        RtfParagraph paragraph = document.GetParagraphFormatting(source);
        OfficeAlignment align = RtfPdfMapping.ToPdfAlign(paragraph.Alignment);
        RtfParagraph? before = previous is RtfParagraph previousParagraph ? document.GetParagraphFormatting(previousParagraph) : null;
        RtfParagraph? after = next is RtfParagraph nextParagraph ? document.GetParagraphFormatting(nextParagraph) : null;
        ApplyAdjacentSpacing(document, paragraph, previous as RtfParagraph, next as RtfParagraph, style, pageOptions);

        OfficeColor? background = GetParagraphBackground(document, paragraph);
        bool hasBorder = HasVisibleBorder(paragraph);
        if (!background.HasValue && !hasBorder) {
            pdf.Paragraph(builder => builder.AddRuns(runs), align, style: style);
            return;
        }

        if (hasBorder) ReportParagraphBorderPatterns(paragraph, options);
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
            PaddingTopOverride = joinsPrevious ? 0D : GetBorderPadding(paragraph.TopBorder),
            PaddingBottomOverride = joinsNext ? 0D : GetBorderPadding(paragraph.BottomBorder),
            LeftInset = OfficeLength.Points(leftInset),
            RightInset = OfficeLength.Points(rightInset),
            FitInsetsToFrame = true,
            RepeatFragmentDecoration = !hasBorder,
            AllowTrailingPaddingOverflow = hasBorder && !joinsPrevious,
            BorderContinuesWithNext = hasBorder && joinsNext,
            TopBorder = joinsPrevious ? null : CreatePanelBorder(document, paragraph.TopBorder, vertical: false),
            BottomBorder = joinsNext ? null : CreatePanelBorder(document, paragraph.BottomBorder, vertical: false),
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
        pdf.Panel(content => content.Paragraph(builder => builder.AddRuns(runs), align, style: style), panel);
    }

    /// <summary>Settles the space towards the neighbouring paragraphs, which the PDF engine adds up.</summary>
    private static void ApplyAdjacentSpacing(RtfDocument document, RtfParagraph paragraph, RtfParagraph? above, RtfParagraph? below, PdfCore.PdfParagraphStyle style,
        PdfCore.PdfCreateOptions pageOptions) {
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
            double left = previous.ContextualSpacing == true && SameStyle(paragraph, previous) ? 0D : GetSpacingAfter(document, above!, pageOptions);
            style.SpacingBefore = OfficeLength.Points(Math.Max(0D, before.ToPoints() - left));
        }

        static bool SameStyle(RtfParagraph first, RtfParagraph second) => (first.StyleId ?? 0) == (second.StyleId ?? 0);
    }

    private static double GetSpacingAfter(RtfDocument document, RtfParagraph source, PdfCore.PdfCreateOptions pageOptions) {
        PdfCore.PdfParagraphStyle style = RtfPdfMapping.ToPdfParagraphStyle(document, source, Array.Empty<PdfCore.PdfTextRun>(), pageOptions);
        return style.SpacingAfter?.ToPoints() ?? PdfCore.PdfWriter.GetAutomaticParagraphSpacingAfter(style, pageOptions);
    }

    /// <summary>Whether a page break, column break or picture follows the last text, so the next paragraph starts apart from it.</summary>
    private static bool EndsApart(IRtfBlock? block) => block is RtfParagraph paragraph && paragraph.Inlines.Reverse()
        .FirstOrDefault(static inline => inline is not (RtfBookmarkMarker or RtfRun { Text.Length: 0 })) is RtfImage or
            RtfBreak { Kind: RtfBreakKind.Page or RtfBreakKind.SoftPage or RtfBreakKind.Column };

    private static bool StartsWithPicture(RtfDocument document, IRtfBlock? block) => block is RtfParagraph { ListText: null } paragraph &&
        paragraph.Inlines.FirstOrDefault(static inline => inline is not (RtfBookmarkMarker or RtfRun { Text.Length: 0 })) is RtfImage &&
        document.GetParagraphFormatting(paragraph).ListId == null;

    private static OfficeColor? GetParagraphBackground(RtfDocument document, RtfParagraph paragraph) => RtfPdfMapping.ToPdfShading(document,
        paragraph.BackgroundColorIndex, paragraph.ShadingForegroundColorIndex, paragraph.ShadingPatternPercent);

    private static bool IsVisible(RtfParagraphBorder border) => border.Style != RtfBorderStyle.None;

    private static bool HasVisibleBorder(RtfParagraph paragraph) => IsVisible(paragraph.TopBorder) || IsVisible(paragraph.LeftBorder) ||
        IsVisible(paragraph.BottomBorder) || IsVisible(paragraph.RightBorder);

    private static double GetBorderWidth(RtfParagraphBorder border) => border.Width is { } width && width > OfficeLength.Zero ? width.ToPoints() : 0.5D;

    private static double GetBorderSpace(RtfParagraphBorder border) =>
        Math.Max(0D, Math.Min(border.Space?.ToPoints() ?? 0D, MaxParagraphBorderSpacePoints));

    private static double GetBorderPadding(RtfParagraphBorder border) => IsVisible(border) ? GetBorderSpace(border) + GetBorderWidth(border) : 0D;

    private static PdfCore.PdfPanelBorder? CreatePanelBorder(RtfDocument document, RtfParagraphBorder border, bool vertical) {
        if (!IsVisible(border)) return null;
        double width = GetBorderWidth(border);
        return new PdfCore.PdfPanelBorder {
            Color = RtfPdfMapping.ToPdfColor(document, border.ColorIndex) ?? OfficeColor.Black,
            Width = OfficeLength.Points(width),
            // Side lines stand outside the text; top and bottom lines lie inside the padding reserved for them.
            Offset = OfficeLength.Points(vertical ? GetBorderSpace(border) + width / 2D : -width / 2D)
        };
    }

    private static bool SharesFrame(RtfDocument document, RtfParagraph first, RtfParagraph second) =>
        GetFrameStart(first) == GetFrameStart(second) &&
        (first.RightIndentTwips ?? 0) == (second.RightIndentTwips ?? 0) &&
        Nullable.Equals(GetParagraphBackground(document, first), GetParagraphBackground(document, second)) &&
        SameBorder(first.TopBorder, second.TopBorder) && SameBorder(first.LeftBorder, second.LeftBorder) &&
        SameBorder(first.BottomBorder, second.BottomBorder) && SameBorder(first.RightBorder, second.RightBorder);

    private static int GetFrameStart(RtfParagraph paragraph) => (paragraph.LeftIndentTwips ?? 0) + Math.Min(paragraph.FirstLineIndentTwips ?? 0, 0);

    private static bool SameBorder(RtfParagraphBorder first, RtfParagraphBorder second) => first.Style == second.Style &&
        (first.Style == RtfBorderStyle.None || GetBorderWidth(first) == GetBorderWidth(second) && GetBorderSpace(first) == GetBorderSpace(second) &&
            first.ColorIndex == second.ColorIndex);

    private static void ReportParagraphBorderPatterns(RtfParagraph paragraph, RtfPdfExportOptions options) {
        if (new[] { paragraph.TopBorder, paragraph.LeftBorder, paragraph.BottomBorder, paragraph.RightBorder }
            .All(static border => border.Style is RtfBorderStyle.None or RtfBorderStyle.Single)) return;
        AddConversionWarning(options, "ParagraphBorderStyleFlattened", "Paragraph/Borders",
            "Dotted, dashed and double RTF paragraph borders are drawn as single lines in PDF output.", RtfConversionAction.Flattened);
    }

    /// <summary>PDF table cells draw no decoration around their single paragraphs.</summary>
    private static void ReportCellParagraphDecorations(RtfDocument document, RtfParagraph source, RtfPdfExportOptions options) {
        RtfParagraph paragraph = document.GetParagraphFormatting(source);
        if (!HasVisibleBorder(paragraph) && !GetParagraphBackground(document, paragraph).HasValue) return;
        AddConversionWarning(options, "CellParagraphDecorationsOmitted", "TableCell/Paragraph",
            "Borders and shading of RTF paragraphs inside table cells are not drawn in PDF output.", RtfConversionAction.Omitted);
    }
}
