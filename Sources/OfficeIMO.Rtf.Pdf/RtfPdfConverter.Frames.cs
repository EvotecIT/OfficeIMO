using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Rtf.Pdf;

internal static partial class RtfPdfConverter {
    /// <summary>
    /// Draws the paragraphs that share the frame of the block at <paramref name="index"/> as one positioned box and returns
    /// how many there are, or 0 when the block stands in the ordinary text. Columns and paragraphs that hold a page or
    /// column break keep the ordinary flow, which reports the lost frame.
    /// </summary>
    private static int RenderFrame(RtfDocument document, IReadOnlyList<IRtfBlock> blocks, int index, PdfCore.PdfDocument pdf,
        PdfCore.PdfCreateOptions pageOptions, RtfPdfExportOptions options, PdfRenderState state, bool runningStory, out bool inFlow) {
        inFlow = false;
        if (state.InColumns || GetFrame(index) is not { } frame) return 0;
        var paragraphs = new List<RtfParagraph> { (RtfParagraph)blocks[index] };
        while (GetFrame(index + paragraphs.Count) is { } next && next.IsSameFrame(frame) &&
            !RtfPdfMapping.HasPageBreakBefore(document, (RtfParagraph)blocks[index + paragraphs.Count])) paragraphs.Add((RtfParagraph)blocks[index + paragraphs.Count]);

        if (!runningStory && RtfPdfMapping.HasPageBreakBefore(document, paragraphs[0])) pdf.PageBreak();
        bool dropCap = frame.DropCapKind.HasValue || frame.DropCapLines > 0;
        inFlow = StaysInFlow(frame);

        var runs = new List<PdfCore.PdfTextRun>();
        var content = new List<PdfCore.PdfTableCellParagraph>();
        for (int item = 0; item < paragraphs.Count; item++) {
            RtfParagraph paragraph = paragraphs[item];
            options.CancellationToken.ThrowIfCancellationRequested();
            options.DiagnosedFrameParagraphs.Add(paragraph);
            if (runningStory) {
                RecordRunningParagraphDiagnostics(document, paragraph, options);
            } else {
                state.PreviousBodyParagraph = paragraph;
                RecordParagraphBarTabDiagnostic(document, paragraph, options);
                foreach (RtfBookmarkMarker marker in paragraph.Inlines.OfType<RtfBookmarkMarker>()) {
                    if (marker.Kind == RtfBookmarkMarkerKind.Start) pdf.Bookmark(marker.Name);
                }
            }
            var paragraphRuns = new List<PdfCore.PdfTextRun>();
            AppendParagraphRuns(document, paragraph, paragraphRuns, options, state, collectNotes: !runningStory, context: PdfInlineProjectionContext.InlinePictures);
            EnsureParagraphLineBoxStrut(document, paragraph, paragraphRuns, state);
            // A floating frame ends at its last line; the space after belongs to text that continues below it.
            content.Add(ToCellParagraph(document, paragraph, paragraphRuns, pageOptions, options, item > 0 ? paragraphs[item - 1] : null,
                item + 1 < paragraphs.Count ? paragraphs[item + 1] : null, dropSpacingAfter: item == paragraphs.Count - 1 && !frame.NoWrap));
            if (item > 0) runs.Add(PdfCore.PdfTextRun.LineBreak());
            runs.AddRange(paragraphRuns);
        }

        PdfCore.PdfTableStyle style = RtfPdfMapping.CreatePlainTableStyle();
        style.HeaderRowCount = 0;
        style.RepeatHeaderRowCount = 0;
        style.KeepWithNext = dropCap;
        (double left, double right) = ApplyFrameDecorations(document, paragraphs, style, options);
        if (frame.Width is { } width && width > OfficeLength.Zero) {
            OfficeLength outer = OfficeLength.Points(width.ToPoints() + left + right);
            style.ColumnWidths = new List<OfficeLength?> { outer };
            style.MaxWidth = outer;
            style.PreserveWidth = true;
            style.AllowWidthBeyondFrame = true;
        } else {
            style.AutoFitColumns = true;
            style.AutoFitUnspecifiedWidthToContent = true;
        }
        PdfCore.PdfPageSetup page = pageOptions.PageSetup;
        double pageWidth = Math.Max(1D, page.Size.Width.ToPoints() - page.Margins.Left.ToPoints() - page.Margins.Right.ToPoints());
        double pageHeight = Math.Max(1D, page.Size.Height.ToPoints() - page.Margins.Top.ToPoints() - page.Margins.Bottom.ToPoints());
        double height = Math.Max(-pageHeight, Math.Min(pageHeight, frame.Height?.ToPoints() ?? 0D));
        var cell = new PdfCore.PdfTableCell(runs, content);
        double contentWidth = frame.Width?.ToPoints() is > 0D and var stated ? stated : pageWidth;
        if (!inFlow && !runningStory && height >= 0D && GetGreatestHeight(content, contentWidth, pageOptions) > pageHeight &&
            PdfCore.PdfWriter.MeasureTableCellTextHeight(cell, contentWidth, pageOptions, options.CancellationToken) > pageHeight) {
            // A placed frame ends with its page, so one that is longer continues over pages as a part of the text.
            inFlow = true;
            AddConversionWarning(options, "ParagraphFrameFlattened", "Paragraph/Frame",
                "An RTF frame longer than its page was laid out in the text flow so that it can continue on the next page.", RtfConversionAction.Flattened);
        }
        if (height > 0D) style.MinRowHeight = OfficeLength.Points(height);
        else if (height < 0D) style.FixedRowHeights = new List<OfficeLength?> { OfficeLength.Points(-height) };

        OfficeAlignment alignment = frame.HorizontalPosition switch {
            RtfFrameHorizontalPosition.Center => OfficeAlignment.Center,
            RtfFrameHorizontalPosition.Right or RtfFrameHorizontalPosition.Outside => OfficeAlignment.Right,
            _ => OfficeAlignment.Left
        };
        if (!inFlow) {
            style.Position = CreateFramePosition(frame, alignment, dropCap, left, right, page.Size.Height.ToPoints());
            style.ConsumesVerticalFlow = false;
        } else if (frame.HorizontalDistancePoints is { } distance) {
            double margin = frame.HorizontalAnchor == RtfFrameHorizontalAnchor.Page ? page.Margins.Left.ToPoints() : 0D;
            style.IndentStart = OfficeLength.Points(Math.Max(-pageWidth, Math.Min(pageWidth - 1D, distance - margin - left)));
        }
        pdf.Table(new[] { new[] { cell } }, inFlow ? alignment : OfficeAlignment.Left, style);
        return paragraphs.Count;

        RtfParagraphFrame? GetFrame(int position) => position < blocks.Count ? GetRenderedFrame(document, blocks[position], runningStory) : null;
    }

    private static RtfParagraphFrame? GetRenderedFrame(RtfDocument document, IRtfBlock block, bool runningStory) =>
        block is RtfParagraph paragraph && document.GetParagraphFormatting(paragraph).Frame is { IsPlaced: true } frame &&
        (runningStory || !paragraph.Inlines.OfType<RtfBreak>().Any(static item => item.Kind is RtfBreakKind.Page or RtfBreakKind.SoftPage or RtfBreakKind.Column))
            ? frame : null;

    /// <summary>A frame with no text beside it keeps its own lines in the flow, unless the page places it.</summary>
    private static bool StaysInFlow(RtfParagraphFrame frame) => frame.NoWrap &&
        (frame.VerticalAnchor == RtfFrameVerticalAnchor.Paragraph || frame.DropCapKind.HasValue || frame.DropCapLines > 0 ||
         !frame.VerticalPosition.HasValue && !frame.VerticalOffset.HasValue);

    /// <summary>The block that follows in the text. A floating frame takes no room between its neighbours, while one in the flow parts them.</summary>
    private static IRtfBlock? GetNextInFlow(RtfDocument document, IReadOnlyList<IRtfBlock> blocks, int index, PdfRenderState state, bool runningStory, IRtfBlock? below = null) {
        for (int next = index + 1; next < blocks.Count; next++) {
            if (state.InColumns || GetRenderedFrame(document, blocks[next], runningStory) is not { } frame) return blocks[next];
            if (StaysInFlow(frame)) return null;
        }
        return below;
    }

    /// <summary>A height that wrapped paragraphs stay below, which spares most frames the exact measurement.</summary>
    private static double GetGreatestHeight(List<PdfCore.PdfTableCellParagraph> paragraphs, double width, PdfCore.PdfCreateOptions pageOptions) {
        double height = 0D;
        foreach (PdfCore.PdfTableCellParagraph paragraph in paragraphs) {
            double available = width - paragraph.LeftIndent.ToPoints() - paragraph.RightIndent.ToPoints();
            double line = 0D, size = 0D, picture = 0D;
            height += paragraph.SpacingBefore.ToPoints() + paragraph.SpacingAfter.ToPoints();
            foreach (PdfCore.PdfTextRun run in paragraph.Runs) {
                if (run.Text == "\n") {
                    EndLine();
                    continue;
                }
                size = Math.Max(size, (run.FontSize ?? paragraph.FontSize ?? pageOptions.DefaultFontSize).ToPoints());
                if (run.InlineElement is { } element) {
                    picture = Math.Max(picture, element.Height.ToPoints());
                    line += element.Width.ToPoints();
                } else {
                    // Twice the widest common letter, since a line can stay half empty before a long word.
                    line += run.Text.Length * 2D * size;
                }
            }
            EndLine();

            void EndLine() {
                if (size <= 0D) size = (paragraph.FontSize ?? pageOptions.DefaultFontSize).ToPoints();
                double advance = paragraph.LineSpacing?.GetAdvance(size) ?? size * (paragraph.LineHeight ?? 1.15D);
                double lines = Math.Max(1D, Math.Ceiling(line / Math.Max(available, size)));
                height += (lines - 1D) * advance + (paragraph.LineSpacing?.IsExact == true ? advance : Math.Max(advance, picture));
                line = size = picture = 0D;
            }
        }
        return height;
    }

    private static PdfCore.PdfTablePosition CreateFramePosition(RtfParagraphFrame frame, OfficeAlignment alignment, bool dropCap, double left, double right, double paperHeight) {
        bool marginDropCap = frame.DropCapKind == RtfDropCapKind.Margin;
        double beside = Math.Max(0D, (frame.TextWrapDistanceHorizontal ?? frame.TextWrapDistance)?.ToPoints() ?? 0D);
        double above = Math.Max(0D, (frame.TextWrapDistanceVertical ?? frame.TextWrapDistance)?.ToPoints() ?? 0D);
        // The frame of the RTF is its text; borders stand outside it.
        double x = marginDropCap ? -beside : frame.HorizontalDistancePoints is { } distance ? distance - left
            : alignment == OfficeAlignment.Right ? right : alignment == OfficeAlignment.Left ? -left : 0D;
        PdfCore.PdfTableAnchor vertical = dropCap || frame.VerticalAnchor == RtfFrameVerticalAnchor.Paragraph ? PdfCore.PdfTableAnchor.Flow
            : frame.VerticalAnchor == RtfFrameVerticalAnchor.Page ? PdfCore.PdfTableAnchor.Page : PdfCore.PdfTableAnchor.Margin;
        // Beside a paragraph there is nothing to align to, so only a distance counts.
        PdfCore.PdfTableVerticalAlignment verticalAlignment = vertical == PdfCore.PdfTableAnchor.Flow ? PdfCore.PdfTableVerticalAlignment.Top
            : frame.VerticalPosition switch {
                RtfFrameVerticalPosition.Center => PdfCore.PdfTableVerticalAlignment.Center,
                RtfFrameVerticalPosition.Bottom => PdfCore.PdfTableVerticalAlignment.Bottom,
                RtfFrameVerticalPosition.Inside => PdfCore.PdfTableVerticalAlignment.Inside,
                RtfFrameVerticalPosition.Outside => PdfCore.PdfTableVerticalAlignment.Outside,
                _ => PdfCore.PdfTableVerticalAlignment.Top
            };
        return new PdfCore.PdfTablePosition(
            marginDropCap || frame.HorizontalAnchor == RtfFrameHorizontalAnchor.Page ? PdfCore.PdfTableAnchor.Page : PdfCore.PdfTableAnchor.Margin,
            vertical, marginDropCap ? OfficeAlignment.Left : alignment, verticalAlignment,
            OfficeLength.Points(x), OfficeLength.Points(Math.Max(-paperHeight, Math.Min(paperHeight, frame.VerticalDistancePoints ?? 0D))),
            // Word counts a line that starts at the lower edge of the frame as beside it.
            OfficeLength.Points(beside), OfficeLength.Points(beside), OfficeLength.Points(above), OfficeLength.Points(above + 0.05D),
            mirrorHorizontalOnEvenPages: frame.HorizontalPosition is RtfFrameHorizontalPosition.Inside or RtfFrameHorizontalPosition.Outside,
            allowOverlap: frame.NoOverlap != true) {
            WrapsText = !frame.OverlayText,
            ClearsBothSides = frame.NoWrap,
            StaysOnPage = true,
            UsesWordOutsideEdges = true,
            AlignsInPageMargin = marginDropCap || !frame.HorizontalDistancePoints.HasValue && alignment != OfficeAlignment.Center
        };
    }

    /// <summary>Puts borders and shading that all paragraphs of a frame share around the frame, and returns what they add beside the text.</summary>
    private static (double Left, double Right) ApplyFrameDecorations(RtfDocument document, IReadOnlyList<RtfParagraph> paragraphs,
        PdfCore.PdfTableStyle style, RtfPdfExportOptions options) {
        RtfParagraph[] formatting = paragraphs.Select(paragraph => document.GetParagraphFormatting(paragraph)).ToArray();
        RtfParagraph first = formatting[0];
        if (!paragraphs.Any(paragraph => IsDecorated(document, paragraph))) return default;
        if (!formatting.Skip(1).All(paragraph => SharesFrame(document, first, paragraph))) {
            AddConversionWarning(options, "FrameDecorationsOmitted", "Paragraph/Frame",
                "Borders and shading that differ between the paragraphs of one RTF frame are not drawn.", RtfConversionAction.Omitted);
            return default;
        }
        if (paragraphs.Count > 1 && IsVisible(first.BetweenBorder)) {
            AddConversionWarning(options, "FrameDecorationsOmitted", "Paragraph/Frame",
                "Lines between the paragraphs of one RTF frame are not drawn.", RtfConversionAction.Omitted);
        }
        if (GetParagraphBackground(document, first) is { } background) style.CellFills = new Dictionary<(int Row, int Column), OfficeColor> { [(0, 0)] = background };
        if (!HasVisibleBorder(first)) return default;
        style.CellPaddings = new Dictionary<(int Row, int Column), PdfCore.PdfCellPadding> {
            [(0, 0)] = new PdfCore.PdfCellPadding {
                Top = OfficeLength.Points(GetBorderPadding(first.TopBorder)), Bottom = OfficeLength.Points(GetBorderPadding(first.BottomBorder)),
                Left = OfficeLength.Points(GetBorderPadding(first.LeftBorder)), Right = OfficeLength.Points(GetBorderPadding(first.RightBorder))
            }
        };
        style.CellBorders = new Dictionary<(int Row, int Column), PdfCore.PdfCellBorder> {
            [(0, 0)] = new PdfCore.PdfCellBorder {
                Top = IsVisible(first.TopBorder), TopBorder = CreateSide(first.TopBorder),
                Bottom = IsVisible(first.BottomBorder), BottomBorder = CreateSide(first.BottomBorder),
                Left = IsVisible(first.LeftBorder), LeftBorder = CreateSide(first.LeftBorder),
                Right = IsVisible(first.RightBorder), RightBorder = CreateSide(first.RightBorder)
            }
        };
        return (GetBorderPadding(first.LeftBorder), GetBorderPadding(first.RightBorder));

        PdfCore.PdfCellBorderSide? CreateSide(RtfParagraphBorder border) =>
            IsVisible(border) ? RtfPdfMapping.CreatePdfCellBorderSide(document, border.Style, border.WidthTwips, border.ColorIndex) : null;
    }
}
