using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>The lines of quarter-turn cell content in logical coordinates, with the part of the physical cell that shows them.</summary>
        private sealed record OrientedTableCellText(bool Clockwise, double Left, double Top, double Width, double Offset, TableCellTextLayout Layout,
            double TextHeight, double ObjectsHeight, double FirstBaseline, List<double> Heights, List<OfficeAlignment?>? Alignments,
            List<double>? Offsets, List<double>? Widths, TableCellContentFrame InkClip, double ClipX, double ClipBottom) { public List<List<RichSeg>> Lines { get; set; } = new(); }

        private OrientedTableCellText PrepareOrientedTableCellText(TableCellLayout cell, PdfTableStyle style, int row, int column,
            TableCellContentFrame frame, double cellX, double cellTop, double cellWidth, double cellHeight,
            PdfStandardFont font, double fontSize, double leading, double runFontSizeScale) {
            bool clockwise = cell.TextRotation < 0;
            double physicalLeft = GetTableCellPaddingLeft(style, row, column);
            double physicalRight = GetTableCellPaddingRight(style, row, column);
            double physicalTop = GetTableCellPaddingTop(style, row, column);
            double physicalBottom = GetTableCellPaddingBottom(style, row, column);
            double left = clockwise ? physicalTop : physicalBottom;
            double right = clockwise ? physicalBottom : physicalTop;
            double top = clockwise ? physicalRight : physicalLeft;
            double bottom = clockwise ? physicalLeft : physicalRight;
            double width = Math.Max(1D, frame.Height - left - right);
            double height = Math.Max(0D, frame.Width - top - bottom);
            var layout = CreateTableCellTextLayout(cell, width, font, fontSize, leading, currentOpts,
                runFontSizeScale, style.MinimumShrinkFontSize?.ToPoints() ?? 6D, style.AutoFitWidthUsesContentMinimum,
                cancellationToken: cancellationToken);
            // Exact line spacing may be smaller than the glyphs. Retain every
            // column whose ink intersects the physical cell, preserving advances
            // even when an intervening column is wholly outside the clip.
            int count = layout.LineCount;
            double textHeight = MeasureTableCellTextHeight(layout, 0, count, leading);
            double objectsHeight = MeasureTableCellObjectStackHeight(cell, width);
            double contentHeight = textHeight + (objectsHeight > 0D ? objectsHeight + (string.IsNullOrEmpty(cell.Text) ? 0D : TableCellCheckBoxGap) : 0D);
            double unused = Math.Max(0D, height - contentHeight);
            double offset = GetTableCellVerticalAlignment(style, row, column, cell.ColumnSpan) switch {
                OfficeTextVerticalAlignment.Center => GetCenteredTableCellOffset(height, contentHeight,
                    GetTrailingLineSpacing(style, cell, layout, 0, count, leading)),
                OfficeTextVerticalAlignment.Bottom => unused,
                _ => 0D
            };
            double firstBaseline = frame.Width - top - offset - layout.TopSpacing - GetAscenderForOptions(font, fontSize, currentOpts) + style.RowBaselineOffset.ToPoints();
            var lines = SliceTableCellLines(layout, 0, count);
            var heights = SliceTableCellLineHeights(layout, 0, count, leading);
            var alignments = SliceTableCellLineAlignments(layout, 0, count);
            var offsets = SliceTableCellLineXOffsets(layout, 0, count);
            var widths = SliceTableCellLineWidths(layout, 0, count, width);
            TableCellContentFrame inkClip = GetTableCellInkClipFrame(style, row, column, cellX, cellTop, cellWidth, cellHeight);
            double clipX = clockwise ? frame.Top - inkClip.Top : inkClip.Top - inkClip.Height - frame.Top + frame.Height;
            double clipBottom = clockwise ? inkClip.Left - frame.Left : frame.Left + frame.Width - inkClip.Left - inkClip.Width;
            return new OrientedTableCellText(clockwise, left, top, width, offset, layout, textHeight, objectsHeight, firstBaseline, heights,
                alignments, offsets, widths, inkClip, clipX, clipBottom) { Lines = lines };
        }

        private void OmitInvisibleOrientedTableCellLines(OrientedTableCellText text, OfficeAlignment alignment, double leading, double fontSize, PdfStandardFont font) =>
            OmitInvisibleTableCellViewportLines(text.Lines, text.Heights, text.Alignments, text.Offsets, text.Widths, alignment, text.FirstBaseline,
                text.Left, text.Width, text.ClipX, text.ClipBottom, text.InkClip.Height, text.InkClip.Width, leading, fontSize, currentOpts, font);

        /// <summary>Measures and paints quarter-turn cell content in logical coordinates while retaining the physical cell's borders and padding.</summary>
        private void RenderOrientedTableCellContent(TableCellLayout cell, PdfTableStyle style, int row, int column,
            TableCellContentFrame frame, double cellX, double cellTop, double cellWidth, double cellHeight,
            PdfStandardFont font, double fontSize, double leading, double runFontSizeScale, RichParagraphBlock paragraph,
            string structureType, int? markedContentId, bool includeCellObjects = true, OfficeTransform? diagnosticTransform = null) {
            OrientedTableCellText text = PrepareOrientedTableCellText(cell, style, row, column, frame, cellX, cellTop, cellWidth, cellHeight,
                font, fontSize, leading, runFontSizeScale);
            bool clockwise = text.Clockwise;
            double left = text.Left, top = text.Top, width = text.Width, offset = text.Offset, clipX = text.ClipX, clipBottom = text.ClipBottom;
            double textHeight = text.TextHeight, objectsHeight = text.ObjectsHeight, firstBaseline = text.FirstBaseline;
            TableCellTextLayout layout = text.Layout;
            int count = layout.LineCount;
            var lines = text.Lines = StripRichLineLinksWhenCellLinked(text.Lines, cell.LinkUri, cell.LinkDestinationName);
            var (heights, alignments, offsets, widths, inkClip) = (text.Heights, text.Alignments, text.Offsets, text.Widths, text.InkClip);
            OfficeTransform diagnosticTurn = clockwise
                ? new OfficeTransform(0D, -1D, 1D, 0D, frame.Left, frame.Top)
                : new OfficeTransform(0D, 1D, -1D, 0D, frame.Left + frame.Width, frame.Top - frame.Height);
            ReportRichPaintDiagnostics(PaintDiagnosticCodes.TableCell, PaintDiagnosticSource.TableCell(row, column), paragraph,
                lines, heights, firstBaseline, fontSize, leading, left, width,
                new TableCellContentFrame(clipX, clipBottom + inkClip.Width, inkClip.Height, inkClip.Width),
                alignments: alignments, offsets: offsets, widths: widths, baselineFont: font,
                localTransform: diagnosticTurn.Then(diagnosticTransform ?? OfficeTransform.Identity),
                secondClip: new TableCellContentFrame(0D, frame.Width, frame.Height, frame.Width));
            OmitInvisibleOrientedTableCellLines(text, paragraph.Alignment, leading, fontSize, font);
            OfficeTransform transform = clockwise
                ? new OfficeTransform(0D, -1D, 1D, 0D, frame.Left, frame.Top)
                : new OfficeTransform(0D, 1D, -1D, 0D, frame.Left + frame.Width, frame.Top - frame.Height);

            // Physical clipping happens outside the turn, including full-cell viewports.
            int annotationStart = currentPage!.Annotations.Count;
            new ContentStreamBuilder(sb).SaveState().Rectangle(inkClip.Left, inkClip.Top - inkClip.Height, inkClip.Width, inkClip.Height).ClipPath().EndPath();
            try {
                RenderOpaqueEffectGroupInline(transform, () => {
                    double contentTop = frame.Width - top - offset;
                    RenderTableCellParagraphShading(layout, 0, count, left, width, contentTop, null, new TableCellContentFrame(clipX, clipBottom + inkClip.Width, inkClip.Height, inkClip.Width));
                    WriteClippedRichParagraph(sb, paragraph, lines, heights, currentOpts, firstBaseline, fontSize, leading,
                        currentPage!.Annotations, 0D, 0D, frame.Height, frame.Width, left, width,
                        structureType: structureType, markedContentId: markedContentId, structurePage: currentPage,
                        lineAlignments: alignments,
                        lineXOffsets: offsets,
                        lineWidths: widths, baselineFont: font,
                        barClipFrame: new TableCellContentFrame(clipX, clipBottom + inkClip.Width, inkClip.Height, inkClip.Width), suppressInlineAccessibility: _suppressCanvasAccessibilityWrappers);
                    RenderTableCellParagraphBorders(layout, 0, count, left, width, contentTop, null, null);
                    if (includeCellObjects && objectsHeight > 0D)
                        RenderTableCellObjects(currentPage!, cell, MapCellAlignment(paragraph.Alignment), left, width,
                            frame.Width - top - offset - (string.IsNullOrEmpty(cell.Text) ? 0D : textHeight + TableCellCheckBoxGap),
                            pageImage => WriteTableCellViewportImage(pageImage, null), drawShadow: DrawImageShadow);
                });
            } finally {
                new ContentStreamBuilder(sb).RestoreState();
            }
            ClipLinkAnnotations(currentPage!.Annotations, annotationStart, inkClip.Left, inkClip.Top - inkClip.Height,
                inkClip.Width, inkClip.Height, imagesOnly: true);
        }

        private static OfficeAlignment MapCellAlignment(OfficeAlignment alignment) => alignment switch {
            OfficeAlignment.Center => OfficeAlignment.Center,
            OfficeAlignment.Right => OfficeAlignment.Right,
            _ => OfficeAlignment.Left
        };
    }
}
