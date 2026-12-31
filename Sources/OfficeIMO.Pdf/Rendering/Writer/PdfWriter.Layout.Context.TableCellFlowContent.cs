namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>Paints the visible text and objects of one admitted cell fragment; links share its bounded frame.</summary>
        private int RenderFlowTableCellContent(TableBlock table, PdfTableStyle style, TableCellLayout cell,
            TableCellTextLayout lines, int rowIndex, int sourceStartLine, int requestedLineCount,
            double cellX, double cellTop, double cellWidth, double cellHeight, double rowSize,
            double rowLeading, double runFontSizeScale, bool rowUsesBold, bool renderAsHeader,
            bool wholeRowSegment, bool suppressCellObjects, global::OfficeIMO.OfficeColor? textColor,
            int? rowStructureElementIndex, PageStructElement? rowStructureElement = null,
            int? fragmentRowSpan = null, bool includeNamedDestination = true, double? verticalOffsetOverride = null) {
            // Findings of a cell that names its source cell go to the summary, as for canvas tables.
            PdfTableCellDiagnosticAddress? previousCellAddress = _diagnosticCellAddress;
            _diagnosticCellAddress = currentOpts.TableCellDiagnosticSummary != null ? style.DiagnosticCellAddress?.Invoke(rowIndex, cell.Column) : null;
            try {
                return RenderFlowTableCellContentCore(table, style, cell, lines, rowIndex, sourceStartLine, requestedLineCount,
                    cellX, cellTop, cellWidth, cellHeight, rowSize, rowLeading, runFontSizeScale, rowUsesBold, renderAsHeader,
                    wholeRowSegment, suppressCellObjects, textColor, rowStructureElementIndex, rowStructureElement,
                    fragmentRowSpan, includeNamedDestination, verticalOffsetOverride);
            } finally {
                _diagnosticCellAddress = previousCellAddress;
            }
        }

        // Kept out of the cell painter so the painter's frame captures nothing; the closure exists only for viewport cells.
        private Action<PageImage> ViewportImageWriter(TableCellContentFrame clip) => image => WriteTableCellViewportImage(image, clip);

        // Reused by every table cell line painted directly; see CanWriteRichLinesDirectly.
        private ContentStreamBuilder? _directLineClip, _directLineText;

        private int RenderFlowTableCellContentCore(TableBlock table, PdfTableStyle style, TableCellLayout cell,
            TableCellTextLayout lines, int rowIndex, int sourceStartLine, int requestedLineCount,
            double cellX, double cellTop, double cellWidth, double cellHeight, double rowSize,
            double rowLeading, double runFontSizeScale, bool rowUsesBold, bool renderAsHeader,
            bool wholeRowSegment, bool suppressCellObjects, global::OfficeIMO.OfficeColor? textColor,
            int? rowStructureElementIndex, PageStructElement? rowStructureElement,
            int? fragmentRowSpan, bool includeNamedDestination, double? verticalOffsetOverride) {
            int c = cell.Column;
            string headerScope = GetTableCellHeaderScope(style, rowIndex, c, renderAsHeader);
            renderAsHeader = headerScope.Length != 0;
            double textClipBleed = GetTableCellClipBleed(style, currentOpts);
            double cellPadLeft = GetTableCellPaddingLeft(style, rowIndex, c);
            double cellPadRight = GetTableCellPaddingRight(style, rowIndex, c);
            FlowTableCellTextFrame textFrame = PrepareFlowTableCellTextFrame(style, cell, lines, rowIndex,
                sourceStartLine, requestedLineCount, cellX, cellTop, cellWidth, cellHeight, rowSize,
                rowLeading, rowUsesBold, verticalOffsetOverride);
            TableCellContentFrame contentFrame = textFrame.Content;
            double innerW = textFrame.InnerWidth;
            double cellBottom = cellTop - cellHeight;
            OfficeAlignment alignment = GetTableCellAlignment(style, rowIndex, c, cell.ColumnSpan, cell.Text);
            var cellFont = GetTableRowFont(currentOpts, rowUsesBold);
            // A neighboring horizontal cell can continue the row after the
            // turned cell's content has already been painted on its first fragment.
            int visibleLineCount = textFrame.VisibleLineCount;
            double verticalOffset = textFrame.VerticalOffset;
            double visibleTextHeight = textFrame.VisibleTextHeight;

            // Deferred row spans consume only the lines actually admitted and resume the rest.
            // A last row of exact height cuts them instead.
            if (!verticalOffsetOverride.HasValue || style.GrowLastSpannedRow && cell.RowSpan > 1 && visibleLineCount < requestedLineCount)
                ReportFlowTableCellDiagnostics(style, cell, lines, rowIndex, sourceStartLine, requestedLineCount,
                    visibleLineCount, cellX, cellTop, cellWidth, cellHeight, rowLeading, innerW,
                    verticalOffset, includeObjects: !suppressCellObjects);

            double firstBaseline = textFrame.FirstBaseline;

            pageDirty = true;
            MarkRichFonts(cell.Runs, forceBold: rowUsesBold);
            string? linkUri = cell.LinkUri;
            string? linkDestinationName = cell.LinkDestinationName;
            string? linkContents = cell.LinkContents;

            if (sourceStartLine == 0 && includeNamedDestination) {
                AddTableCellNamedDestinationName(cell.NamedDestinationName, cellTop);
            }

            if (cell.TextRotation == 0)
                RenderTableCellParagraphShading(lines, sourceStartLine, visibleLineCount, contentFrame.Left + cellPadLeft, innerW, textFrame.ContentTop,
                    cellBottom, GetTableCellShadingClip(style, GetTableCellInkClipFrame(style, rowIndex, c, cellX, cellTop, cellWidth, cellHeight)));

            int? cellLinkStructElementIndex = null, textStructElementIndex = null;
            if (visibleLineCount > 0) {
                // A cell painted whole reads its laid-out lists as they are; only dropping viewport lines needs copies.
                bool wholeCell = cell.Viewport == null && !style.PreservesPartialLinesInRow(rowIndex) && IsWholeTableCellSlice(lines, sourceStartLine, visibleLineCount);
                var visibleLines = wholeCell ? lines.Lines : SliceTableCellLines(lines, sourceStartLine, visibleLineCount);
                visibleLines = StripRichLineLinksWhenCellLinked(visibleLines, linkUri, linkDestinationName);
                var visibleHeights = wholeCell ? lines.LineHeights : SliceTableCellLineHeights(lines, sourceStartLine, visibleLineCount, rowLeading);
                var visibleAlignments = wholeCell ? lines.LineAlignments : SliceTableCellLineAlignments(lines, sourceStartLine, visibleLineCount);
                var visibleXOffsets = wholeCell ? lines.LineXOffsets : SliceTableCellLineXOffsets(lines, sourceStartLine, visibleLineCount);
                var visibleWidths = wholeCell ? lines.LineWidths : SliceTableCellLineWidths(lines, sourceStartLine, visibleLineCount, innerW);
                TableCellContentFrame inkClip = GetTableCellInkClipFrame(style, rowIndex, c, cellX, cellTop, cellWidth, cellHeight);
                double textClipX = inkClip.Left - textClipBleed;
                double textClipWidth = inkClip.Width + (textClipBleed * 2D);
                if (cell.Viewport == null && !style.ClipTextToCellBounds) ExpandTableCellTextClip(cellX + cellPadLeft, visibleXOffsets, visibleWidths, ref textClipX, ref textClipWidth);
                var paragraph = RichParagraphBlock.ForSnapshot(StripRunLinksWhenCellLinked(cell.Runs, linkUri, linkDestinationName), MapTableCellAlignment(alignment), textColor).InheritRightToLeft(style.IsRightToLeft);
                string structureType = renderAsHeader ? "TH" : "TD";
                int tableColumnSpan = cell.ColumnSpan > 1 ? cell.ColumnSpan : 1;
                int tableRowSpan = fragmentRowSpan ?? (wholeRowSegment && cell.RowSpan > 1 ? cell.RowSpan : 1);
                bool cellHasLinkTarget = HasCellLinkTarget(linkUri, linkDestinationName);
                int? markedContentId;
                string markedStructureType = structureType;
                if (cellHasLinkTarget && emitGeneratedStructure && currentPage != null) {
                    PageStructElement? cellElement = rowStructureElement == null
                        ? null
                        : RegisterStructureContainer(structureType, rowStructureElement, headerScope, tableColumnSpan, tableRowSpan, logicalOrder: style.GetReadingOrder(c));
                    int? cellElementIndex = cellElement == null
                        ? RegisterStructureContainer(structureType, rowStructureElementIndex, headerScope, tableColumnSpan, tableRowSpan, logicalOrder: style.GetReadingOrder(c))
                        : null;
                    markedStructureType = "Link";
                    markedContentId = cellElement == null
                        ? RegisterTextStructureElement(markedStructureType, cellElementIndex)
                        : RegisterTextStructureElement(markedStructureType, cellElement);
                    cellLinkStructElementIndex = FindStructElementIndex(currentPage, markedContentId, markedStructureType);
                } else {
                    markedContentId = rowStructureElement == null
                        ? RegisterTextStructureElement(structureType, rowStructureElementIndex, headerScope, tableColumnSpan, tableRowSpan, logicalOrder: style.GetReadingOrder(c))
                        : RegisterTextStructureElement(structureType, rowStructureElement, headerScope, tableColumnSpan, tableRowSpan, logicalOrder: style.GetReadingOrder(c));
                }

                if (cell.AnchoredImages.Count > 0) textStructElementIndex = FindStructElementIndex(currentPage, markedContentId, markedStructureType);

                if (cell.TextRotation == 0)
                    ReportRichPaintDiagnostics(PaintDiagnosticCodes.TableCell, PaintDiagnosticSource.TableCell(rowIndex, c), paragraph,
                        visibleLines, visibleHeights, firstBaseline, rowSize, rowLeading, contentFrame.Left + cellPadLeft, innerW,
                        new TableCellContentFrame(textClipX, inkClip.Top + textClipBleed, textClipWidth, inkClip.Height + 2D * textClipBleed),
                        alignments: visibleAlignments, offsets: visibleXOffsets, widths: visibleWidths, baselineFont: cellFont);
                if (cell.Viewport != null || style.PreservesPartialLinesInRow(rowIndex))
                    OmitInvisibleTableCellViewportLines(visibleLines, visibleHeights, visibleAlignments, visibleXOffsets, visibleWidths,
                        paragraph.Alignment, firstBaseline, contentFrame.Left + cellPadLeft, innerW,
                        inkClip.Left, inkClip.Top - inkClip.Height, inkClip.Width, inkClip.Height, rowLeading, rowSize, currentOpts, cellFont);
                if (cell.TextRotation != 0)
                    RenderOrientedTableCellContent(cell, style, rowIndex, c, contentFrame, cellX, cellTop, cellWidth, cellHeight, cellFont, rowSize, rowLeading, runFontSizeScale, paragraph, markedStructureType, markedContentId, includeCellObjects: !suppressCellObjects);
                else if (CanWriteRichLinesDirectly(paragraph, visibleLines, markedContentId))
                    WriteClippedRichLinesDirectly(sb, _directLineClip ??= new ContentStreamBuilder(sb), _directLineText ??= new ContentStreamBuilder(sb),
                        paragraph, visibleLines, visibleHeights, currentOpts, firstBaseline, rowSize, rowLeading,
                        textClipX, inkClip.Top - inkClip.Height - textClipBleed, textClipWidth, inkClip.Height + (textClipBleed * 2D),
                        contentFrame.Left + cellPadLeft, innerW, visibleAlignments, visibleXOffsets, visibleWidths, cellFont);
                else
                    WriteClippedRichParagraph(sb, paragraph, visibleLines, visibleHeights, currentOpts, firstBaseline, rowSize, rowLeading, currentPage!.Annotations, textClipX, inkClip.Top - inkClip.Height - textClipBleed, textClipWidth, inkClip.Height + (textClipBleed * 2D), contentFrame.Left + cellPadLeft, innerW, structureType: markedStructureType, markedContentId: markedContentId, structurePage: currentPage, lineAlignments: visibleAlignments, lineXOffsets: visibleXOffsets, lineWidths: visibleWidths, baselineFont: cellFont, barClipFrame: inkClip, suppressInlineAccessibility: _suppressCanvasAccessibilityWrappers);
                PaintInlineFrames();
            }
            if (cell.TextRotation == 0 && !suppressCellObjects && (cell.Images.Count > 0 || cell.CheckBoxes.Count > 0 || cell.FormFields.Count > 0) && sourceStartLine == 0) {
                if (CanRenderTableCellCheckBoxInline(cell, lines, sourceStartLine, visibleLineCount)) {
                    RenderTableCellInlineCheckBox(currentPage!, cell, alignment, lines.Lines[sourceStartLine], cellX + cellPadLeft, innerW, AdjustRichLineBaseline(firstBaseline, lines.Lines[sourceStartLine], currentOpts, rowSize, cellFont));
                } else {
                    double formFieldTop = textFrame.ContentTop - (string.IsNullOrEmpty(cell.Text) ? 0D : visibleTextHeight + TableCellCheckBoxGap);
                    TableCellContentFrame? clip = cell.Viewport == null ? null : new TableCellContentFrame(cellX, cellTop, cellWidth, cellHeight);
                    RenderTableCellObjects(currentPage!, cell, alignment, contentFrame.Left + cellPadLeft, innerW, formFieldTop,
                        clip.HasValue ? ViewportImageWriter(clip.Value) : null, clip,
                        clip.HasValue ? ViewportImageShadowWriter(clip.Value) : DrawImageShadow);
                }
            }

            // Unlike form fields, a picture comes back with every repeat of a header row.
            if (sourceStartLine == 0)
                RenderTableCellAnchoredImages(cell, contentFrame.Left + cellPadLeft, textFrame.ContentTop, textStructElementIndex);
            if (cell.TextRotation == 0) {
                // A row of a fixed height cuts its text, and with it the border below the text.
                RenderTableCellParagraphBorders(lines, sourceStartLine, visibleLineCount, contentFrame.Left + cellPadLeft, innerW, textFrame.ContentTop,
                    cellBottom, style.PreservesPartialLinesInRow(rowIndex) ? GetTableCellInkClipFrame(style, rowIndex, c, cellX, cellTop, cellWidth, cellHeight) : null);
                RenderTableCellParagraphDrawings(lines, sourceStartLine, visibleLineCount, contentFrame.Left + cellPadLeft, textFrame.ContentTop, cellTop,
                    GetTableCellAnchorArea(cell, innerW));
            }

            if (HasCellLinkTarget(linkUri, linkDestinationName) && (cell.TextRotation == 0 || sourceStartLine == 0)) {
                if (visibleLineCount == 0 && emitGeneratedStructure && currentPage != null) {
                    string structureType = renderAsHeader ? "TH" : "TD";
                    int rowSpan = fragmentRowSpan ?? (wholeRowSegment ? cell.RowSpan : 1);
                    if (rowStructureElement == null) {
                        int? cellIndex = RegisterStructureContainer(structureType, rowStructureElementIndex,
                            headerScope, cell.ColumnSpan, rowSpan, logicalOrder: style.GetReadingOrder(c));
                        cellLinkStructElementIndex = RegisterStructureContainer("Link", cellIndex);
                    } else {
                        PageStructElement? cellElement = RegisterStructureContainer(structureType, rowStructureElement,
                            headerScope, cell.ColumnSpan, rowSpan, logicalOrder: style.GetReadingOrder(c));
                        PageStructElement? linkElement = RegisterStructureContainer("Link", cellElement);
                        if (linkElement != null) cellLinkStructElementIndex = currentPage.StructElements.IndexOf(linkElement);
                    }
                }
                double x1 = cellX + cellPadLeft - textClipBleed;
                double x2 = cellX + cellWidth - cellPadRight + textClipBleed;
                double linkCellHeight = cellHeight;
                double y1 = cellTop - linkCellHeight - textClipBleed;
                double y2 = cellTop + textClipBleed;
                currentPage!.Annotations.Add(new LinkAnnotation { X1 = x1, Y1 = y1, X2 = x2, Y2 = y2, Uri = linkUri, DestinationName = linkDestinationName, Contents = linkContents ?? cell.Text, StructElementIndex = cellLinkStructElementIndex });
            }
            return visibleLineCount;
        }

        /// <summary>
        /// Paints the pictures anchored to the cell's first paragraph. Like Word, they take no room in the row, may
        /// extend past the cell, and stand below the table's fills and borders when they are behind the text.
        /// </summary>
        private void RenderTableCellAnchoredImages(TableCellLayout cell, double contentLeft, double contentTop, int? parentStructElementIndex) {
            foreach (PdfTableCellImage image in cell.AnchoredImages) {
                PdfTableCellImageAnchor anchor = image.Anchor!.Value;
                ImageBlock block = image.ToImageBlock(OfficeAlignment.Left);
                PageImage pageImage = CreatePageImage(block, block.Style!, contentLeft + anchor.X,
                    contentTop - anchor.Y - block.Height, block.Width, block.Height);
                if (anchor.BehindText) {
                    pageImage.InlineDrawToken = AllocateInlineImageDrawToken(currentPage!);
                    behindTextCanvases.Add((anchor.ZOrder, pageImage.InlineDrawToken));
                } else {
                    pageImage.IsForeground = true;
                    pageImage.ForegroundZOrder = anchor.ZOrder;
                }
                currentPage!.Images.Add(pageImage);
                if (!string.IsNullOrWhiteSpace(pageImage.AlternativeText)) {
                    pageImage.MarkedContentId = RegisterFigureStructureElement(pageImage.AlternativeText!, parentStructElementIndex);
                    pageImage.StructElementIndex = FindStructElementIndex(currentPage, pageImage.MarkedContentId, "Figure");
                }
                PdfWriter.AddImageLinkAnnotation(currentPage.Annotations, pageImage, image.LinkUri, image.LinkContents, null);
                pageDirty = true;
            }
        }
    }
}
