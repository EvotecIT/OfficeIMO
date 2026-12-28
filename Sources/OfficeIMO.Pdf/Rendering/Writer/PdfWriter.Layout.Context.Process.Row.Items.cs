using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private List<List<ColItem>> BuildRowColumnItems(RowBlock row, double[] columnWidths) {
            var columns = new List<List<ColItem>>(row.Columns.Count);
            for (int index = 0; index < row.Columns.Count; index++) {
                columns.Add(BuildColumnItems(row.Columns[index].Blocks, columnWidths[index], 0D));
            }
            return columns;
        }

        private List<ColItem> BuildColumnItems(IReadOnlyList<IPdfBlock> blocks, double columnWidth, double columnXOffset, double reservedImageHeight = 0D) {
            var items = new System.Collections.Generic.List<ColItem>();
            int nextListGroupId = 1;
            foreach (var cb in blocks) {
                if (cb is FlowBlock { Options.Occurrence: not PdfFlowOccurrence.Default } occurrence) {
                    if (TryAddColumnOccurrence(items, occurrence, columnWidth, columnXOffset)) continue;
                }
                if (TryAddColumnGroup(items, cb, columnWidth, columnXOffset, reservedImageHeight)) continue;
                int firstItemIndex = items.Count;
                if (cb is HeadingBlock hb2) {
                    PdfHeadingStyle? headingStyle = ResolveHeadingStyle(hb2, currentOpts);
                    double size = GetHeadingFontSize(hb2, headingStyle);
                    double leading = GetHeadingLeading(headingStyle, size);
                    global::OfficeIMO.OfficeColor? headingColor = hb2.Color ?? headingStyle?.Color;
                    System.Collections.Generic.IReadOnlyList<PdfTextRun> headingRuns = CreateHeadingTextRuns(hb2, headingStyle, headingColor);
                    var wrap = WrapRichHeadingRuns(headingRuns, columnWidth, size, ChooseNormal(currentOpts.DefaultFont), leading, null, DefaultParagraphTabStopWidth, currentOpts, headingStyle, hb2.Alignment, cancellationToken: cancellationToken);
                    items.Add(new ColHead {
                        Block = hb2,
                        Runs = headingRuns,
                        Lines = wrap.Lines,
                        Heights = wrap.LineHeights,
                        Leading = leading,
                        Size = size,
                        SpacingBefore = (headingStyle?.SpacingBefore.GetValueOrDefault().ToPoints()) ?? 0D,
                        SpacingAfter = GetHeadingSpacingAfter(headingStyle, leading),
                        Bold = GetHeadingBold(headingStyle),
                        ApplySpacingBeforeAtTop = headingStyle?.ApplySpacingBeforeAtTop ?? false,
                        KeepWithNext = headingStyle?.KeepWithNext ?? true,
                        Color = headingColor
                    });
                } else if (cb is RichParagraphBlock rpb2) {
                    PdfParagraphStyle? paragraphStyle = EffectiveParagraphStyle(rpb2);
                    double size = paragraphStyle?.FontSize?.ToPoints() ?? currentOpts.DefaultFontSize.ToPoints();
                    double leading = GetParagraphLeading(paragraphStyle, size);
                    var textFrame = GetParagraphTextFrame(paragraphStyle, 0, columnWidth);
                    var wrap = WrapRichRunsCoreWithFirstLineOrigin(rpb2.Runs, textFrame.Width, size, ChooseNormal(currentOpts.DefaultFont), leading, textFrame.FirstLineWidth, textFrame.Width - textFrame.FirstLineWidth, GetParagraphTabStopWidth(paragraphStyle), currentOpts, GetParagraphTabStops(paragraphStyle, columnWidth), lineSpacing: paragraphStyle?.LayoutLineSpacing, textWhitespaceMode: paragraphStyle?.TextWhitespaceMode, wordJustificationMode: paragraphStyle?.WordCompressionMode(rpb2.Alignment), cancellationToken: cancellationToken);
                    items.Add(new ColPar { Block = rpb2, Lines = wrap.Lines, Heights = wrap.LineHeights, Leading = leading, Size = size, XOffset = textFrame.X, TextWidth = textFrame.Width, FirstLineXOffset = textFrame.FirstLineX, FirstLineTextWidth = textFrame.FirstLineWidth });
                } else if (cb is PdfListBlock list) {
                    PreparedListLayout prepared = PrepareListLayout(
                        list,
                        columnWidth,
                        currentOpts.DefaultFontSize.ToPoints(),
                        topLevelSpacing: false);
                    int listGroupId = nextListGroupId++;
                    var listItems = new System.Collections.Generic.List<ColListItem>(prepared.Items.Count);
                    global::OfficeIMO.OfficeColor? listColor = list.Color ?? prepared.Style?.Color;
                    for (int itemIndex = 0; itemIndex < prepared.Items.Count; itemIndex++) {
                        cancellationToken.ThrowIfCancellationRequested();
                        PreparedListItem preparedItem = prepared.Items[itemIndex];
                        PdfListItem item = preparedItem.Item;
                        TableCellTextLayout layout = preparedItem.TextLayout;
                        var markerPlacement = GetListMarkerPlacement(prepared, preparedItem);
                        listItems.Add(new ColListItem {
                            ListNumbering = ResolveListNumbering(list),
                            Runs = item.Runs,
                            Lines = layout.Lines,
                            Heights = layout.LineHeights,
                            Marker = preparedItem.Marker,
                            MarkerFallback = preparedItem.MarkerFallback,
                            MarkerFont = prepared.MarkerFont,
                            MarkerNamedFont = prepared.MarkerNamedFont,
                            MarkerFeatureSettings = prepared.Style?.MarkerFeatureSettings,
                            MarkerSize = prepared.MarkerSize,
                            MarkerColor = prepared.Style?.MarkerColor ?? listColor,
                            MarkerXOffset = markerPlacement.X,
                            MarkerWidth = markerPlacement.Width,
                            MarkerAlignment = markerPlacement.Align,
                            TextXOffset = prepared.TextX,
                            IsRightToLeft = list.IsRightToLeft,
                            TextWidth = prepared.AlignmentWidth,
                            TextAlignment = list.Alignment,
                            TextStyle = prepared.TextStyle,
                            Color = listColor,
                            Leading = prepared.Leading,
                            Size = prepared.Size,
                            SpacingBefore = itemIndex == 0 ? prepared.SpacingBefore : 0D,
                            SpacingAfter = itemIndex == prepared.Items.Count - 1 ? prepared.SpacingAfter : prepared.ItemSpacing,
                            BookmarkName = item.BookmarkName,
                            BookmarkAliases = item.BookmarkAliases,
                            ListGroupId = listGroupId
                        });
                    }

                    if ((prepared.Style?.KeepTogether == true || prepared.Style?.KeepWithNext == true) && listItems.Count > 0) {
                        double listGroupHeight = 0D;
                        foreach (ColListItem listItem in listItems) {
                            listGroupHeight += listItem.SpacingBefore + MeasureRichLinesHeight(listItem.Heights, listItem.Lines.Count, listItem.Leading) + listItem.SpacingAfter;
                        }

                        if (prepared.Style?.KeepTogether == true) {
                            listItems[0].IsFirstInKeepGroup = true;
                            foreach (ColListItem listItem in listItems) {
                                listItem.KeepTogether = true;
                                listItem.KeepGroupHeight = listGroupHeight;
                                listItem.KeepGroupItemCount = listItems.Count;
                            }
                        }

                        if (prepared.Style?.KeepWithNext == true) {
                            listItems[0].IsFirstInKeepWithNextGroup = true;
                            foreach (ColListItem listItem in listItems) {
                                listItem.KeepWithNext = true;
                                listItem.KeepWithNextGroupItemCount = listItems.Count;
                                listItem.KeepWithNextGroupHeight = listGroupHeight;
                            }
                        }
                    }

                    items.AddRange(listItems);
                } else if (cb is TableBlock tb2) {
                    PdfTableStyle style = tb2.GetLayoutStyle(currentOpts);
                    if (style.Position != null) throw new NotSupportedException("Positioned tables are not supported in row columns. Place the table in document flow or remove Position.");
                    ThrowIfTablePageSummaryUnsupported(style, "row columns");
                    int cols = GetTableColumnCount(tb2);
                    if (cols == 0) {
                        continue;
                    }

                    double padLeft = GetTableCellPaddingLeft(style);
                    double padRight = GetTableCellPaddingRight(style);
                    double padTop = GetTableCellPaddingTop(style);
                    double padBottom = GetTableCellPaddingBottom(style);
                    double cellSpacing = GetTableCellSpacing(style);
                    double columnGap = cellSpacing;
                    double tableRowGap = cellSpacing;
                    double size = currentOpts.DefaultFontSize.ToPoints();
                    ValidateTableRoleRowCounts(style, tb2.Rows.Count);
                    int headerRowCount = style.HeaderRowCount;
                    int repeatHeaderRowCount = GetTableRepeatHeaderRowCount(style);
                    int footerRowCount = style.FooterRowCount;
                    int footerStartRowIndex = tb2.Rows.Count - footerRowCount;
                    ValidateTableCellStyleCoordinates(style, tb2, cols);
                    ValidateTableColumnStyleBounds(style, cols);
                    ValidateTableRowStyleBounds(style, tb2.Rows.Count);
                    ValidateTableRowSpansWithinRoleBoundaries(tb2, cols, headerRowCount, footerStartRowIndex);
                    style = PreparePairedTableBorders(tb2, style);
                    TableColumnLayout preparedColumns = ResolveTableColumnLayout(
                        tb2,
                        currentOpts,
                        style,
                        GetTableColumnCount(tb2),
                        columnWidth,
                        size,
                        headerRowCount,
                        footerStartRowIndex);
                    double[] colPixel = preparedColumns.Widths;
                    double tableWidth = preparedColumns.Width;

                    PreparedFlowTableRows preparedRows = PrepareFlowTableRows(tb2, style, cols, colPixel,
                        columnGap, tableRowGap, headerRowCount, footerStartRowIndex);
                    TableCellTextLayout[][] rowLines = preparedRows.Lines;
                    int[] rowLineCounts = preparedRows.LineCounts;
                    double[] rowHeights = preparedRows.Heights;
                    double[] rowLeadings = preparedRows.Leadings;
                    double[] rowSizes = preparedRows.Sizes;
                    double[] rowRunFontSizeScales = preparedRows.RunFontSizeScales;
                    bool[] rowBold = preparedRows.Bold;

                    System.Collections.Generic.IReadOnlyList<PdfTextRun>? captionRuns = null;
                    System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>>? captionLines = null;
                    System.Collections.Generic.List<double>? captionLineHeights = null;
                    double captionLeading = 0;
                    double captionHeight = 0;
                    if (!string.IsNullOrWhiteSpace(style.Caption)) {
                        double captionSize = style.CaptionFontSize?.ToPoints() ?? size;
                        captionLeading = captionSize * 1.25;
                        var captionFont = ChooseNormal(currentOpts.DefaultFont);
                        captionRuns = new[] { PdfTextRun.Create(style.Caption!, style.CaptionColor, global::OfficeIMO.OfficeLength.Points(captionSize)) };
                        var captionWrap = WrapRichRunsCore(captionRuns, tableWidth, captionSize, captionFont, captionLeading, null, DefaultParagraphTabStopWidth, currentOpts, cancellationToken: cancellationToken);
                        captionLines = captionWrap.Lines;
                        captionLineHeights = captionWrap.LineHeights;
                        captionHeight = MeasureRichLinesHeight(captionLineHeights, captionLines.Count, captionLeading) + style.CaptionSpacingAfter.ToPoints();
                        double firstRowHeight = rowHeights.Length > 0 ? rowHeights[0] : 0;
                        double maxContentHeightForCaption = currentOpts.PageHeight.ToPoints() - currentOpts.MarginTop.ToPoints() - currentOpts.MarginBottom.ToPoints();
                        if (captionHeight + firstRowHeight > maxContentHeightForCaption + 0.001) {
                            throw new ArgumentException("Table caption and first row exceed the available page content height.");
                        }
                    }

                    items.Add(new ColTable { Block = tb2, Style = style, PreparedRows = preparedRows, SpanFlow = new TableSpanFlow(tb2, style, cols, headerRowCount, footerStartRowIndex), Columns = cols, ColumnWidths = colPixel, RowLines = rowLines, RowLineCounts = rowLineCounts, RowHeights = rowHeights, RowLeadings = rowLeadings, RowSizes = rowSizes, RowRunFontSizeScales = rowRunFontSizeScales, RowBold = rowBold, Width = tableWidth, Size = size, HeaderRowCount = headerRowCount, RepeatHeaderRowCount = repeatHeaderRowCount, FooterStartRowIndex = footerStartRowIndex, CaptionRuns = captionRuns, CaptionLines = captionLines, CaptionLineHeights = captionLineHeights, CaptionLeading = captionLeading, CaptionHeight = captionHeight });
                } else if (cb is HorizontalRuleBlock hr2) {
                    items.Add(new ColRule { Block = hr2 });
                } else if (cb is ImageBlock ib2) {
                    PdfImageStyle imageStyle = ResolveImageStyle(ib2, currentOpts);
                    double spacingBefore = imageStyle.SpacingBefore.ToPoints();
                    var imageBox = ResolveImageFlowBox(ib2, imageStyle, columnWidth, spacingBefore, imageStyle.SpacingAfter.ToPoints(), reservedImageHeight);
                    items.Add(new ColImg { Block = ib2, Style = imageStyle, Width = imageBox.Width, Height = imageBox.Height });
                } else if (cb is ShapeBlock sb2) {
                    items.Add(new ColShape { Block = sb2 });
                } else if (cb is DrawingBlock db2) {
                    items.Add(new ColDrawing { Block = db2 });
                } else if (cb is TransformBlock transform2) {
                    items.Add(new ColTransform { Block = transform2 });
                } else if (cb is PagedFlowBlock pagedFlow2) {
                    items.Add(new ColPagedFlow { Block = pagedFlow2 });
                } else if (cb is FormFieldBlock field2) {
                    items.Add(new ColForm { Block = field2 });
                } else if (cb is TextAnnotationBlock || cb is FreeTextAnnotationBlock || cb is HighlightAnnotationBlock) {
                    items.Add(new ColAnnotation { Block = cb });
                } else if (cb is BookmarkBlock bookmark2) {
                    items.Add(new ColBookmark { Block = bookmark2 });
                } else if (cb is SpacerBlock spacer2) {
                    items.Add(new ColSpacer { Block = spacer2 });
                } else {
                    throw new NotSupportedException("This content requires a page-level layout and cannot be placed inside a row column.");
                }
                for (int itemIndex = firstItemIndex; itemIndex < items.Count; itemIndex++) {
                    items[itemIndex].ColumnXOffset = columnXOffset;
                    items[itemIndex].ColumnWidth = columnWidth;
                }
            }
            return items;
        }

        private double MeasureColKeepWithNextChainHeight(System.Collections.Generic.List<ColItem> items, int startIndex) {
            if ((uint)startIndex >= (uint)items.Count) {
                return 0D;
            }

            if (!rowColumnKeepChainHeights.TryGetValue(items, out double[]? heights)) {
                heights = BuildColKeepWithNextChainHeights(items);
                rowColumnKeepChainHeights.Add(items, heights);
            }

            return heights[startIndex];
        }

        private double[] BuildColKeepWithNextChainHeights(System.Collections.Generic.List<ColItem> items) {
            var heights = new double[items.Count];
            for (int itemIndex = items.Count - 1; itemIndex >= 0; itemIndex--) {
                ColItem item = items[itemIndex];
                if (item is ColGroupEnd end) {
                    heights[itemIndex] = end.Group.Style?.BottomPadding ?? 0D;
                    continue;
                }
                if (item is ColGroupStart start) {
                    ColumnGroup group = start.Group;
                    var measurement = MeasureColumnGroup(group, 1D);
                    double fullHeight = measurement.PaintExtent;
                    int following = itemIndex + group.ItemCount;
                    heights[itemIndex] = group.KeepTogether || group.Style?.KeepWithNext == true
                        ? fullHeight : MeasureColItemFirstVisualHeight(item);
                    if (group.Style?.KeepWithNext == true && following < items.Count)
                        heights[itemIndex] = Math.Max(fullHeight, measurement.FlowAdvance + heights[following]);
                    continue;
                }
                if (item is ColBookmark) {
                    heights[itemIndex] = itemIndex + 1 < items.Count ? heights[itemIndex + 1] : 0D;
                    continue;
                }

                bool keepWithNext = ColItemKeepsWithNext(item);
                int nextItemIndex = itemIndex + 1;
                double itemHeight;
                if (keepWithNext && item is ColListItem listItem && listItem.IsFirstInKeepWithNextGroup) {
                    double spacingBefore = ResolveColumnSpacingBefore(listItem.SpacingBefore, 1D);
                    itemHeight = listItem.KeepWithNextGroupHeight - listItem.SpacingBefore + spacingBefore;
                    nextItemIndex += Math.Max(0, listItem.KeepWithNextGroupItemCount - 1);
                } else {
                    itemHeight = keepWithNext
                        ? MeasureColItemFullHeight(item, 1D)
                        : MeasureColItemFirstVisualHeight(item);
                }

                double paintHeight = keepWithNext && item is ColTable table
                    ? MeasureColumnTablePaintHeight(table, 1D) : itemHeight;
                if (keepWithNext && nextItemIndex < items.Count) itemHeight += heights[nextItemIndex];
                itemHeight = Math.Max(paintHeight, itemHeight);

                heights[itemIndex] = itemHeight;
            }

            return heights;
        }

        private bool ColItemKeepsWithNext(ColItem item) {
            if (item is ColPar paragraph) {
                return EffectiveParagraphStyle(paragraph.Block)?.KeepWithNext == true;
            }

            if (item is ColHead heading) {
                return heading.KeepWithNext;
            }

            if (item is ColListItem listItem) {
                return listItem.KeepWithNext && listItem.IsFirstInKeepWithNextGroup;
            }


            if (item is ColTable table) {
                return table.Style.KeepWithNext;
            }

            if (item is ColRule rule) {
                return ResolveHorizontalRuleStyle(rule.Block, currentOpts).KeepWithNext;
            }

            if (item is ColImg image) {
                return image.Style.KeepWithNext;
            }

            if (item is ColShape shape) {
                return ResolveDrawingStyle(shape.Block, currentOpts).KeepWithNext;
            }

            if (item is ColDrawing drawing) {
                return ResolveDrawingStyle(drawing.Block, currentOpts).KeepWithNext;
            }

            if (item is ColTransform transform) {
                return transform.Block.KeepWithNext;
            }

            return false;
        }

        private double MeasureColItemFullHeight(ColItem item, double consumedBefore) {
            if (item is ColGroupStart groupStart) {
                return ResolveColumnSpacingBefore((groupStart.Group.Style?.SpacingBefore.ToPoints()) ?? 0D, consumedBefore) + (groupStart.Group.Style?.TopPadding ?? 0D);
            }
            if (item is ColGroupEnd groupEnd) {
                return (groupEnd.Group.Style?.BottomPadding ?? 0D) + ((groupEnd.Group.Style?.SpacingAfter.ToPoints()) ?? 0D);
            }
            if (item is ColPar paragraph) {
                PdfParagraphStyle? paragraphStyle = EffectiveParagraphStyle(paragraph.Block);
                return ResolveColumnSpacingBefore(GetParagraphSpacingBefore(paragraphStyle), consumedBefore) + paragraph.Heights.Sum() + GetParagraphSpacingAfter(paragraphStyle, paragraph.Leading);
            }

            if (item is ColHead heading) {
                return ResolveColumnSpacingBefore(heading.SpacingBefore, consumedBefore) + MeasureRichLinesHeight(heading.Heights, heading.Lines.Count, heading.Leading) + heading.SpacingAfter;
            }

            if (item is ColListItem listItem) {
                return ResolveColumnSpacingBefore(listItem.SpacingBefore, consumedBefore) + MeasureRichLinesHeight(listItem.Heights, listItem.Lines.Count, listItem.Leading) + listItem.SpacingAfter;
            }


            if (item is ColTable table) {
                double height = MeasureColumnTablePaintHeight(table, consumedBefore);
                return RestoresMeasuredTableFlow(table.Style, height, GetMaximumBlockContinuationHeight() - consumedBefore)
                    ? 0D : height;
            }

            if (item is ColRule rule) {
                PdfHorizontalRuleStyle ruleStyle = ResolveHorizontalRuleStyle(rule.Block, currentOpts);
                ValidateHorizontalRule(ruleStyle);
                return ResolveColumnSpacingBefore(ruleStyle.SpacingBefore.ToPoints(), consumedBefore) + ruleStyle.FrameHeight + ruleStyle.SpacingAfter.ToPoints();
            }

            if (item is ColImg image) {
                PdfImageStyle imageStyle = image.Style;
                return ResolveColumnSpacingBefore(imageStyle.SpacingBefore.ToPoints(), consumedBefore) + image.Height + imageStyle.SpacingAfter.ToPoints();
            }

            if (item is ColShape shape) {
                PdfDrawingStyle shapeStyle = ResolveDrawingStyle(shape.Block, currentOpts);
                return ResolveColumnSpacingBefore(shapeStyle.SpacingBefore.ToPoints(), consumedBefore) + shape.Block.Shape.Height + shapeStyle.SpacingAfter.ToPoints();
            }

            if (item is ColDrawing drawing) {
                PdfDrawingStyle drawingStyle = ResolveDrawingStyle(drawing.Block, currentOpts);
                var box = ResolveDrawingFlowBox(drawing.Block, drawingStyle, drawing.ColumnWidth);
                return ResolveColumnSpacingBefore(drawingStyle.SpacingBefore.ToPoints(), consumedBefore) + box.Height + drawingStyle.SpacingAfter.ToPoints();
            }

            if (item is ColTransform transform) {
                return ResolveColumnSpacingBefore(transform.Block.SpacingBefore, consumedBefore) + MeasureColumnTransformHeight(transform, smallest: false);
            }

            if (item is ColPagedFlow pagedFlow) return MeasurePagedFlow(pagedFlow.Block, pagedFlow.ColumnWidth).Height;

            if (item is ColRepeat repeat) {
                return repeat.Height;
            }

            if (item is ColForm form) {
                return ResolveColumnSpacingBefore(form.Block.SpacingBefore, consumedBefore) + form.Block.Height + form.Block.SpacingAfter;
            }

            if (item is ColAnnotation annotation) {
                return ResolveColumnSpacingBefore(GetAnnotationSpacingBefore(annotation.Block), consumedBefore) + GetAnnotationHeight(annotation.Block) + GetAnnotationSpacingAfter(annotation.Block);
            }

            if (item is ColSpacer spacerItem) {
                return spacerItem.Block.Height;
            }

            return 0D;
        }

        private double MeasureColItemFirstVisualHeight(ColItem item) {
            if (item is ColGroupStart groupStart) {
                return ((groupStart.Group.Style?.SpacingBefore.ToPoints()) ?? 0D) + (groupStart.Group.Style?.TopPadding ?? 0D) + MeasureColumnGroupFirstVisualHeight(groupStart.Group);
            }
            if (item is ColGroupEnd groupEnd) return groupEnd.Group.Style?.BottomPadding ?? 0D;
            if (item is ColPar paragraph) {
                PdfParagraphStyle? paragraphStyle = EffectiveParagraphStyle(paragraph.Block);
                return GetParagraphSpacingBefore(paragraphStyle) + (paragraph.Heights.Count == 0 ? 0D : paragraph.Heights[0]);
            }

            if (item is ColHead heading) {
                return heading.SpacingBefore + (heading.Lines.Count == 0 ? 0D : GetRichLineHeight(heading.Heights, 0, heading.Leading));
            }

            if (item is ColListItem listItem) {
                return listItem.SpacingBefore + (listItem.Lines.Count == 0 ? 0D : GetRichLineHeight(listItem.Heights, 0, listItem.Leading));
            }


            if (item is ColTable table) {
                double firstRowHeight = table.RowHeights.Length == 0 ? 0D : table.RowHeights[0];
                double headerGroup = MeasureTableHeaderFirstBodyHeight(table.Style, table.RowHeights, GetTableCellSpacing(table.Style),
                    row => MeasureColTableFirstLegalRowFragmentHeight(table, row, GetMeasuredContinuationFrameHeight()));
                if (headerGroup > 0D) firstRowHeight = headerGroup;
                return table.Style.SpacingBefore.ToPoints() + table.CaptionHeight + firstRowHeight;
            }

            if (item is ColRule rule) {
                PdfHorizontalRuleStyle ruleStyle = ResolveHorizontalRuleStyle(rule.Block, currentOpts);
                return ruleStyle.SpacingBefore.ToPoints() + ruleStyle.FrameHeight + ruleStyle.SpacingAfter.ToPoints();
            }

            if (item is ColImg image) {
                PdfImageStyle imageStyle = image.Style;
                return imageStyle.SpacingBefore.ToPoints() + image.Height + imageStyle.SpacingAfter.ToPoints();
            }

            if (item is ColShape shape) {
                PdfDrawingStyle shapeStyle = ResolveDrawingStyle(shape.Block, currentOpts);
                return shapeStyle.SpacingBefore.ToPoints() + shape.Block.Shape.Height + shapeStyle.SpacingAfter.ToPoints();
            }

            if (item is ColDrawing drawing) {
                PdfDrawingStyle drawingStyle = ResolveDrawingStyle(drawing.Block, currentOpts);
                var box = ResolveDrawingFlowBox(drawing.Block, drawingStyle, drawing.ColumnWidth);
                return drawingStyle.SpacingBefore.ToPoints() + box.Height + drawingStyle.SpacingAfter.ToPoints();
            }

            if (item is ColTransform transform) {
                return transform.Block.SpacingBefore + MeasureColumnTransformHeight(transform, smallest: true);
            }

            if (item is ColPagedFlow pagedFlow) return MeasurePagedFlow(pagedFlow.Block, pagedFlow.ColumnWidth).FirstPieceHeight;

            if (item is ColRepeat repeat) {
                return repeat.Height;
            }

            if (item is ColForm form) {
                return form.Block.SpacingBefore + form.Block.Height + form.Block.SpacingAfter;
            }

            if (item is ColAnnotation annotation) {
                return GetAnnotationSpacingBefore(annotation.Block) + GetAnnotationHeight(annotation.Block) + GetAnnotationSpacingAfter(annotation.Block);
            }

            if (item is ColSpacer spacerItem) {
                return spacerItem.Block.Height;
            }

            return 0D;
        }

        private static double GetAnnotationWidth(IPdfBlock block) => block switch {
            TextAnnotationBlock annotation => annotation.Width,
            FreeTextAnnotationBlock annotation => annotation.Width,
            HighlightAnnotationBlock annotation => annotation.Width,
            _ => throw new ArgumentException("Unsupported annotation block.", nameof(block))
        };

        private static double GetAnnotationHeight(IPdfBlock block) => block switch {
            TextAnnotationBlock annotation => annotation.Height,
            FreeTextAnnotationBlock annotation => annotation.Height,
            HighlightAnnotationBlock annotation => annotation.Height,
            _ => throw new ArgumentException("Unsupported annotation block.", nameof(block))
        };

        private static double GetAnnotationSpacingBefore(IPdfBlock block) => block switch {
            TextAnnotationBlock annotation => annotation.SpacingBefore,
            FreeTextAnnotationBlock annotation => annotation.SpacingBefore,
            HighlightAnnotationBlock annotation => annotation.SpacingBefore,
            _ => throw new ArgumentException("Unsupported annotation block.", nameof(block))
        };

        private static double GetAnnotationSpacingAfter(IPdfBlock block) => block switch {
            TextAnnotationBlock annotation => annotation.SpacingAfter,
            FreeTextAnnotationBlock annotation => annotation.SpacingAfter,
            HighlightAnnotationBlock annotation => annotation.SpacingAfter,
            _ => throw new ArgumentException("Unsupported annotation block.", nameof(block))
        };

        private static OfficeAlignment GetAnnotationAlign(IPdfBlock block) => block switch {
            TextAnnotationBlock annotation => annotation.Alignment,
            FreeTextAnnotationBlock annotation => annotation.Alignment,
            HighlightAnnotationBlock annotation => annotation.Alignment,
            _ => throw new ArgumentException("Unsupported annotation block.", nameof(block))
        };

    }
}
