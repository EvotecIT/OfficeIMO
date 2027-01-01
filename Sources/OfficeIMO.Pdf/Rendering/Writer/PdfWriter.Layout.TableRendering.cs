using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static bool CanRenderTableCellCheckBoxInline(TableCellLayout cell, TableCellTextLayout layout, int startLine, int lineCount) =>
        startLine == 0 &&
        lineCount > 0 &&
        cell.Images.Count == 0 &&
        cell.FormFields.Count == 0 &&
        cell.CheckBoxes.Count == 1 &&
        !string.IsNullOrWhiteSpace(cell.Text) &&
        layout.Lines.Count == 1 &&
        layout.Lines[0].Count > 0;

    private static void RenderTableCellInlineCheckBox(LayoutResult.Page page, TableCellLayout cell, OfficeAlignment alignment, System.Collections.Generic.IReadOnlyList<RichSeg> line, double textX, double innerWidth, double baselineY) {
        PdfTableCellCheckBox checkBox = cell.CheckBoxes[0];
        double size = checkBox.Size.ToPoints();
        double lineWidth = MeasureRichLineWidth(line);
        double lineX = alignment switch {
            OfficeAlignment.Center => textX + System.Math.Max(0D, (innerWidth - lineWidth) / 2D),
            OfficeAlignment.Right => textX + System.Math.Max(0D, innerWidth - lineWidth),
            _ => textX
        };
        double x = System.Math.Min(textX + System.Math.Max(0D, innerWidth - size), lineX + lineWidth + TableCellCheckBoxGap);
        double topY = baselineY + (size * 0.75D);
        page.FormFields.Add(new FormFieldAnnotation {
            X1 = x,
            Y1 = topY - size,
            X2 = x + size,
            Y2 = topY,
            Kind = FormFieldAnnotationKind.CheckBox,
            Name = checkBox.Name,
            Value = checkBox.IsChecked ? checkBox.CheckedValueName : "Off",
            IsChecked = checkBox.IsChecked,
            CheckedValueName = checkBox.CheckedValueName,
            Style = checkBox.Style
        });
    }

    private static void RenderTableCellObjects(
        LayoutResult.Page page,
        TableCellLayout cell,
        OfficeAlignment alignment,
        double textX,
        double innerWidth,
        double topY,
        System.Action<PageImage>? onImageAdded = null,
        TableCellContentFrame? clipFrame = null,
        System.Action<PageImage, OfficeShadow?>? drawShadow = null) {
        double yCursor = topY;
        int objectCount = 0;
        for (int index = 0; index < cell.Images.Count; index++) {
            PdfTableCellImage image = cell.Images[index];
            if (objectCount > 0) {
                yCursor -= TableCellCheckBoxGap;
            }

            OfficeAlignment imageAlign = image.Style?.Alignment ?? MapTableCellAlignment(alignment);
            ImageBlock block = image.ToImageBlock(imageAlign);
            PdfImageStyle imageStyle = block.Style ?? new PdfImageStyle {
                Alignment = imageAlign
            };
            PdfDocument.ValidateImageStyleForBox(imageStyle, block.Width, block.Height, nameof(image.Style));
            PdfDocument.ValidateImageFitDimensions(block.Info, imageStyle.Fit, nameof(image.Style));
            var imageBox = ResolveTableCellImageBox(image, innerWidth);
            double x = imageStyle.Alignment switch {
                OfficeAlignment.Center => textX + System.Math.Max(0D, (innerWidth - imageBox.Width) / 2D),
                OfficeAlignment.Right => textX + System.Math.Max(0D, innerWidth - imageBox.Width),
                _ => textX
            };
            PageImage pageImage = CreatePageImage(block, imageStyle, x, yCursor - imageBox.Height, imageBox.Width, imageBox.Height);
            bool visible = true;
            if (clipFrame.HasValue) {
                GetImageAnnotationBounds(pageImage, out double imageLeft, out double imageBottom, out double imageRight, out double imageTop);
                visible = imageRight > imageLeft && imageTop > imageBottom
                    && imageRight > clipFrame.Value.Left && imageLeft < clipFrame.Value.Left + clipFrame.Value.Width
                    && imageTop > clipFrame.Value.Top - clipFrame.Value.Height && imageBottom < clipFrame.Value.Top;
            }
            if (visible) {
                drawShadow?.Invoke(pageImage, imageStyle.Shadow);
                page.Images.Add(pageImage);
                onImageAdded?.Invoke(pageImage);
                AddImageLinkAnnotation(page.Annotations, pageImage, image.LinkUri, image.LinkContents, clipFrame);
            }
            yCursor -= imageBox.Height;
            objectCount++;
        }

        for (int index = 0; index < cell.CheckBoxes.Count; index++) {
            PdfTableCellCheckBox checkBox = cell.CheckBoxes[index];
            if (objectCount > 0) {
                yCursor -= TableCellCheckBoxGap;
            }

            double size = checkBox.Size.ToPoints();
            double x = alignment switch {
                OfficeAlignment.Center => textX + (innerWidth - size) / 2D,
                OfficeAlignment.Right => textX + innerWidth - size,
                _ => textX
            };
            page.FormFields.Add(new FormFieldAnnotation {
                X1 = x,
                Y1 = yCursor - size,
                X2 = x + size,
                Y2 = yCursor,
                Kind = FormFieldAnnotationKind.CheckBox,
                Name = checkBox.Name,
                Value = checkBox.IsChecked ? checkBox.CheckedValueName : "Off",
                IsChecked = checkBox.IsChecked,
                CheckedValueName = checkBox.CheckedValueName,
                Style = checkBox.Style
            });
            yCursor -= size;
            objectCount++;
        }

        for (int index = 0; index < cell.FormFields.Count; index++) {
            PdfTableCellFormField formField = cell.FormFields[index];
            if (objectCount > 0) {
                yCursor -= TableCellCheckBoxGap;
            }

            double width = formField.FillsCell ? innerWidth : System.Math.Min(formField.Width.ToPoints(), innerWidth);
            double x = alignment switch {
                OfficeAlignment.Center => textX + (innerWidth - width) / 2D,
                OfficeAlignment.Right => textX + innerWidth - width,
                _ => textX
            };

            page.FormFields.Add(new FormFieldAnnotation {
                X1 = x,
                Y1 = yCursor - formField.Height.ToPoints(),
                X2 = x + width,
                Y2 = yCursor,
                Kind = formField.Kind == PdfTableCellFormFieldKind.Text ? FormFieldAnnotationKind.Text : FormFieldAnnotationKind.Choice,
                Name = formField.Name,
                Value = formField.Value,
                Values = formField.Values,
                FontSize = formField.FontSize.ToPoints(),
                Options = formField.Options,
                IsComboBox = formField.IsComboBox,
                AllowsMultipleSelection = false,
                Style = formField.Style
            });
            yCursor -= formField.Height.ToPoints();
            objectCount++;
        }
    }

    private static void AddImageLinkAnnotation(List<LinkAnnotation> annotations, PageImage pageImage, string? linkUri,
        string? linkContents, TableCellContentFrame? clipFrame = null, string? destinationName = null, PdfInlineEquation? equation = null) {
        if (string.IsNullOrEmpty(linkUri) && string.IsNullOrEmpty(destinationName)) {
            return;
        }

        GetImageAnnotationBounds(pageImage, out double x1, out double y1, out double x2, out double y2);
        if (clipFrame.HasValue) {
            x1 = System.Math.Max(x1, clipFrame.Value.Left);
            x2 = System.Math.Min(x2, clipFrame.Value.Left + clipFrame.Value.Width);
            y1 = System.Math.Max(y1, clipFrame.Value.Top - clipFrame.Value.Height);
            y2 = System.Math.Min(y2, clipFrame.Value.Top);
        }
        if (x2 <= x1 || y2 <= y1) return;

        // The parts of an equation that stand side by side are one link.
        if (equation != null && annotations.Count > 0 && annotations[annotations.Count - 1] is { } previous && ReferenceEquals(previous.EquationSource, equation) &&
            previous.Uri == linkUri && previous.DestinationName == destinationName && previous.Contents == linkContents &&
            x1 >= previous.X1 && x1 - previous.X2 <= 18D && y1 < previous.Y2 && y2 > previous.Y1) {
            previous.X2 = Math.Max(previous.X2, x2);
            previous.Y1 = Math.Min(previous.Y1, y1);
            previous.Y2 = Math.Max(previous.Y2, y2);
            return;
        }

        annotations.Add(new LinkAnnotation { X1 = x1, Y1 = y1, X2 = x2, Y2 = y2, Uri = linkUri, DestinationName = destinationName, Contents = linkContents, LinkedImage = pageImage, EquationSource = equation });
    }

    // True when slicing would copy every list unchanged: all lines from the first, with one entry per line in each list.
    private static bool IsWholeTableCellSlice(TableCellTextLayout layout, int startLine, int lineCount) {
        int count = layout.Lines.Count;
        return startLine == 0 && count > 0 && lineCount >= count && layout.LineHeights.Count == count &&
            (layout.LineAlignments == null || layout.LineAlignments.Count == count) &&
            (layout.LineXOffsets == null || layout.LineXOffsets.Count == count) &&
            (layout.LineWidths == null || layout.LineWidths.Count == count);
    }

    private static System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>> SliceTableCellLines(TableCellTextLayout layout, int startLine, int lineCount) {
        int available = System.Math.Max(0, layout.Lines.Count - startLine);
        int visible = System.Math.Max(0, System.Math.Min(lineCount, available));
        var lines = new System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>>(System.Math.Max(1, visible));
        for (int i = 0; i < visible; i++) {
            lines.Add(layout.Lines[startLine + i]);
        }

        if (lines.Count == 0) {
            lines.Add(new System.Collections.Generic.List<RichSeg>());
        }

        return lines;
    }

    private static System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>> StripRichLineLinksWhenCellLinked(System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>> lines, string? linkUri, string? linkDestinationName) {
        if (!HasCellLinkTarget(linkUri, linkDestinationName) || !lines.Any(line => line.Any(segment => segment.Uri != null || segment.DestinationName != null))) {
            return lines;
        }

        var stripped = new System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>>(lines.Count);
        foreach (System.Collections.Generic.List<RichSeg> line in lines) {
            System.Collections.Generic.List<RichSeg> strippedLine = line is RichLine rich
                ? rich.CopyPlacement()
                : new System.Collections.Generic.List<RichSeg>(line.Count);
            foreach (RichSeg segment in line) {
                strippedLine.Add(segment.WithoutLink());
            }

            stripped.Add(strippedLine);
        }

        return stripped;
    }

    private static System.Collections.Generic.List<double> SliceTableCellLineHeights(TableCellTextLayout layout, int startLine, int lineCount, double fallbackLeading) {
        int available = System.Math.Max(0, layout.Lines.Count - startLine);
        int visible = System.Math.Max(0, System.Math.Min(lineCount, available));
        var heights = new System.Collections.Generic.List<double>(System.Math.Max(1, visible));
        for (int i = 0; i < visible; i++) {
            int lineIndex = startLine + i;
            heights.Add(lineIndex < layout.LineHeights.Count ? layout.LineHeights[lineIndex] : fallbackLeading);
        }

        if (heights.Count == 0) {
            heights.Add(fallbackLeading);
        }

        return heights;
    }

    private static System.Collections.Generic.List<OfficeAlignment?>? SliceTableCellLineAlignments(TableCellTextLayout layout, int startLine, int lineCount) {
        if (layout.LineAlignments == null) {
            return null;
        }

        int available = System.Math.Max(0, layout.Lines.Count - startLine);
        int visible = System.Math.Max(0, System.Math.Min(lineCount, available));
        var alignments = new System.Collections.Generic.List<OfficeAlignment?>(System.Math.Max(1, visible));
        for (int i = 0; i < visible; i++) {
            int lineIndex = startLine + i;
            alignments.Add(lineIndex < layout.LineAlignments.Count ? layout.LineAlignments[lineIndex] : null);
        }

        if (alignments.Count == 0) {
            alignments.Add(null);
        }

        return alignments;
    }

    private static System.Collections.Generic.List<double>? SliceTableCellLineXOffsets(TableCellTextLayout layout, int startLine, int lineCount) {
        if (layout.LineXOffsets == null) {
            return null;
        }

        int available = System.Math.Max(0, layout.Lines.Count - startLine);
        int visible = System.Math.Max(0, System.Math.Min(lineCount, available));
        var offsets = new System.Collections.Generic.List<double>(System.Math.Max(1, visible));
        for (int i = 0; i < visible; i++) {
            int lineIndex = startLine + i;
            offsets.Add(lineIndex < layout.LineXOffsets.Count ? layout.LineXOffsets[lineIndex] : 0D);
        }

        if (offsets.Count == 0) {
            offsets.Add(0D);
        }

        return offsets;
    }

    private static System.Collections.Generic.List<double>? SliceTableCellLineWidths(TableCellTextLayout layout, int startLine, int lineCount, double fallbackWidth) {
        if (layout.LineWidths == null) {
            return null;
        }

        int available = System.Math.Max(0, layout.Lines.Count - startLine);
        int visible = System.Math.Max(0, System.Math.Min(lineCount, available));
        var widths = new System.Collections.Generic.List<double>(System.Math.Max(1, visible));
        for (int i = 0; i < visible; i++) {
            int lineIndex = startLine + i;
            widths.Add(lineIndex < layout.LineWidths.Count ? layout.LineWidths[lineIndex] : fallbackWidth);
        }

        if (widths.Count == 0) {
            widths.Add(fallbackWidth);
        }

        return widths;
    }

    private static void ExpandTableCellTextClip(
        double textOriginX,
        System.Collections.Generic.IReadOnlyList<double>? lineXOffsets,
        System.Collections.Generic.IReadOnlyList<double>? lineWidths,
        ref double clipX,
        ref double clipWidth) {
        if (lineXOffsets == null || lineWidths == null) {
            return;
        }

        double clipRight = clipX + clipWidth;
        int lineCount = System.Math.Min(lineXOffsets.Count, lineWidths.Count);
        for (int index = 0; index < lineCount; index++) {
            double lineX = textOriginX + lineXOffsets[index];
            double relativeLineRight = lineXOffsets[index] + System.Math.Max(0D, lineWidths[index]);
            double lineRight = textOriginX + relativeLineRight;
            clipX = System.Math.Min(clipX, lineX - TableCellClipBleed);
            clipRight = System.Math.Max(clipRight, lineRight + TableCellClipBleed);
        }

        clipWidth = clipRight - clipX;
    }

    private static OfficeAlignment MapTableCellAlignment(OfficeAlignment alignment) => alignment switch {
        OfficeAlignment.Center => OfficeAlignment.Center,
        OfficeAlignment.Right => OfficeAlignment.Right,
        _ => OfficeAlignment.Left
    };

    private static bool[] GetRowSpanBoundarySkipColumns(TableBlock table, int boundaryRowIndex, int columnCount) {
        var skipColumns = new bool[columnCount];
        if (boundaryRowIndex < 0 || boundaryRowIndex >= table.Cells.Count - 1 || columnCount <= 0) {
            return skipColumns;
        }

        for (int rowIndex = System.Math.Max(0, boundaryRowIndex - GetTableMaxRowSpan(table, columnCount) + 1); rowIndex <= boundaryRowIndex; rowIndex++) {
            var cells = GetTableCellLayouts(table, rowIndex, columnCount);
            for (int cellIndex = 0; cellIndex < cells.Count; cellIndex++) {
                TableCellLayout cell = cells[cellIndex];
                if (cell.RowSpan <= 1 || boundaryRowIndex >= rowIndex + cell.RowSpan - 1) {
                    continue;
                }

                int lastColumn = System.Math.Min(columnCount, cell.Column + cell.ColumnSpan);
                for (int column = cell.Column; column < lastColumn; column++) {
                    skipColumns[column] = true;
                }
            }
        }

        return skipColumns;
    }

    private static bool[] GetRowSpanContinuationSkipColumns(TableBlock table, int rowIndex, int columnCount) {
        var skipColumns = new bool[columnCount];
        if (rowIndex <= 0 || rowIndex >= table.Cells.Count || columnCount <= 0) {
            return skipColumns;
        }

        for (int startRow = System.Math.Max(0, rowIndex - GetTableMaxRowSpan(table, columnCount) + 1); startRow < rowIndex; startRow++) {
            var cells = GetTableCellLayouts(table, startRow, columnCount);
            for (int cellIndex = 0; cellIndex < cells.Count; cellIndex++) {
                TableCellLayout cell = cells[cellIndex];
                if (cell.RowSpan <= rowIndex - startRow) {
                    continue;
                }

                int lastColumn = System.Math.Min(columnCount, cell.Column + cell.ColumnSpan);
                for (int column = cell.Column; column < lastColumn; column++) {
                    skipColumns[column] = true;
                }
            }
        }

        return skipColumns;
    }

    private static bool[] GetMergedCellContinuationSkipColumns(TableBlock table, int rowIndex, int columnCount) {
        bool[] skipColumns = GetRowSpanContinuationSkipColumns(table, rowIndex, columnCount);
        if (rowIndex < 0 || rowIndex >= table.Cells.Count || columnCount <= 0) {
            return skipColumns;
        }

        var cells = GetTableCellLayouts(table, rowIndex, columnCount);
        for (int cellIndex = 0; cellIndex < cells.Count; cellIndex++) {
            TableCellLayout cell = cells[cellIndex];
            int lastColumn = System.Math.Min(columnCount, cell.Column + cell.ColumnSpan);
            for (int column = cell.Column + 1; column < lastColumn; column++) {
                skipColumns[column] = true;
            }
        }

        return skipColumns;
    }

    private static void DrawTableHorizontalLine(StringBuilder sb, global::OfficeIMO.OfficeColor color, double width, double xOrigin, double[] columnWidths, double columnGap, double y, bool[] skipColumns, bool artifact = false, PaintGrid? grid = null) {
        if (columnWidths.Length == 0) {
            return;
        }

        double tableWidth = GetTableCellWidth(columnWidths, 0, columnWidths.Length, columnGap);
        if (!HasSkippedColumns(skipColumns, columnWidths.Length)) {
            DrawHLine(sb, color, width, xOrigin, xOrigin + tableWidth, y, artifact, grid: grid);
            return;
        }

        var columnLefts = new double[columnWidths.Length];
        var columnRights = new double[columnWidths.Length];
        double x = xOrigin;
        for (int column = 0; column < columnWidths.Length; column++) {
            columnLefts[column] = x;
            columnRights[column] = x + columnWidths[column];
            x += columnWidths[column] + columnGap;
        }

        int segmentStart = -1;
        for (int column = 0; column < columnWidths.Length; column++) {
            bool skip = column < skipColumns.Length && skipColumns[column];
            if (skip) {
                if (segmentStart >= 0) {
                    DrawHLine(sb, color, width, columnLefts[segmentStart], columnRights[column - 1], y, artifact, grid: grid);
                    segmentStart = -1;
                }

                continue;
            }

            if (segmentStart < 0) {
                segmentStart = column;
            }
        }

        if (segmentStart >= 0) {
            DrawHLine(sb, color, width, columnLefts[segmentStart], columnRights[columnWidths.Length - 1], y, artifact, grid: grid);
        }
    }

    private static void DrawTableRowFill(StringBuilder sb, global::OfficeIMO.OfficeColor color, double xOrigin, double[] columnWidths, double columnGap, double y, double height, bool[] skipColumns, bool artifact = false, PaintGrid? grid = null) {
        if (columnWidths.Length == 0) {
            return;
        }

        double tableWidth = GetTableCellWidth(columnWidths, 0, columnWidths.Length, columnGap);
        if (!HasSkippedColumns(skipColumns, columnWidths.Length)) {
            DrawRowFill(sb, color, xOrigin, y, tableWidth, height, artifact, grid: grid);
            return;
        }

        var columnLefts = new double[columnWidths.Length];
        var columnRights = new double[columnWidths.Length];
        double x = xOrigin;
        for (int column = 0; column < columnWidths.Length; column++) {
            columnLefts[column] = x;
            columnRights[column] = x + columnWidths[column];
            x += columnWidths[column] + columnGap;
        }

        int segmentStart = -1;
        for (int column = 0; column < columnWidths.Length; column++) {
            bool skip = column < skipColumns.Length && skipColumns[column];
            if (skip) {
                if (segmentStart >= 0) {
                    DrawRowFill(sb, color, columnLefts[segmentStart], y, columnRights[column - 1] - columnLefts[segmentStart], height, artifact, grid: grid);
                    segmentStart = -1;
                }

                continue;
            }

            if (segmentStart < 0) {
                segmentStart = column;
            }
        }

        if (segmentStart >= 0) {
            DrawRowFill(sb, color, columnLefts[segmentStart], y, columnRights[columnWidths.Length - 1] - columnLefts[segmentStart], height, artifact, grid: grid);
        }
    }

    private static bool DrawTableCellDataBars(StringBuilder sb, System.Collections.Generic.IList<PageShading> shadings, PdfTableStyle style, System.Collections.Generic.List<TableCellLayout> cells, int rowIndex, int columnCount, double xOrigin, double yTop, double rowBottom, double rowHeight, double[] columnWidths, double columnGap, double[] rowHeights, double rowGap, bool wholeRowSegment, int startLine, bool[] skipColumns, bool artifact = false) {
        if (style.CellDataBars == null || style.CellDataBars.Count == 0 || startLine != 0) {
            return false;
        }

        bool drawn = false;
        double cellX = xOrigin;
        for (int column = 0; column < columnCount; column++) {
            if (style.CellDataBars.TryGetValue((rowIndex, column), out PdfCellDataBar? dataBar) &&
                (dataBar.Ratio > 0D || dataBar.AxisRatio.HasValue) &&
                TryGetTableCellLayoutAtColumn(cells, column, out TableCellLayout cell) &&
                (column >= skipColumns.Length || !skipColumns[column])) {
                int span = wholeRowSegment ? cell.ColumnSpan : 1;
                double cellWidth = GetTableCellWidth(columnWidths, column, span, columnGap);
                double cellHeight = rowHeight;
                double cellBottom = rowBottom;
                if (wholeRowSegment && cell.RowSpan > 1) {
                    cellHeight = GetTableCellHeight(rowHeights, rowIndex, cell.RowSpan, rowGap);
                    cellBottom = yTop - cellHeight;
                }

                (double padLeft, double padTop, double padRight, double padBottom) = dataBar.Margins ?? (
                    GetTableCellPaddingLeft(style, rowIndex, column),
                    GetTableCellPaddingTop(style, rowIndex, column),
                    GetTableCellPaddingRight(style, rowIndex, column),
                    GetTableCellPaddingBottom(style, rowIndex, column));
                TableCellContentFrame frame = GetTableCellContentFrame(cell, cellX, cellBottom + cellHeight, cellWidth, cellHeight);
                OfficeDataBarGeometry bar = OfficeDataBarRenderer.Resolve(
                    frame.Left + padLeft,
                    frame.Top - frame.Height + padBottom,
                    System.Math.Max(0D, frame.Width - padLeft - padRight),
                    System.Math.Max(0D, frame.Height - padTop - padBottom),
                    dataBar.StartRatio,
                    dataBar.Ratio,
                    verticalInset: 0D,
                    minimumHeight: 0D);
                if (dataBar.AxisRatio is double axisRatio) {
                    double axis = frame.Left + padLeft + System.Math.Max(0D, frame.Width - padLeft - padRight) * axisRatio, half = dataBar.LineWidth / 2D;
                    if (bar.Width > half) {
                        bar = bar.X + bar.Width / 2D < axis
                            ? new OfficeDataBarGeometry(bar.X, bar.Y, bar.Width - half, bar.Height)
                            : new OfficeDataBarGeometry(bar.X + half, bar.Y, bar.Width - half, bar.Height);
                    }
                    double from = Math.Min(frame.Top, cellBottom + cellHeight), to = Math.Max(frame.Top - frame.Height, cellBottom), step = dataBar.LineWidth * 4D;
                    // The dashes go on from one page of a divided cell to the next.
                    for (double dash = frame.Top - Math.Floor((frame.Top - from) / step) * step; dash > to; dash -= step)
                        FillVisible(dataBar.AxisColor, axis - half, dash - dataBar.LineWidth * 3D, dataBar.LineWidth, dataBar.LineWidth * 3D);
                }
                if (bar.Width > 0.001D && bar.Height > 0.001D) {
                    double left = cell.Viewport == null ? bar.X : Math.Max(cellX, bar.X);
                    double bottom = cell.Viewport == null ? bar.Y : Math.Max(cellBottom, bar.Y);
                    double right = cell.Viewport == null ? bar.X + bar.Width : Math.Min(cellX + cellWidth, bar.X + bar.Width);
                    double top = cell.Viewport == null ? bar.Y + bar.Height : Math.Min(cellBottom + cellHeight, bar.Y + bar.Height);
                    if (right > left && top > bottom) {
                        if (dataBar.EndColor is { } endColor) {
                            var fade = OfficeLinearGradient.FromAngle(new[] { new OfficeGradientStop(0D, dataBar.Color), new OfficeGradientStop(1D, endColor) }, 0D);
                            (double from, double to) = dataBar.FadesLeft ? (bar.X + bar.Width, bar.X) : (bar.X, bar.X + bar.Width);
                            string shading = EnsureAxialShading(shadings, fade, from, 0D, to, 0D, isOpacityData: false);
                            AppendArtifactBegin(sb, artifact);
                            new ContentStreamBuilder(sb).SaveState().Rectangle(left, bottom, right - left, top - bottom).ClipPath().EndPath().Shading(shading).RestoreState();
                            AppendArtifactEnd(sb, artifact);
                        } else {
                            DrawRowFill(sb, dataBar.Color, left, bottom, right - left, top - bottom, artifact);
                        }
                        if (dataBar.BorderColor is { } border) {
                            double line = Math.Min(dataBar.LineWidth, Math.Min(bar.Width, bar.Height) / 2D);
                            FillVisible(border, bar.X, bar.Y + bar.Height - line, bar.Width, line);
                            FillVisible(border, bar.X, bar.Y, bar.Width, line);
                            FillVisible(border, bar.X, bar.Y + line, line, bar.Height - line * 2D);
                            FillVisible(border, bar.X + bar.Width - line, bar.Y + line, line, bar.Height - line * 2D);
                        }
                        drawn = true;
                    }
                }

                // A cell that continues on another page shows the part of its bar that lies on this one.
                void FillVisible(OfficeColor color, double x, double y, double width, double height) {
                    double left = Math.Max(cellX, x), bottom = Math.Max(cellBottom, y);
                    double right = Math.Min(cellX + cellWidth, x + width), top = Math.Min(cellBottom + cellHeight, y + height);
                    if (right <= left || top <= bottom) return;
                    DrawRowFill(sb, color, left, bottom, right - left, top - bottom, artifact);
                    drawn = true;
                }
            }

            cellX += columnWidths[column] + columnGap;
        }

        return drawn;
    }

    private static bool DrawTableCellIcons(StringBuilder sb, PdfTableStyle style, System.Collections.Generic.List<TableCellLayout> cells, int rowIndex, int columnCount, double xOrigin, double yTop, double rowBottom, double rowHeight, double[] columnWidths, double columnGap, double[] rowHeights, double rowGap, bool wholeRowSegment, int startLine, bool[] skipColumns, bool artifact) {
        if (style.CellIcons == null || style.CellIcons.Count == 0 || startLine != 0) {
            return false;
        }

        bool drawn = false;
        double cellX = xOrigin;
        for (int column = 0; column < columnCount; column++) {
            if (style.CellIcons.TryGetValue((rowIndex, column), out PdfCellIcon? icon) &&
                TryGetTableCellLayoutAtColumn(cells, column, out TableCellLayout cell) &&
                (column >= skipColumns.Length || !skipColumns[column])) {
                int span = wholeRowSegment ? cell.ColumnSpan : 1;
                double cellWidth = GetTableCellWidth(columnWidths, column, span, columnGap);
                double cellHeight = rowHeight;
                double cellBottom = rowBottom;
                if (wholeRowSegment && cell.RowSpan > 1) {
                    cellHeight = GetTableCellHeight(rowHeights, rowIndex, cell.RowSpan, rowGap);
                    cellBottom = yTop - cellHeight;
                }

                TableCellContentFrame frame = GetTableCellContentFrame(cell, cellX, cellBottom + cellHeight, cellWidth, cellHeight);
                double iconSize = Math.Min(icon.Size.ToPoints(), Math.Max(1D, Math.Min(frame.Width, frame.Height) - 2D));
                if (iconSize > 0.001D) {
                    double padLeft = GetTableCellPaddingLeft(style, rowIndex, column);
                    double padRight = GetTableCellPaddingRight(style, rowIndex, column);
                    double padTop = GetTableCellPaddingTop(style, rowIndex, column);
                    double padBottom = GetTableCellPaddingBottom(style, rowIndex, column);
                    double contentLeft = frame.Left + padLeft;
                    double contentRight = frame.Left + frame.Width - padRight;
                    double contentBottom = frame.Top - frame.Height + padBottom;
                    double contentTop = frame.Top - padTop;
                    double contentWidth = Math.Max(0D, contentRight - contentLeft);
                    double contentHeight = Math.Max(0D, contentTop - contentBottom);
                    OfficeAlignment horizontalAlign = icon.HorizontalAlignment switch {
                        OfficeHorizontalAlignment.Left => OfficeAlignment.Left,
                        OfficeHorizontalAlignment.Center => OfficeAlignment.Center,
                        OfficeHorizontalAlignment.Right => OfficeAlignment.Right,
                        _ => GetTableCellAlignment(style, rowIndex, column, cell.ColumnSpan, cell.Text)
                    };
                    OfficeTextVerticalAlignment verticalAlign = GetTableCellVerticalAlignment(style, rowIndex, column, cell.ColumnSpan);
                    double iconX = horizontalAlign switch {
                        OfficeAlignment.Center => contentLeft + Math.Max(0D, (contentWidth - iconSize) / 2D),
                        OfficeAlignment.Right => contentRight - iconSize,
                        _ => contentLeft
                    };
                    double iconY = verticalAlign switch {
                        OfficeTextVerticalAlignment.Center => contentBottom + Math.Max(0D, (contentHeight - iconSize) / 2D),
                        OfficeTextVerticalAlignment.Bottom => contentBottom,
                        _ => contentTop - iconSize
                    };

                    iconX += icon.OffsetX.ToPoints();
                    iconY += icon.OffsetY.ToPoints();
                    if (cell.Viewport == null || iconX + iconSize > cellX && iconX < cellX + cellWidth && iconY + iconSize > cellBottom && iconY < cellBottom + cellHeight) {
                        if (cell.Viewport != null) new ContentStreamBuilder(sb).SaveState().Rectangle(cellX, cellBottom, cellWidth, cellHeight).ClipPath().EndPath();
                        DrawTableCellIcon(sb, icon, iconX, iconY, iconSize, artifact);
                        if (cell.Viewport != null) new ContentStreamBuilder(sb).RestoreState();
                        drawn = true;
                    }
                }
            }

            cellX += columnWidths[column] + columnGap;
        }

        return drawn;
    }

    private static void DrawTableCellIcon(StringBuilder sb, PdfCellIcon icon, double x, double y, double size, bool artifact) {
        AppendArtifactBegin(sb, artifact);
        var content = new ContentStreamBuilder(sb);
        content.FillColor(icon.Color);
        double midX = x + size / 2D;
        double midY = y + size / 2D;
        switch (icon.Kind) {
            case PdfCellIconKind.Circle:
                DrawFilledCircle(content, midX, midY, size / 2D);
                break;
            case PdfCellIconKind.Diamond:
                content.MoveTo(midX, y + size).LineTo(x + size, midY).LineTo(midX, y).LineTo(x, midY).ClosePath().FillPath();
                break;
            case PdfCellIconKind.Square:
                content.Rectangle(x, y, size, size).FillPath();
                break;
            case PdfCellIconKind.TriangleUp:
                content.MoveTo(midX, y + size).LineTo(x + size, y).LineTo(x, y).ClosePath().FillPath();
                break;
            case PdfCellIconKind.TriangleRight:
                content.MoveTo(x + size, midY).LineTo(x, y + size).LineTo(x, y).ClosePath().FillPath();
                break;
            case PdfCellIconKind.TriangleDown:
                content.MoveTo(x, y + size).LineTo(x + size, y + size).LineTo(midX, y).ClosePath().FillPath();
                break;
            case PdfCellIconKind.CheckBoxUnchecked:
                DrawCheckBoxIcon(content, icon.Color, x, y, size, selected: false);
                break;
            case PdfCellIconKind.CheckBoxChecked:
                DrawCheckBoxIcon(content, icon.Color, x, y, size, selected: true);
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(icon), icon.Kind, "PDF table cell icon kind is not supported.");
        }

        AppendArtifactEnd(sb, artifact);
    }

    private static void DrawCheckBoxIcon(ContentStreamBuilder content, global::OfficeIMO.OfficeColor color, double x, double y, double size, bool selected) {
        double strokeWidth = Math.Max(0.75D, size * 0.085D);
        double inset = strokeWidth / 2D;
        content.StrokeColor(color)
            .LineWidth(strokeWidth)
            .Rectangle(x + inset, y + inset, size - (inset * 2D), size - (inset * 2D))
            .StrokePath();

        if (!selected) {
            return;
        }

        content.StrokeColor(color)
            .LineWidth(Math.Max(1D, size * 0.14D))
            .LineCap(1)
            .LineJoin(1)
            .MoveTo(x + (size * 0.24D), y + (size * 0.52D))
            .LineTo(x + (size * 0.43D), y + (size * 0.31D))
            .LineTo(x + (size * 0.78D), y + (size * 0.72D))
            .StrokePath()
            .LineCap(0)
            .LineJoin(0);
    }

    private static void DrawFilledCircle(ContentStreamBuilder content, double centerX, double centerY, double radius) {
        const double kappa = 0.5522847498307936D;
        double control = radius * kappa;
        content.MoveTo(centerX + radius, centerY)
            .CubicTo(centerX + radius, centerY + control, centerX + control, centerY + radius, centerX, centerY + radius)
            .CubicTo(centerX - control, centerY + radius, centerX - radius, centerY + control, centerX - radius, centerY)
            .CubicTo(centerX - radius, centerY - control, centerX - control, centerY - radius, centerX, centerY - radius)
            .CubicTo(centerX + control, centerY - radius, centerX + radius, centerY - control, centerX + radius, centerY)
            .ClosePath()
            .FillPath();
    }

    private static bool HasSkippedColumns(bool[] skipColumns, int columnCount) {
        for (int column = 0; column < columnCount && column < skipColumns.Length; column++) {
            if (skipColumns[column]) {
                return true;
            }
        }

        return false;
    }

    private static bool ShouldClipTableCellText(double textX, double textBaselineY, double textWidth, PdfStandardFont font, double fontSize, double cellX, double cellY, double cellWidth, double cellHeight) {
        const double epsilon = 0.01D;
        double ascender = GetAscender(font, fontSize);
        double descender = GetDescender(font, fontSize);

        return textX < cellX - epsilon ||
               textX + textWidth > cellX + cellWidth + epsilon ||
               textBaselineY + ascender > cellY + cellHeight + epsilon ||
               textBaselineY + descender < cellY - epsilon;
    }

    private static double GetTableRowFontSize(PdfTableStyle style, int rowIndex, int headerRowCount, int footerStartRowIndex, double defaultFontSize) {
        if (rowIndex < headerRowCount) {
            return style.HeaderFontSize?.ToPoints() ?? GetTableBodyFontSize(style, defaultFontSize);
        }

        if (rowIndex >= footerStartRowIndex) {
            return style.FooterFontSize?.ToPoints() ?? GetTableBodyFontSize(style, defaultFontSize);
        }

        return GetTableBodyFontSize(style, defaultFontSize);
    }

    private static bool GetTableRowBold(PdfTableStyle style, int rowIndex, int headerRowCount, int footerStartRowIndex) {
        return rowIndex < headerRowCount ? style.HeaderBold : rowIndex >= footerStartRowIndex && style.FooterBold;
    }

    private static PdfStandardFont GetTableRowFont(PdfCreateOptions options, bool bold) {
        var normalFont = ChooseNormal(options.DefaultFont);
        return bold ? ChooseBold(normalFont) : normalFont;
    }

    private static string GetTableRowFontResource(bool bold) {
        return bold ? "F2" : "F1";
    }

    private static bool TableUsesBold(PdfTableStyle style, int rowCount, int headerRowCount, int footerStartRowIndex) {
        for (int rowIndex = 0; rowIndex < rowCount; rowIndex++) {
            if (GetTableRowBold(style, rowIndex, headerRowCount, footerStartRowIndex)) {
                return true;
            }
        }

        return false;
    }

}
