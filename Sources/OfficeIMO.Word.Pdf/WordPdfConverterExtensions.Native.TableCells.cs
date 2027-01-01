using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private readonly record struct NativeTableColumnAlignments(
            List<global::OfficeIMO.OfficeAlignment>? Horizontal,
            List<global::OfficeIMO.OfficeTextVerticalAlignment>? Vertical);

        private static NativeTableColumnAlignments CreateNativeTableColumnAlignments(TableLayout layout) {
            int columnCount = GetNativeTableColumnCount(layout);
            if (columnCount == 0) {
                return default;
            }

            var horizontalValues = new global::OfficeIMO.OfficeAlignment?[columnCount];
            var verticalValues = new global::OfficeIMO.OfficeTextVerticalAlignment?[columnCount];
            var horizontalConflicts = new bool[columnCount];
            var verticalConflicts = new bool[columnCount];
            foreach ((WordTableCell Cell, int Column, int ColumnSpan) cell in EnumerateNativeTableCells(layout)) {
                global::OfficeIMO.OfficeAlignment horizontal = GetNativeCellHorizontalAlignment(cell.Cell);
                global::OfficeIMO.OfficeTextVerticalAlignment? vertical = MapNativeNullableCellVerticalAlign(cell.Cell.VerticalAlignment);
                int endColumn = Math.Min(columnCount, cell.Column + cell.ColumnSpan);
                for (int columnIndex = Math.Max(0, cell.Column); columnIndex < endColumn; columnIndex++) {
                    if (!horizontalConflicts[columnIndex]) {
                        if (!horizontalValues[columnIndex].HasValue) {
                            horizontalValues[columnIndex] = horizontal;
                        } else if (horizontalValues[columnIndex]!.Value != horizontal) {
                            horizontalConflicts[columnIndex] = true;
                        }
                    }

                    if (verticalConflicts[columnIndex]) {
                        continue;
                    }

                    if (!vertical.HasValue) {
                        verticalConflicts[columnIndex] = true;
                    } else if (!verticalValues[columnIndex].HasValue) {
                        verticalValues[columnIndex] = vertical.Value;
                    } else if (verticalValues[columnIndex]!.Value != vertical.Value) {
                        verticalConflicts[columnIndex] = true;
                    }
                }
            }

            var horizontalAlignments = new List<global::OfficeIMO.OfficeAlignment>(columnCount);
            var verticalAlignments = new List<global::OfficeIMO.OfficeTextVerticalAlignment>(columnCount);
            bool hasExplicitHorizontalAlignment = false;
            bool hasExplicitVerticalAlignment = false;
            for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
                global::OfficeIMO.OfficeAlignment horizontal = horizontalConflicts[columnIndex]
                    ? global::OfficeIMO.OfficeAlignment.Left
                    : horizontalValues[columnIndex] ?? global::OfficeIMO.OfficeAlignment.Left;
                global::OfficeIMO.OfficeTextVerticalAlignment vertical = verticalConflicts[columnIndex]
                    ? global::OfficeIMO.OfficeTextVerticalAlignment.Top
                    : verticalValues[columnIndex] ?? global::OfficeIMO.OfficeTextVerticalAlignment.Top;
                if (horizontal != global::OfficeIMO.OfficeAlignment.Left) {
                    hasExplicitHorizontalAlignment = true;
                }
                if (vertical != global::OfficeIMO.OfficeTextVerticalAlignment.Top) {
                    hasExplicitVerticalAlignment = true;
                }

                horizontalAlignments.Add(horizontal);
                verticalAlignments.Add(vertical);
            }

            return new NativeTableColumnAlignments(
                hasExplicitHorizontalAlignment ? horizontalAlignments : null,
                hasExplicitVerticalAlignment ? verticalAlignments : null);
        }

        private static int GetNativeTableColumnCount(TableLayout layout) {
            if (layout.ColumnWidths.Length > 0) {
                return layout.ColumnWidths.Length;
            }

            int columnCount = 0;
            for (int rowIndex = 0; rowIndex < layout.Rows.Count; rowIndex++) {
                IReadOnlyList<WordTableCell> row = layout.Rows[rowIndex];
                int logicalColumn = GetNativeTableRowStartColumn(layout, rowIndex);
                foreach (WordTableCell cell in row) {
                    if (IsNativeHorizontalMergeContinuation(cell)) {
                        continue;
                    }

                    logicalColumn += GetNativeCellColumnSpan(cell);
                }

                if (logicalColumn > columnCount) {
                    columnCount = logicalColumn;
                }
            }

            return columnCount;
        }

        /// <summary>The cells whose widths size the columns: those of the table and of its hidden rows.</summary>
        private static IEnumerable<(WordTableCell Cell, int Column, int ColumnSpan)> EnumerateNativeSizingCells(TableLayout layout) =>
            EnumerateNativeTableCells(layout).Concat(layout.HiddenCells);

        private static IEnumerable<(WordTableCell Cell, int Column, int ColumnSpan)> EnumerateNativeTableCells(TableLayout layout) =>
            EnumerateNativeTableCellPositions(layout).Select(cell => (cell.Cell, cell.Column, cell.ColumnSpan));

        private static IEnumerable<(WordTableCell Cell, int Row, int Column, int ColumnSpan)> EnumerateNativeTableCellPositions(TableLayout layout) {
            for (int rowIndex = 0; rowIndex < layout.Rows.Count; rowIndex++) {
                IReadOnlyList<WordTableCell> row = layout.Rows[rowIndex];
                int logicalColumn = GetNativeTableRowStartColumn(layout, rowIndex);
                foreach (WordTableCell cell in row) {
                    if (IsNativeHorizontalMergeContinuation(cell)) {
                        continue;
                    }

                    int columnSpan = GetNativeCellColumnSpan(cell);
                    if (IsNativeVerticalMergeContinuation(cell)) {
                        logicalColumn += columnSpan;
                        continue;
                    }

                    yield return (cell, rowIndex, logicalColumn, columnSpan);
                    logicalColumn += columnSpan;
                }
            }
        }

        private static int GetNativeTableRowStartColumn(TableLayout layout, int rowIndex) =>
            Math.Max(0, layout.GetRowStartColumn(rowIndex));

        /// <summary>The column after the last cell of a row, which can lie before the end of the table.</summary>
        private static int GetNativeTableRowEndColumn(TableLayout layout, int rowIndex) {
            int column = GetNativeTableRowStartColumn(layout, rowIndex);
            foreach (WordTableCell cell in layout.Rows[rowIndex])
                if (!IsNativeHorizontalMergeContinuation(cell)) column += GetNativeCellColumnSpan(cell);
            return column;
        }

        private static int GetNativeTableRowTrailingColumnCount(TableLayout layout, int rowIndex) =>
            Math.Max(0, layout.GetRowTrailingColumnCount(rowIndex));

        private static bool IsNativeHorizontalMergeContinuation(WordTableCell cell) =>
            cell.HorizontalMerge == WordCellMerge.Continue;

        private static bool IsNativeVerticalMergeContinuation(WordTableCell cell) =>
            WordTableCellSpanResolver.IsVerticalMergeContinuation(cell) &&
            ActiveNativeTableRowGroup.Value?.RowSpans?.ContainsKey(cell.Node()) != true;

        private static int GetNativeCellColumnSpan(WordTableCell cell) =>
            Math.Max(1, cell.ColumnSpan);

        private static int GetNativeCellRowSpan(WordTableCell cell) =>
            ActiveNativeTableRowGroup.Value?.RowSpans is { } spans && spans.TryGetValue(cell.Node(), out int span)
                ? span : Math.Max(1, cell.RowSpan);

        private static PdfCore.PdfCellBorderSide? CreateNativeCellBorderSide(string? borderStyle, string? color, uint? size) {
            if (!HasNativeBorder(borderStyle)) {
                return null;
            }

            double[]? strokes = GetNativeCompoundBorderStrokes(borderStyle, size);
            return new PdfCore.PdfCellBorderSide {
                Color = ParseNativeColor(NormalizeNativeBorderColor(color)) ?? global::OfficeIMO.OfficeColor.Black,
                Width = global::OfficeIMO.OfficeLength.Points((size ?? 4U) / 8D),
                DashStyle = ToNativeBorderDashStyle(borderStyle),
                LineStyle = strokes == null ? PdfCore.PdfCellBorderLineStyle.Standard : PdfCore.PdfCellBorderLineStyle.TwoLine,
                Strokes = strokes,
                StyleRank = GetNativeBorderStyleRank(borderStyle),
                MinimumPairGap = 0D
            };
        }

        private static PdfCore.PdfCellBorderSide? CreateNativeCellBorderSide(WordBorderStyle? borderStyle, string? color, uint? size) =>
            CreateNativeCellBorderSide(borderStyle?.ToOpenXmlToken(), color, size);

        private static PdfCore.PdfCellBorderSide? CreateNativeCellBorderSide(OfficeXmlNode border) =>
            border.IsNone
                ? null
                : CreateNativeCellBorderSide(border.WVal(), border.WAttr("color"), border.WUInt32("sz"));

        private static OfficeIMO.Drawing.OfficeStrokeDashStyle ToNativeBorderDashStyle(string? borderStyle) {
            if (borderStyle == "dotDash" || borderStyle == "dotDotDash" ||
                borderStyle == "dashDotStroked") {
                return OfficeIMO.Drawing.OfficeStrokeDashStyle.DashDot;
            }

            if (borderStyle == "dashed" || borderStyle == "dashSmallGap") {
                return OfficeIMO.Drawing.OfficeStrokeDashStyle.Dash;
            }

            if (borderStyle == "dotted") {
                return OfficeIMO.Drawing.OfficeStrokeDashStyle.Dot;
            }

            return OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid;
        }

        /// <summary>The number of a line style in Word, which weighs its width on an edge two cells share.</summary>
        private static int GetNativeBorderStyleRank(string? borderStyle) => borderStyle switch {
            "thick" => 2,
            "double" => PdfCore.PdfCellBorderSide.DoubleRank,
            "dotted" => PdfCore.PdfCellBorderSide.DottedRank,
            "dashed" => PdfCore.PdfCellBorderSide.DashedRank,
            "dotDash" => 8,
            "dotDotDash" => 9,
            "triple" => 10,
            "thinThickSmallGap" => 11,
            "thickThinSmallGap" => 12,
            "thinThickThinSmallGap" => 13,
            "thinThickMediumGap" => 14,
            "thickThinMediumGap" => 15,
            "thinThickThinMediumGap" => 16,
            "thinThickLargeGap" => 17,
            "thickThinLargeGap" => 18,
            "thinThickThinLargeGap" => 19,
            "wave" => 20,
            "doubleWave" => 21,
            "dashSmallGap" => 22,
            "dashDotStroked" => 23,
            "threeDEmboss" => 24,
            "threeDEngrave" => 25,
            "outset" => 26,
            "inset" => 27,
            _ => PdfCore.PdfCellBorderSide.SingleRank
        };

        private static string GetNativeCellText(WordTableCell cell) =>
            GetNativeCellText(cell, null);

        private readonly record struct NativeCellText(IReadOnlyList<PdfCore.PdfTextRun> Runs, IReadOnlyList<PdfCore.PdfTableCellParagraph> Paragraphs, IReadOnlyList<PdfCore.IPdfBlock>? Blocks = null);

        private static IReadOnlyList<PdfCore.PdfTextRun> CreateNativeCellRuns(WordTableCell cell, NativeNoteNumbering? footnoteNumbersById) {
            return CreateNativeCellText(cell, footnoteNumbersById, GetNativeDocumentDefaults(cell.Document), NativeTableStyleDefaults.Empty).Runs;
        }

        private static NativeCellText CreateNativeCellText(WordTableCell cell, NativeNoteNumbering? footnoteNumbersById, NativeDocumentDefaults nativeDefaults) {
            return CreateNativeCellText(cell, footnoteNumbersById, nativeDefaults, NativeTableStyleDefaults.Empty);
        }

        private static NativeCellText CreateNativeCellText(WordTableCell cell, NativeNoteNumbering? footnoteNumbersById, NativeDocumentDefaults nativeDefaults, NativeTableStyleDefaults tableStyleDefaults, NativeFontMap? nativeFontMap = null, Func<WordParagraph, (int Level, string Marker)?>? getMarker = null, int tableNestingDepth = 0, bool ignoreFallbackTableStyle = false, WordPdfExportOptions? options = null, IReadOnlyDictionary<OfficeXmlNode, PdfCore.PdfTextRun>? inlineImages = null, bool preserveNestedBlocks = false,
            Dictionary<OfficeXmlNode, NativeCellDrawings>? drawings = null, INativePdfFlow? flow = null) {
            var runs = new List<PdfCore.PdfTextRun>();
            var paragraphs = new List<PdfCore.PdfTableCellParagraph>();
            List<PdfCore.IPdfBlock>? blocks = preserveNestedBlocks ? new() : null;
            double? pendingSpacingAfter = null;
            WordParagraph? previousParagraph = null;
            OfficeXmlNode allowSameStyleSpacing = cell.Document.SettingsNode().WChild("compat").WChild("allowSpaceOfSameStyleInTable");
            bool useContextualSpacing = !allowSameStyleSpacing.Exists || !allowSameStyleSpacing.IsOn();
            List<WordElement> cellElements = EnumerateNativeTableCellElements(cell).ToList();
            bool hideEmptyCellMark = cellElements.Count == 1 && HasNativeHiddenCellMark(cell);
            List<PdfCore.PdfTextRun>?[]? paragraphRunsByElement = PrepareNativeCellParagraphRuns(
                cellElements,
                footnoteNumbersById,
                tableStyleDefaults,
                nativeDefaults,
                nativeFontMap, inlineImages, drawings);
            int rejectedJoinUntil = -1;
            for (int i = 0; i < cellElements.Count; i++) {
                if (cellElements[i] is WordTable nestedTable) {
                    options?.CancellationToken.ThrowIfCancellationRequested();
                    if (blocks != null && nativeFontMap != null) {
                        PdfCore.TableBlock? nestedBlock = BuildNativeTableBlock(nestedTable, getMarker, footnoteNumbersById,
                            options, contentWidth: null, nativeDefaults, nativeFontMap,
                            supportsPositionedTables: false, tableNestingDepth: tableNestingDepth + 1, flow: flow);
                        if (nestedBlock != null) blocks.Add(nestedBlock);
                    }
                    // Runs retain a semantic summary for intrinsic widths and diagnostics;
                    // the ordered block sequence is the sole painted content owner.
                    AppendNativeNestedTableText(
                        nestedTable,
                        footnoteNumbersById,
                        nativeDefaults,
                        nativeFontMap,
                        getMarker,
                        tableNestingDepth,
                        ignoreFallbackTableStyle,
                        options,
                        inlineImages,
                        runs,
                        paragraphs);
                    pendingSpacingAfter = null;
                    previousParagraph = null;
                    continue;
                }

                if (cellElements[i] is not WordParagraph paragraph) {
                    pendingSpacingAfter = null;
                    previousParagraph = null;
                    continue;
                }

                int lastIndex = GetNativeJoinedCellParagraphEnd(cellElements, i, ref rejectedJoinUntil, getMarker, nativeDefaults, tableStyleDefaults, nativeFontMap, options);
                WordParagraph finalParagraph = (WordParagraph)cellElements[lastIndex];
                List<PdfCore.PdfTextRun> paragraphRuns = paragraphRunsByElement == null
                    ? CreateNativeCellParagraphRuns(paragraph, footnoteNumbersById, tableStyleDefaults, nativeDefaults,
                        nativeFontMap, inlineImages, hideEmptyCellMark, drawings)
                    : paragraphRunsByElement[i]!;
                if (lastIndex > i) {
                    paragraphRuns = new List<PdfCore.PdfTextRun>(paragraphRuns);
                    for (int joinedIndex = i + 1; joinedIndex <= lastIndex; joinedIndex++) {
                        paragraphRuns.AddRange(paragraphRunsByElement![joinedIndex]!);
                    }
                }
                (int Level, string Marker)? listMarker = getMarker?.Invoke(paragraph);
                (double Left, double Right, double FirstLine) indentation = ResolveNativeTableCellParagraphIndentation(paragraph, tableStyleDefaults, listMarker.HasValue);
                double markerShift = 0D;
                if (listMarker is { Marker.Length: > 0 } marker) {
                    var markerLayout = CreateNativeCellListMarkerRuns(marker.Marker, paragraph, tableStyleDefaults, nativeDefaults, indentation.Left, indentation.FirstLine, nativeFontMap);
                    paragraphRuns.InsertRange(0, markerLayout.Runs);
                    markerShift = markerLayout.AnchorShift;
                    indentation.FirstLine -= markerShift;
                }
                if (paragraphRuns.Count == 0 && drawings?.ContainsKey(paragraph.Node()) != true && !ShouldRenderNativeEmptyParagraphLineBox(finalParagraph)) {
                    i = lastIndex;
                    continue;
                }

                // "Ignore the end of the cell in the row height": an empty last paragraph takes no room below the others.
                if (i > 0 && i == cellElements.Count - 1 && cellElements[i - 1] is WordParagraph && !listMarker.HasValue &&
                    HasNativeHiddenCellMark(cell) && GetNativeRuns(paragraph).Count == 0 && paragraphRuns.All(run => run.IsLineBoxStrut)) continue;

                if (runs.Count > 0) {
                    runs.Add(PdfCore.PdfTextRun.LineBreak());
                }

                runs.AddRange(paragraphRuns);
                double collapsedSpacing = 0D;
                double spacingBefore = GetNativeCellParagraphSpacingBefore(
                    paragraph,
                    nativeDefaults,
                    tableStyleDefaults,
                    nativeFontMap);
                if (useContextualSpacing && ShouldSuppressNativeContextualSpacingBefore(paragraph)) spacingBefore = 0D;
                if (pendingSpacingAfter.HasValue && !nativeDefaults.AddsParagraphSpacing) {
                    double full = spacingBefore;
                    spacingBefore = Math.Max(0D, spacingBefore - pendingSpacingAfter.Value);
                    collapsedSpacing = full - spacingBefore;
                }

                double spacingAfter = GetNativeCellParagraphSpacingAfter(
                    finalParagraph,
                    nativeDefaults,
                    tableStyleDefaults,
                    nativeFontMap);
                double declaredSpacingAfter = spacingAfter;
                if (useContextualSpacing && UsesNativeContextualSpacing(finalParagraph) && ShouldSuppressNativeContextualSpacingAfter(finalParagraph,
                    GetNextNativeRenderableCellParagraph(cellElements, paragraphRunsByElement, lastIndex) ??
                    GetNativeNextCellParagraphInRow(cell, cellElements, paragraphRunsByElement, lastIndex))) {
                    spacingAfter = 0D;
                }

                PdfCore.PdfTableCellParagraphFrame? frame = CreateNativeCellParagraphFrame(paragraph, finalParagraph,
                    previousParagraph, GetNextNativeRenderableCellParagraph(cellElements, paragraphRunsByElement, lastIndex), tableStyleDefaults, out double separatorSpace);
                previousParagraph = finalParagraph;
                if (frame != null) {
                    if (markerShift > 0D) frame = frame with { Hanging = Math.Min(0D, indentation.FirstLine) - Math.Min(0D, indentation.FirstLine + markerShift) };
                    spacingBefore += frame.TopHeight + separatorSpace;
                    spacingAfter += frame.BottomHeight;
                }
                NativeParagraphStyleDefaults paragraphStyleDefaults = GetNativeParagraphStyleDefaults(paragraph, tableStyleDefaults.RunStyle);
                NativeParagraphPaginationDefaults pagination = ResolveNativeCellParagraphPagination(paragraph, paragraphStyleDefaults, nativeDefaults, tableStyleDefaults);
                double naturalLineHeight = ResolveNativeParagraphSingleLineHeight(paragraph, nativeDefaults, paragraphStyleDefaults, tableStyleDefaults.RunStyle, nativeFontMap);
                NativeLineSpacing nativeLineSpacing = ResolveNativeParagraphLineSpacing(paragraph, paragraphStyleDefaults, nativeDefaults, tableStyleDefaults);
                double? lineHeight = nativeLineSpacing.Resolve(
                    ResolveNativeTableCellParagraphEffectiveFontSize(paragraph, nativeDefaults, paragraphStyleDefaults, tableStyleDefaults), naturalLineHeight)
                    ?? tableStyleDefaults.ParagraphLineHeight;
                double? paragraphFontSize = ResolveNativeParagraphLayoutFontSize(paragraph, nativeDefaults, paragraphStyleDefaults, tableStyleDefaults.RunStyle);
                PdfCore.PdfLineSpacing? lineSpacing = nativeLineSpacing.ToPdfLineSpacing(naturalLineHeight);
                if (tableStyleDefaults.UseConfiguredTypography) {
                    if (!nativeLineSpacing.Value.HasValue) {
                        lineHeight = null;
                        lineSpacing = null;
                    }
                    string? markSize = paragraph.Node().WChild("pPr").WChild("rPr").WChild("sz").WVal();
                    paragraphFontSize = OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(markSize, NumberStyles.Float, CultureInfo.InvariantCulture, out double halfPoints) && halfPoints > 0D
                        ? halfPoints / 2D : paragraphStyleDefaults.FontSize ?? tableStyleDefaults.RunStyle.FontSize;
                }
                if (lastIndex > i) {
                    (paragraphFontSize, lineHeight, lineSpacing) = ResolveNativeJoinedCellParagraphMetrics(
                        cellElements, paragraphRunsByElement!, i, lastIndex, nativeDefaults, tableStyleDefaults, nativeFontMap);
                    pagination = pagination with {
                        KeepWithNext = ResolveNativeCellParagraphPagination(finalParagraph,
                            GetNativeParagraphStyleDefaults(finalParagraph), nativeDefaults, tableStyleDefaults).KeepWithNext
                    };
                }
                IReadOnlyList<PdfCore.PdfTabStop> tabStops = ResolveNativeParagraphTabStops(paragraph, indentation.Left, indentation.FirstLine, indentation.Right);
                string? alignment = ResolveNativeTableCellParagraphJustification(paragraph, tableStyleDefaults);
                var justification = new PdfCore.PdfParagraphStyle();
                ApplyNativeParagraphJustification(justification, paragraph, alignment);
                var cellParagraph = new PdfCore.PdfTableCellParagraph(
                    paragraphRuns,
                    global::OfficeIMO.OfficeLength.Points(spacingAfter),
                    MapNativeParagraphAlign(alignment),
                    global::OfficeIMO.OfficeLength.Points(spacingBefore),
                    global::OfficeIMO.OfficeLength.Points(indentation.Left),
                    global::OfficeIMO.OfficeLength.Points(indentation.Right),
                    global::OfficeIMO.OfficeLength.Points(indentation.FirstLine),
                    lineHeight,
                    (nativeDefaults.DefaultTabStopWidth.HasValue ? global::OfficeIMO.OfficeLength.Points(nativeDefaults.DefaultTabStopWidth.Value) : (global::OfficeIMO.OfficeLength?)null),
                    tabStops,
                    (paragraphFontSize.HasValue ? global::OfficeIMO.OfficeLength.Points(paragraphFontSize.Value) : (global::OfficeIMO.OfficeLength?)null),
                    lineSpacing, pagination.WidowControl, pagination.KeepTogether ?? false, pagination.KeepWithNext ?? false,
                    justification.JustificationMode, justification.JustifyExplicitLineBreaks, justification.JustifyLastLine, justification.UseWordJustificationSpacing,
                    fitText: cell.FitText) { AlignJustifiedRemainderRight = justification.AlignJustifiedRemainderRight, IndentsFromRight = justification.IndentsFromRight, CompressJustifiedWordSpaces = justification.CompressJustifiedWordSpaces,
                        AnchoredCanvas = drawings != null && drawings.TryGetValue(paragraph.Node(), out NativeCellDrawings? floating) && floating.Canvas != null
                            ? new PdfCore.PdfCanvasBlock(floating.Canvas.Items) { SpaceAbove = collapsedSpacing } : null, Frame = frame };
                paragraphs.Add(cellParagraph);
                if (blocks != null && !IsNativeNestedTableCellEndCarrier(cellElements, i, lastIndex, paragraph, getMarker, pagination))
                    blocks.Add(cellParagraph.ToBlock());
                pendingSpacingAfter = declaredSpacingAfter;
                i = lastIndex;
            }

            return new NativeCellText(runs, paragraphs, blocks);
        }

        private static List<PdfCore.PdfTextRun>?[]? PrepareNativeCellParagraphRuns(
            IReadOnlyList<WordElement> elements,
            NativeNoteNumbering? footnoteNumbersById,
            NativeTableStyleDefaults tableStyleDefaults,
            NativeDocumentDefaults nativeDefaults,
            NativeFontMap? nativeFontMap, IReadOnlyDictionary<OfficeXmlNode, PdfCore.PdfTextRun>? inlineImages,
            Dictionary<OfficeXmlNode, NativeCellDrawings>? drawings = null) {
            if (elements.Count < 2) {
                return null;
            }

            var prepared = new List<PdfCore.PdfTextRun>?[elements.Count];
            for (int index = 0; index < elements.Count; index++) {
                if (elements[index] is WordParagraph paragraph) {
                    prepared[index] = CreateNativeCellParagraphRuns(
                        paragraph,
                        footnoteNumbersById,
                        tableStyleDefaults,
                        nativeDefaults,
                        nativeFontMap, inlineImages, drawings: drawings);
                }
            }

            return prepared;
        }

        private static WordParagraph? GetNextNativeRenderableCellParagraph(
            IReadOnlyList<WordElement> elements,
            IReadOnlyList<List<PdfCore.PdfTextRun>?>? paragraphRunsByElement,
            int index) {
            for (int nextIndex = index + 1; nextIndex < elements.Count; nextIndex++) {
                if (elements[nextIndex] is not WordParagraph next) {
                    return null;
                }

                if (paragraphRunsByElement?[nextIndex]?.Count > 0 || ShouldRenderNativeEmptyParagraphLineBox(next)) {
                    return next;
                }
            }

            return null;
        }

        // Word compares the last paragraph of a cell with the first paragraph of the next cell in the row.
        private static WordParagraph? GetNativeNextCellParagraphInRow(
            WordTableCell cell,
            IReadOnlyList<WordElement> elements,
            IReadOnlyList<List<PdfCore.PdfTextRun>?>? paragraphRunsByElement,
            int index) {
            for (int nextIndex = index + 1; nextIndex < elements.Count; nextIndex++) {
                if (elements[nextIndex] is not WordParagraph next ||
                    paragraphRunsByElement?[nextIndex]?.Count > 0 || ShouldRenderNativeEmptyParagraphLineBox(next)) {
                    return null;
                }
            }

            // The next cell's content is read through the same projection that renders it, so a paragraph
            // inside a content control counts as the cell's first paragraph.
            IReadOnlyList<WordTableCell> cells = cell.Parent.Cells;
            OfficeXmlNode source = cell.Node();
            int position = -1;
            for (int i = 0; i < cells.Count; i++) if (cells[i].Node() == source) { position = i; break; }
            if (position < 0) return null;
            return position + 1 >= cells.Count ? null : EnumerateNativeTableCellElements(cells[position + 1]).FirstOrDefault() as WordParagraph;
        }

        private static string? ResolveNativeTableCellParagraphJustification(WordParagraph paragraph, NativeTableStyleDefaults tableStyleDefaults) =>
            ResolveNativeDisplayMathAlign(paragraph) switch {
                OfficeAlignment.Center => "center",
                OfficeAlignment.Right => "right",
                OfficeAlignment.Left => "left",
                _ => null
            } ?? ResolveNativeVisualJustification(ToNativeJustificationToken(paragraph.Justification) ??
                ResolveNativeTableAlignment(GetNativeParagraphStyleDefaults(paragraph), tableStyleDefaults), IsNativeBiDiParagraph(paragraph));

        /// <summary>The <c>w:jc</c> token of a paragraph alignment.</summary>
        private static string? ToNativeJustificationToken(WordParagraphAlignment? alignment) => alignment switch {
            null => null,
            WordParagraphAlignment.Left => "left",
            WordParagraphAlignment.Start => "start",
            WordParagraphAlignment.Center => "center",
            WordParagraphAlignment.Right => "right",
            WordParagraphAlignment.End => "end",
            WordParagraphAlignment.Both => "both",
            WordParagraphAlignment.MediumKashida => "mediumKashida",
            WordParagraphAlignment.Distribute => "distribute",
            WordParagraphAlignment.NumTab => "numTab",
            WordParagraphAlignment.HighKashida => "highKashida",
            WordParagraphAlignment.LowKashida => "lowKashida",
            WordParagraphAlignment.ThaiDistribute => "thaiDistribute",
            _ => throw new NotSupportedException("Unsupported paragraph alignment: " + alignment)
        };

        private static (double Left, double Right, double FirstLine) ResolveNativeTableCellParagraphIndentation(WordParagraph paragraph, NativeTableStyleDefaults tableStyleDefaults, bool listItem) {
            NativeParagraphStyleDefaults styleDefaults = GetNativeParagraphStyleDefaults(paragraph);
            (double? Left, double? Right, double? FirstLine) defaults = GetNativeDefaultParagraphIndentation(paragraph._document);
            double leftIndent = paragraph.IndentStart?.ToPoints() ?? styleDefaults.LeftIndent ?? tableStyleDefaults.ParagraphLeftIndent ?? defaults.Left ?? 0D;
            double rightIndent = paragraph.IndentEnd?.ToPoints() ?? styleDefaults.RightIndent ?? tableStyleDefaults.ParagraphRightIndent ?? defaults.Right ?? 0D;
            double firstLineIndent = paragraph.FirstLineIndent?.ToPoints() ?? styleDefaults.FirstLineIndent ?? tableStyleDefaults.ParagraphFirstLineIndent ?? defaults.FirstLine ?? 0D;
            WordDocumentTraversal.ListInfo? listInfo = listItem ? WordDocumentTraversal.GetListInfo(paragraph) : null;
            if (listInfo != null) {
                (leftIndent, firstLineIndent) = ResolveNativeListIndentation(paragraph, styleDefaults, listInfo.Value);
            }
            leftIndent = NormalizeNativeTableCellIndent(leftIndent);
            rightIndent = NormalizeNativeTableCellIndent(rightIndent);
            firstLineIndent = double.IsNaN(firstLineIndent) || double.IsInfinity(firstLineIndent) ? 0D : firstLineIndent;

            if (paragraph.HangingIndent.HasValue) {
                double hangingIndent = paragraph.HangingIndent.Value.ToPoints();
                firstLineIndent = -hangingIndent;
            }

            return (leftIndent, rightIndent, firstLineIndent);
        }

        private static double NormalizeNativeTableCellIndent(double value) =>
            double.IsNaN(value) || double.IsInfinity(value) ? 0D : value;

        private static double ResolveNativeTableCellParagraphFontSize(WordParagraph paragraph, NativeDocumentDefaults nativeDefaults, NativeParagraphStyleDefaults styleDefaults, NativeTableStyleDefaults tableStyleDefaults) =>
            paragraph.NativeFontSizePoints.HasValue && paragraph.NativeFontSizePoints.Value > 0
                ? paragraph.NativeFontSizePoints.Value
                : styleDefaults.FontSize ?? tableStyleDefaults.RunStyle.FontSize ?? nativeDefaults.FontSize;

        private static double ResolveNativeTableCellParagraphEffectiveFontSize(WordParagraph paragraph, NativeDocumentDefaults nativeDefaults, NativeParagraphStyleDefaults styleDefaults, NativeTableStyleDefaults tableStyleDefaults) {
            double tableFontSize = ResolveNativeTableCellParagraphFontSize(paragraph, nativeDefaults, styleDefaults, tableStyleDefaults);
            double paragraphFontSize = ResolveNativeParagraphEffectiveFontSize(paragraph, nativeDefaults, styleDefaults, tableStyleDefaults.RunStyle);
            return Math.Max(tableFontSize, paragraphFontSize);
        }

        private static double GetNativeCellParagraphSpacingBefore(
            WordParagraph paragraph,
            NativeDocumentDefaults nativeDefaults,
            NativeTableStyleDefaults tableStyleDefaults,
            NativeFontMap? nativeFontMap = null) {
            NativeParagraphStyleDefaults styleDefaults = GetNativeParagraphStyleDefaults(paragraph, tableStyleDefaults.RunStyle);
            double fontSize = ResolveNativeTableCellParagraphEffectiveFontSize(paragraph, nativeDefaults, styleDefaults, tableStyleDefaults);
            double lineHeight = ResolveNativeParagraphLineHeight(
                paragraph,
                fontSize,
                nativeDefaults,
                styleDefaults,
                nativeFontMap);
            if (ResolveNativeParagraphSpacing(paragraph, styleDefaults, nativeDefaults, tableStyleDefaults).BeforeAuto == true)
                return IsNativeCellBoundaryParagraph(paragraph, first: true) ? 0D : NativeAutomaticParagraphSpacing;
            OfficeXmlNode directSpacing = paragraph.Node().WChild("pPr").WChild("spacing");
            double spacingBefore = ResolveNativeParagraphSpacingInLines(paragraph, styleDefaults, nativeDefaults, tableStyleDefaults).Before ?? paragraph.SpacingBefore?.ToPoints() ??
                GetNativeSpacingBeforePoints(directSpacing, fontSize, lineHeight) ??
                styleDefaults.SpacingBefore ??
                tableStyleDefaults.ParagraphSpacingBefore ??
                (nativeDefaults.ParagraphSpacingBeforeDeclared ? nativeDefaults.ParagraphSpacingBefore : 0D);
            return spacingBefore > 0D && !double.IsNaN(spacingBefore) && !double.IsInfinity(spacingBefore) ? spacingBefore : 0D;
        }

        /// <summary>
        /// Word omits automatic spacing before the first paragraph and after the last
        /// paragraph of a table cell, and uses 14 pt between the paragraphs inside it.
        /// </summary>
        private static bool IsNativeCellBoundaryParagraph(WordParagraph paragraph, bool first) {
            OfficeXmlNode source = paragraph.Node();
            if (source.IsNone) return false;
            OfficeXmlNode cell = source.Ancestor(WordXml.W, "tc");
            if (cell.IsNone) return false;
            // Content controls are transparent: compare with the cell's own first or last
            // paragraph or nested table, wherever it sits.
            IEnumerable<OfficeXmlNode> blocks = cell.DescendantElements()
                .Where(element => (element.IsW("p") || element.IsW("tbl")) && element.IsModelElement() &&
                    element.Ancestor(WordXml.W, "tc") == cell);
            OfficeXmlNode boundary = first ? blocks.FirstOrDefault() : blocks.LastOrDefault();
            return boundary == source;
        }

        private static double GetNativeCellParagraphSpacingAfter(WordParagraph paragraph, NativeDocumentDefaults nativeDefaults) {
            return GetNativeCellParagraphSpacingAfter(paragraph, nativeDefaults, NativeTableStyleDefaults.Empty);
        }

        private static double GetNativeCellParagraphSpacingAfter(
            WordParagraph paragraph,
            NativeDocumentDefaults nativeDefaults,
            NativeTableStyleDefaults tableStyleDefaults,
            NativeFontMap? nativeFontMap = null) {
            NativeParagraphStyleDefaults styleDefaults = GetNativeParagraphStyleDefaults(paragraph, tableStyleDefaults.RunStyle);
            double fontSize = ResolveNativeTableCellParagraphEffectiveFontSize(paragraph, nativeDefaults, styleDefaults, tableStyleDefaults);
            double lineHeight = ResolveNativeParagraphLineHeight(
                paragraph,
                fontSize,
                nativeDefaults,
                styleDefaults,
                nativeFontMap);
            if (ResolveNativeParagraphSpacing(paragraph, styleDefaults, nativeDefaults, tableStyleDefaults).AfterAuto == true)
                return IsNativeCellBoundaryParagraph(paragraph, first: false) ? 0D : NativeAutomaticParagraphSpacing;
            OfficeXmlNode directSpacing = paragraph.Node().WChild("pPr").WChild("spacing");
            double spacingAfter = ResolveNativeParagraphSpacingInLines(paragraph, styleDefaults, nativeDefaults, tableStyleDefaults).After ?? paragraph.SpacingAfter?.ToPoints() ??
                GetNativeSpacingAfterPoints(directSpacing, fontSize, lineHeight) ??
                styleDefaults.SpacingAfter ??
                tableStyleDefaults.ParagraphSpacingAfter ??
                (nativeDefaults.ParagraphSpacingAfterDeclared ? nativeDefaults.ParagraphSpacingAfter : 0D);
            return spacingAfter > 0D && !double.IsNaN(spacingAfter) && !double.IsInfinity(spacingAfter) ? spacingAfter : 0D;
        }

        private static List<PdfCore.PdfTextRun> CreateNativeCellParagraphRuns(WordParagraph paragraph, NativeNoteNumbering? footnoteNumbersById) =>
            CreateNativeCellParagraphRuns(paragraph, footnoteNumbersById, NativeTableStyleDefaults.Empty, GetNativeDocumentDefaults(paragraph._document));

        /// <summary>The run without its leading page and column breaks, or null when nothing else is in it.</summary>
        private static WordParagraph? TrimNativeLeadingPageBreaks(WordParagraph run) {
            var rest = new List<OfficeXmlNode>();
            bool leading = true;
            foreach (OfficeXmlNode child in run.EffectiveRunContentNodes()) {
                if (child.IsW("rPr")) continue;
                // Empty text before the breaks takes no room either.
                if (leading && (child.IsW("lastRenderedPageBreak") || child.IsW("t") && child.InnerText.Length == 0 ||
                    child.IsW("br") && child.WAttr("type") is "page" or "column")) continue;
                leading = false;
                rest.Add(child);
            }
            return rest.Count == 0 ? null : CreateNativeRunContentView(run, rest);
        }

        private static List<PdfCore.PdfTextRun> CreateNativeCellParagraphRuns(WordParagraph paragraph, NativeNoteNumbering? footnoteNumbersById, NativeTableStyleDefaults tableStyleDefaults) {
            return CreateNativeCellParagraphRuns(paragraph, footnoteNumbersById, tableStyleDefaults, GetNativeDocumentDefaults(paragraph._document));
        }

        private static List<PdfCore.PdfTextRun> CreateNativeCellParagraphRuns(WordParagraph paragraph, NativeNoteNumbering? footnoteNumbersById, NativeTableStyleDefaults tableStyleDefaults, NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap = null, IReadOnlyDictionary<OfficeXmlNode, PdfCore.PdfTextRun>? inlineImages = null, bool hideEmptyCellMark = false,
            Dictionary<OfficeXmlNode, NativeCellDrawings>? drawings = null) {
            using NativePaintedPanelScope panel = EnterNativeCellParagraphPanel(paragraph);
            var result = new List<PdfCore.PdfTextRun>();
            var offGrid = new NativeOffGridRuns();
            var emittedNoteTokens = new HashSet<int>();
            List<WordParagraph> runs = nativeDefaults.RunningContentContext == null
                ? GetNativeRuns(paragraph, includeInlineContentControls: true)
                : GetNativeRunningContentRuns(paragraph, nativeDefaults.RunningContentContext);
            NativeCellDrawings? floating = null;
            if (drawings?.TryGetValue(paragraph.Node(), out floating) == true) runs = WithoutNativeCellDrawings(runs, floating);
            bool hasEquationContent = paragraph._document.EquationOccurrences(paragraph.Node()).Count > 0;
            string content = hasEquationContent
                ? AppendNativeTextWithEquation(paragraph.Text, paragraph)
                : paragraph.IsHyperlink && paragraph.Hyperlink != null ? paragraph.Hyperlink.Text : paragraph.Text;
            if (nativeDefaults.RunningContentContext != null && !hasEquationContent)
                content = AppendNativeHeaderFooterFormControlText(string.Concat(runs.Select(run => run.Text)), paragraph, inlineFields: true) ?? string.Empty;
            // The text of a placed box is drawn with the box.
            if (floating != null && runs.Count == 0 && !hasEquationContent) content = string.Empty;
            Dictionary<OfficeXmlNode, PdfCore.PdfTextRun>? inlineBoxes = floating is { InlineBoxes.Count: > 0 } ? floating.InlineBoxes : null;
            IReadOnlyList<WordParagraph> textRuns = inlineBoxes == null ? runs : runs.Where(run => !TryGetNativeInlineTextBox(inlineBoxes, run, out _, out _)).ToList();
            if (inlineBoxes != null) content = string.Concat(textRuns.Select(run => run.Text));
            bool hasRenderableRuns = inlineBoxes != null || runs.Any(run => IsNativeRenderableTextRun(run, paragraph));
            bool hasInlineImages = inlineImages != null && runs.Any(run =>
                !IsNativeHiddenTextRun(run, paragraph) && (run.EnumerateImages().Any(image =>
                    inlineImages.ContainsKey(image.OccurrenceNode())) || TryGetNativeInlineObject(inlineImages, run, out _)));
            bool shouldRenderDirectContent = ShouldRenderNativeDirectText(paragraph, runs, content);
            IReadOnlyList<WordTabStop> tabStops = GetNativeParagraphEffectiveTabStops(paragraph)
                .Where(tabStop => IsNativeRenderableTextTabStop(tabStop.Alignment)).ToArray();
            int tabIndex = 0;
            IReadOnlyList<OfficeXmlNode> repeatingSectionControls = GetNativeRepeatingSectionControls(paragraph).ToArray();
            var inlineControls = new NativeInlineContentControlProjection(tableCell: true);

            if ((hasRenderableRuns || hasInlineImages || runs.Any(run => HasNativeNoteContent(run, footnoteNumbersById, nativeDefaults))) && !hasEquationContent) {
                foreach (WordParagraph sourceRun in runs) {
                    offGrid.Next(result, sourceRun);
                    WordParagraph run = sourceRun;
                    if (IsNativeHiddenTextRun(run, paragraph)) {
                        continue;
                    }
                    if (TryGetNativeInlineTextBox(inlineBoxes, run, out OfficeXmlNode boxNode, out PdfCore.PdfTextRun? box)) {
                        result.AddRange(StyleNativeInlinePictures(new[] { (boxNode, box!) }, run, tableStyleDefaults, nativeDefaults, nativeFontMap, drawnObjects: true));
                        continue;
                    }
                    if (inlineControls.TryCreateRuns(run, tableStyleDefaults, nativeDefaults, nativeFontMap,
                        tabStops, ref tabIndex, out IReadOnlyList<PdfCore.PdfTextRun> controlRuns)) {
                        result.AddRange(controlRuns);
                        continue;
                    }
                    List<PdfCore.PdfTextRun>? objectsAfterText = null;
                    if (TryGetNativeInlineObject(inlineImages, run, out List<(OfficeXmlNode Node, PdfCore.PdfTextRun Object)> found)) {
                        List<PdfCore.PdfTextRun> inlineObjects = StyleNativeInlinePictures(found, run, tableStyleDefaults, nativeDefaults, nativeFontMap, drawnObjects: true);
                        if (!string.IsNullOrEmpty(run.Text) && IsNativeRunTextBeforeDrawing(run)) objectsAfterText = inlineObjects;
                        else result.AddRange(inlineObjects);
                        if (string.IsNullOrEmpty(run.Text)) continue;
                    }
                    if (run.IsImage && run.Image != null) {
                        if (inlineImages != null) {
                            foreach (WordImage image in run.EnumerateImages())
                                if (inlineImages.TryGetValue(image.OccurrenceNode(), out PdfCore.PdfTextRun? inline))
                                    result.AddRange(StyleNativeInlinePictures(new[] { (image.OccurrenceNode(), inline) }, run, tableStyleDefaults, nativeDefaults, nativeFontMap));
                        }
                        continue;
                    }

                    if (IsNativeTextWrappingBreak(run) && string.IsNullOrEmpty(run.Text)) {
                        AddNativeCellRun(result, "\n", run, tableStyleDefaults, nativeDefaults, nativeFontMap, tabStops, ref tabIndex);
                        continue;
                    }
                    // Word does not break pages inside a table cell, and a page or column break that comes
                    // before any content in the cell paragraph does not take a line either.
                    if (result.Count == 0 && run.IsBreak && run.Break?.BreakType is WordBreakType.Page or WordBreakType.Column) {
                        // Only the leading breaks go; a tab or line break after them in the same run stays.
                        if (TrimNativeLeadingPageBreaks(run) is not { } rest) continue;
                        run = rest;
                    }

                    if (!TryAddNativeNoteCellRun(result, run, footnoteNumbersById, tableStyleDefaults,
                        nativeDefaults, nativeFontMap, tabStops, ref tabIndex, emittedNoteTokens))
                        AddNativeCellRun(result, run, tableStyleDefaults, nativeDefaults, nativeFontMap, tabStops, ref tabIndex);
                    if (objectsAfterText != null) result.AddRange(objectsAfterText);
                }

                offGrid.Next(result, null);
                string? supplementalText = GetNativeSupplementalTextAfterRuns(content, textRuns);
                if (!string.IsNullOrEmpty(supplementalText)) {
                    AddNativeCellText(result, supplementalText!, paragraph, tableStyleDefaults, nativeDefaults, nativeFontMap, tabStops, ref tabIndex);
                }
            } else if (hasEquationContent) {
                AddNativeCellEquationContent(result, paragraph, tableStyleDefaults, nativeDefaults, nativeFontMap, tabStops, ref tabIndex,
                    footnoteNumbersById, emittedNoteTokens, offGrid);
            } else if (paragraph.IsHyperlink && paragraph.Hyperlink != null && !IsNativeHiddenTextRun(paragraph) && !string.IsNullOrEmpty(paragraph.Hyperlink.Text)) {
                AddNativeCellHyperlinkRun(result, paragraph.Hyperlink.Text, paragraph, paragraph.Hyperlink, tableStyleDefaults, nativeDefaults, nativeFontMap, tabStops, ref tabIndex);
            } else if (shouldRenderDirectContent) {
                AddNativeCellText(result, content, paragraph, tableStyleDefaults, nativeDefaults, nativeFontMap, tabStops, ref tabIndex);
            }

            foreach (OfficeXmlNode repeatingSection in repeatingSectionControls) {
                foreach (string itemText in GetNativeRepeatingSectionItems(repeatingSection)) {
                    if (string.IsNullOrWhiteSpace(itemText)) {
                        continue;
                    }

                    if (result.Count > 0) {
                        result.Add(PdfCore.PdfTextRun.LineBreak());
                        tabIndex = 0;
                    }

                    AddNativeCellText(result, itemText, paragraph, tableStyleDefaults, nativeDefaults, nativeFontMap, tabStops, ref tabIndex);
                }
            }

            if (footnoteNumbersById != null) {
                List<int> paragraphFootnoteNumbers = GetNativeParagraphFootnoteNumbers(paragraph, runs, Array.Empty<int>(), footnoteNumbersById);
                result.AddRange(CreateNativeNoteReferenceRuns(paragraph, paragraphFootnoteNumbers, footnoteNumbersById,
                    nativeDefaults, nativeFontMap, tableStyleDefaults.RunStyle, tableStyleDefaults.UseConfiguredTypography, emittedNoteTokens));
            }

            // Empty cells still contain a Word paragraph mark. Give that mark
            // its own resolved metrics instead of relying on the PDF table's
            // fallback leading for an empty or spacing-only rich-run list.
            // Keep authored zero cell margins and hidden paragraph marks intact.
            if (hideEmptyCellMark && result.Count == 0) return result;
            bool hasOnlySpacing = result.All(run => run.InlineElement == null && IsNativeTrailingSpacingOnly(run.Text));
            if ((hasOnlySpacing && ShouldRenderNativeEmptyParagraphLineBox(paragraph)) ||
                NeedsNativeParagraphMarkStrut(result, WordDocumentTraversal.GetListInfo(paragraph)?.MarkerVisible == true)) {
                result.Add(CreateNativeParagraphMarkStrut(paragraph, tableStyleDefaults, nativeDefaults, nativeFontMap));
            } else if (EndsWithNativePicture(result) && !PictureLineLeavesOutNativeMark(paragraph, tableStyleDefaults, nativeDefaults)) {
                PdfCore.PdfTextRun mark = CreateNativePictureLineStrut(paragraph, runs, tableStyleDefaults, nativeDefaults, nativeFontMap);
                mark.ContributesLineBoxDescent = false;
                result.Add(mark);
            }
            return StateNativeTextDirections(paragraph, ApplyNativeEastAsianSpacing(paragraph,
                ApplyNativeCharacterGrid(paragraph, AddNativePictureLineMarks(result, paragraph, runs, inlineImages, tableStyleDefaults, nativeDefaults, nativeFontMap), nativeDefaults, tableStyleDefaults, offGrid.Runs),
                nativeDefaults, nativeFontMap, tableStyleDefaults));
        }

        private static void AddNativeCellRun(List<PdfCore.PdfTextRun> target, WordParagraph run, NativeTableStyleDefaults tableStyleDefaults, NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap, IReadOnlyList<WordTabStop> tabStops, ref int tabIndex) {
            if (HasNativePositionalTabs(run)) {
                if (IsNativeHiddenTextRun(run)) return;
                foreach (OfficeXmlNode child in run.EffectiveRunContentNodes()) {
                    if (child.IsW("ptab")) {
                        target.Add(CreateNativePositionalTab(child, run, run, nativeDefaults, nativeFontMap, tableStyleDefaults));
                    } else {
                        WordParagraph view = CreateNativeRunContentView(run, new[] { child });
                        AddNativeCellRun(target, view.GetTextWithNonTextBreakReplacement('\n'), view, tableStyleDefaults, nativeDefaults, nativeFontMap, tabStops, ref tabIndex);
                    }
                }
                return;
            }
            AddNativeCellRun(target, run.GetTextWithNonTextBreakReplacement('\n'), run, tableStyleDefaults, nativeDefaults, nativeFontMap, tabStops, ref tabIndex);
        }

        private static void AddNativeCellRun(List<PdfCore.PdfTextRun> target, string text, WordParagraph run, NativeTableStyleDefaults tableStyleDefaults, NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap, IReadOnlyList<WordTabStop> tabStops, ref int tabIndex) {
            if (string.IsNullOrEmpty(text)) {
                return;
            }

            if (run.IsHyperlink && run.Hyperlink != null) {
                AddNativeCellHyperlinkRun(target, text, run, run.Hyperlink, tableStyleDefaults, nativeDefaults, nativeFontMap, tabStops, ref tabIndex);
                return;
            }

            AddNativeCasedCellTextRuns(target, text, run, tableStyleDefaults, nativeDefaults, nativeFontMap, tabStops, ref tabIndex);
        }

        private static void AddNativeCellEquationContent(List<PdfCore.PdfTextRun> target, WordParagraph paragraph,
            NativeTableStyleDefaults tableStyleDefaults, NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap,
            IReadOnlyList<WordTabStop> tabStops, ref int tabIndex, NativeNoteNumbering? notes, ISet<int> emittedNoteTokens,
            NativeOffGridRuns offGrid) {
            var controls = new NativeEquationControlRuns(paragraph, nativeDefaults);
            var inlineControls = new NativeInlineContentControlProjection(tableCell: true);
            foreach (WordEquationContentSegment segment in GetNativeVisibleEquationContentSegments(paragraph)) {
                WordParagraph sourceRun = CreateNativeEquationSegmentRun(segment, paragraph);
                if (controls.Find(segment, sourceRun) is { } segmentRuns) {
                    foreach (WordParagraph run in segmentRuns) {
                        offGrid.Next(target, run);
                        if (inlineControls.TryCreateRuns(run, tableStyleDefaults, nativeDefaults, nativeFontMap, tabStops, ref tabIndex,
                            out IReadOnlyList<PdfCore.PdfTextRun> controlRuns)) target.AddRange(controlRuns);
                        else AddNativeCellRun(target, run, tableStyleDefaults, nativeDefaults, nativeFontMap, tabStops, ref tabIndex);
                    }
                    continue;
                }
                offGrid.Next(target, sourceRun);
                if (segment.ArtifactNode().Exists && TryCreateNativeNoteMarker(segment.ArtifactNode(),
                    sourceRun, paragraph, notes, nativeDefaults, nativeFontMap, tableStyleDefaults.RunStyle,
                    tableStyleDefaults.UseConfiguredTypography, out PdfCore.PdfTextRun? marker, out int? token)) {
                    target.Add(marker!);
                    if (token.HasValue) emittedNoteTokens.Add(token.Value);
                    continue;
                }
                if (TryCreateNativeEquationRuns(segment, sourceRun, paragraph, tableStyleDefaults.RunStyle, nativeDefaults, nativeFontMap,
                    out List<PdfCore.PdfTextRun?> equationRuns)) {
                    foreach (PdfCore.PdfTextRun? equationRun in equationRuns) {
                        if (equationRun != null) target.Add(equationRun);
                        else AddNativeCellRun(target, "\n", sourceRun, tableStyleDefaults, nativeDefaults, nativeFontMap, tabStops, ref tabIndex);
                    }
                    continue;
                }
                string visibleText = GetNativeEquationSegmentText(segment);
                if (string.IsNullOrEmpty(visibleText)) continue;
                AddNativeCellRun(target, visibleText, sourceRun, tableStyleDefaults, nativeDefaults, nativeFontMap, tabStops, ref tabIndex);
            }
            offGrid.Next(target, null);
        }

        private static void AddNativeCellText(List<PdfCore.PdfTextRun> target, string text, WordParagraph paragraph, NativeTableStyleDefaults tableStyleDefaults, NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap, IReadOnlyList<WordTabStop> tabStops, ref int tabIndex) {
            AddNativeCasedCellTextRuns(target, text, paragraph, tableStyleDefaults, nativeDefaults, nativeFontMap, tabStops, ref tabIndex);
        }

        private static void AddNativeCellHyperlinkRun(List<PdfCore.PdfTextRun> target, string text, WordParagraph paragraph, WordHyperlink hyperlink, NativeTableStyleDefaults tableStyleDefaults, NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap, IReadOnlyList<WordTabStop> tabStops, ref int tabIndex) {
            AddNativeCasedCellTextRuns(target, text, paragraph, tableStyleDefaults, nativeDefaults, nativeFontMap, tabStops, ref tabIndex, hyperlink);
        }

        private static void AddNativeCasedCellTextRuns(List<PdfCore.PdfTextRun> target, string text, WordParagraph paragraph,
            NativeTableStyleDefaults tableStyleDefaults, NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap,
            IReadOnlyList<WordTabStop> tabStops, ref int tabIndex, WordHyperlink? hyperlink = null) {
            NativeResolvedTextStyle style = ResolveNativeTextRunStyle(paragraph, tableRunStyleDefaults: tableStyleDefaults.RunStyle,
                nativeDefaults: nativeDefaults, nativeFontMap: nativeFontMap);
            if (CreateNativeLegacyCheckBoxRun(text, paragraph, tableStyleDefaults, nativeDefaults, nativeFontMap, style) is { } checkBox) {
                target.Add(checkBox);
                return;
            }
            MapNativeSymbolFontText(ref text, ref style, paragraph, nativeFontMap);
            // The text can join the run before it.
            int firstRun = Math.Max(0, target.Count - 1);
            foreach (NativeCasedTextSegment segment in GetNativeCasedTextSegments(text, style)) {
                AddNativeCellTextRuns(target, segment.Text, value => hyperlink == null
                    ? CreateNativeCellTextRun(value, paragraph, tableStyleDefaults, nativeDefaults, nativeFontMap, segment.Style)
                    : CreateNativeCellLinkRun(value, paragraph, hyperlink, tableStyleDefaults, nativeDefaults, nativeFontMap, segment.Style), tabStops, ref tabIndex);
            }
            if (CurrentNativeReviewMarkup == null && CurrentNativeStyleReferences == null) return;
            List<PdfCore.PdfTextRun> added = KeepNativeBalloonAnchorAtItsWord(target.GetRange(firstRun, target.Count - firstRun));
            target.RemoveRange(firstRun, target.Count - firstRun);
            target.AddRange(added);
        }

        private static void AddNativeCellTextRuns(List<PdfCore.PdfTextRun> target, string text, Func<string, PdfCore.PdfTextRun> createRun, IReadOnlyList<WordTabStop> tabStops, ref int tabIndex) {
            int currentTabIndex = tabIndex;
            AddNativeTextSegments(
                text,
                value => AddOrMergeNativeCellTextRun(target, createRun(value)),
                () => target.Add(createRun("\n")),
                () => {
                    target.Add(CreateNativeCellTabRun(tabStops, currentTabIndex));
                    currentTabIndex++;
                },
                () => currentTabIndex = 0);
            tabIndex = currentTabIndex;
        }

        private static void AddOrMergeNativeCellTextRun(List<PdfCore.PdfTextRun> target, PdfCore.PdfTextRun run) {
            if (target.Count == 0 || !CanMergeNativeCellTextRuns(target[target.Count - 1], run)) {
                target.Add(run);
                return;
            }

            PdfCore.PdfTextRun previous = target[target.Count - 1];
            target[target.Count - 1] = previous.WithText(previous.Text + run.Text);
        }

        private static bool CanMergeNativeCellTextRuns(PdfCore.PdfTextRun left, PdfCore.PdfTextRun right) =>
            left.InlineElement == null && right.InlineElement == null &&
            // A strut, such as the one after an equation, paints no text.
            !left.IsLineBoxStrut && !right.IsLineBoxStrut &&
            ReferenceEquals(left.FormField, right.FormField) &&
            string.Equals(left.LayoutAnchor, right.LayoutAnchor, StringComparison.Ordinal) &&
            left.LinkUri == null &&
            left.FootnoteReference == null && right.FootnoteReference == null &&
            !left.ShowsPageNumber && !right.ShowsPageNumber &&
            left.LinkDestinationName == null &&
            right.LinkUri == null &&
            right.LinkDestinationName == null &&
            left.TabLeader == PdfCore.PdfTabLeaderStyle.None &&
            right.TabLeader == PdfCore.PdfTabLeaderStyle.None &&
            left.TabAlignment == PdfCore.PdfTabAlignment.Left &&
            right.TabAlignment == PdfCore.PdfTabAlignment.Left &&
            left.Text != "\n" &&
            left.Text != "\t" &&
            right.Text != "\n" &&
            right.Text != "\t" &&
            left.Bold == right.Bold &&
            left.UnderlineStyle == right.UnderlineStyle &&
            left.Italic == right.Italic &&
            left.StrikethroughStyle == right.StrikethroughStyle &&
            NullableDoubleEquals((left.FontSize?.ToPoints()), (right.FontSize?.ToPoints())) &&
            left.StandardFont == right.StandardFont &&
            string.Equals(left.FontFamily, right.FontFamily, StringComparison.OrdinalIgnoreCase) &&
            left.Baseline == right.Baseline &&
            left.BaselineShift == right.BaselineShift &&
            left.Hyphenation == right.Hyphenation &&
            left.LineBreakRules == right.LineBreakRules &&
            left.Embedding == right.Embedding &&
            left.IsLabel == right.IsLabel &&
            left.ScriptLineBox == right.ScriptLineBox &&
            Equals(left.Effects, right.Effects) &&
            left.HorizontalTextScaling == right.HorizontalTextScaling &&
            (left.CharacterSpacing.ToPoints()) == (right.CharacterSpacing.ToPoints()) &&
            left.FeatureSettings.Equals(right.FeatureSettings) &&
            Equals(left.Color, right.Color) &&
            Equals(left.BackgroundColor, right.BackgroundColor);

        private static PdfCore.PdfTextRun CreateNativeCellTextRun(string text, WordParagraph paragraph, NativeTableStyleDefaults? tableStyleDefaults = null, NativeDocumentDefaults? nativeDefaults = null, NativeFontMap? nativeFontMap = null, NativeResolvedTextStyle? resolvedStyle = null) {
            tableStyleDefaults ??= NativeTableStyleDefaults.Empty;
            NativeResolvedTextStyle style = resolvedStyle ?? ResolveNativeTextRunStyle(paragraph, tableRunStyleDefaults: tableStyleDefaults.RunStyle, nativeDefaults: nativeDefaults, nativeFontMap: nativeFontMap);
            return ApplyNativeReviewMarkup(style.ApplyTo(new PdfCore.PdfTextRun(
                ApplyNativeTextTransform(text, paragraph, tableRunStyleDefaults: tableStyleDefaults.RunStyle, nativeDefaults: nativeDefaults, nativeFontMap: nativeFontMap),
                bold: style.Bold,
                underline: style.Underline,
                color: style.Color,
                italic: style.Italic,
                strikethrough: style.Strike,
                fontSize: ((double?)(style.FontSize ?? (tableStyleDefaults.UseConfiguredTypography ? null :
                    nativeFontMap?.DefaultFontSize ?? (nativeDefaults ?? GetNativeDocumentDefaults(paragraph._document)).FontSize)) is double physicalLength1 ? global::OfficeIMO.OfficeLength.Points(physicalLength1) : (global::OfficeIMO.OfficeLength?)null),
                standardFont: style.Font,
                baseline: style.Baseline,
                backgroundColor: style.BackgroundColor,
                fontFamily: style.FontFamily,
                underlineStyle: style.UnderlineStyle,
                strikethroughStyle: style.StrikeStyle)), paragraph, style);
        }

        private static PdfCore.PdfTextRun CreateNativeCellLinkRun(string text, WordParagraph paragraph, WordHyperlink hyperlink, NativeTableStyleDefaults? tableStyleDefaults = null, NativeDocumentDefaults? nativeDefaults = null, NativeFontMap? nativeFontMap = null, NativeResolvedTextStyle? resolvedStyle = null) {
            tableStyleDefaults ??= NativeTableStyleDefaults.Empty;
            Uri? uri = hyperlink.Uri;
            string? linkUri = uri != null && uri.IsAbsoluteUri ? uri.AbsoluteUri : null;
            string? sourceBookmark = linkUri != null || string.IsNullOrWhiteSpace(hyperlink.Anchor) ? null : hyperlink.Anchor;
            NativeBookmarkTargets? bookmarks = nativeDefaults?.BookmarkTargets;
            string? destinationName = bookmarks == null ? sourceBookmark : bookmarks.Resolve(sourceBookmark);
            if (linkUri == null && sourceBookmark == null) {
                return CreateNativeCellTextRun(text, paragraph, tableStyleDefaults, nativeDefaults, nativeFontMap, resolvedStyle);
            }

            string? contents = (linkUri == null && destinationName == null) || string.IsNullOrWhiteSpace(hyperlink.Tooltip) ? null : hyperlink.Tooltip;
            if (string.IsNullOrWhiteSpace(text)) {
                // PDF link annotations need visible text; a space run keeps the link's formatting without a target.
                linkUri = null;
                destinationName = null;
                contents = null;
            }

            NativeResolvedTextStyle style = resolvedStyle ?? ResolveNativeTextRunStyle(paragraph, tableRunStyleDefaults: tableStyleDefaults.RunStyle, nativeDefaults: nativeDefaults, nativeFontMap: nativeFontMap);
            return ApplyNativeReviewMarkup(style.ApplyTo(new PdfCore.PdfTextRun(
                ApplyNativeTextTransform(text, paragraph, tableRunStyleDefaults: tableStyleDefaults.RunStyle, nativeDefaults: nativeDefaults, nativeFontMap: nativeFontMap),
                bold: style.Bold,
                underline: style.Underline,
                color: style.Color,
                italic: style.Italic,
                strikethrough: style.Strike,
                fontSize: ((double?)(style.FontSize ?? (tableStyleDefaults.UseConfiguredTypography ? null :
                    nativeFontMap?.DefaultFontSize ?? (nativeDefaults ?? GetNativeDocumentDefaults(paragraph._document)).FontSize)) is double physicalLength2 ? global::OfficeIMO.OfficeLength.Points(physicalLength2) : (global::OfficeIMO.OfficeLength?)null),
                standardFont: style.Font,
                linkUri: linkUri,
                linkContents: contents,
                baseline: style.Baseline,
                linkDestinationName: destinationName,
                backgroundColor: style.BackgroundColor,
                fontFamily: style.FontFamily,
                underlineStyle: style.Underline
                    ? style.UnderlineStyle == OfficeTextDecorationStyle.None
                        ? OfficeTextDecorationStyle.Single
                        : style.UnderlineStyle
                    : OfficeTextDecorationStyle.None,
                strikethroughStyle: style.StrikeStyle)), paragraph, style);
        }

        private static PdfCore.PdfTextRun CreateNativeCellTabRun(IReadOnlyList<WordTabStop> tabStops, int tabIndex) {
            if (tabIndex < tabStops.Count) {
                WordTabStop tabStop = tabStops[tabIndex];
                return PdfCore.PdfTextRun.Tab(MapNativeTabLeader(tabStop.Leader), MapNativeTabAlignment(tabStop.Alignment));
            }

            return PdfCore.PdfTextRun.Tab();
        }

        private static string GetNativeCellText(WordTableCell cell, NativeNoteNumbering? footnoteNumbersById) {
            var parts = new List<string>();
            foreach (WordParagraph paragraph in EnumerateNativeTableCellParagraphs(cell)) {
                string? paragraphText = GetNativeCellParagraphText(paragraph);
                if (!string.IsNullOrEmpty(paragraphText)) {
                    string text = paragraphText;
                    if (footnoteNumbersById != null) {
                        List<int> paragraphFootnoteNumbers = GetNativeParagraphFootnoteNumbers(paragraph, GetNativeRuns(paragraph), Array.Empty<int>(), footnoteNumbersById);
                        if (paragraphFootnoteNumbers.Count > 0) {
                            text += string.Concat(paragraphFootnoteNumbers.Select(footnoteNumbersById.GetLabel));
                        }
                    }

                    parts.Add(text);
                }
            }

            return string.Join(Environment.NewLine, parts);
        }

        private static IEnumerable<WordParagraph> GetNativeCellParagraphs(WordTableCell cell) {
            foreach (WordElement element in CollapseNativeParagraphElements(cell.Paragraphs.Cast<WordElement>())) {
                if (element is WordParagraph paragraph) {
                    yield return paragraph;
                }
            }
        }

        /// <summary>
        /// Tells whether a cell paragraph shows any non-white-space text. Capitalization can't
        /// change that answer, so this skips the run style resolution the displayed text needs.
        /// The view that stands for a paragraph is a hyperlink's when the paragraph starts with one.
        /// Its text counts, including the cached text of a content control in it, which the runs
        /// leave out. When it is blank, the visible text can be in the runs after it, so every run is read.
        /// </summary>
        private static bool HasNativeCellParagraphVisibleText(WordParagraph paragraph) =>
            !string.IsNullOrWhiteSpace(GetNativeCellParagraphText(paragraph, applyTextTransform: false)) ||
            paragraph.IsHyperlink && !string.IsNullOrWhiteSpace(GetNativeCellParagraphText(paragraph, applyTextTransform: false, everyRun: true));

        private static string GetNativeCellParagraphText(WordParagraph paragraph, bool applyTextTransform = true, bool everyRun = false) {
            List<WordParagraph> runs = GetNativeRuns(paragraph);
            if (paragraph._document.EquationOccurrences(paragraph.Node()).Count > 0) {
                return Transform(AppendNativeTextWithEquation(paragraph.Text, paragraph), paragraph);
            }
            if (!everyRun && paragraph.IsHyperlink && paragraph.Hyperlink != null && !IsNativeHiddenTextRun(paragraph) && !string.IsNullOrEmpty(paragraph.Hyperlink.Text)) {
                return Transform(paragraph.Hyperlink.Text, paragraph);
            }

            if (runs.Count == 0 && !IsNativeHiddenTextRun(paragraph) && !string.IsNullOrEmpty(paragraph.Text)) {
                return Transform(AppendNativeTextWithEquation(paragraph.Text, paragraph), paragraph);
            }

            var parts = new List<string>();
            foreach (WordParagraph run in runs) {
                if (IsNativeHiddenTextRun(run, paragraph)) {
                    continue;
                }

                string runText = run.IsHyperlink && run.Hyperlink != null ? run.Hyperlink.Text : run.Text;
                if (!string.IsNullOrEmpty(runText)) {
                    parts.Add(Transform(runText, run, paragraph));
                }
            }

            string text = string.Concat(parts);
            return AppendNativeTextWithEquation(text, paragraph);

            string Transform(string value, WordParagraph source, WordParagraph? fallback = null) => applyTextTransform
                ? ApplyNativeTextTransform(value, source, fallback)
                : value;
        }

    }
}
