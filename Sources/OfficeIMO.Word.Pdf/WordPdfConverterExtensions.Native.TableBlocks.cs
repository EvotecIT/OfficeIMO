using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        /// <summary>Projects source rows, styles and content once for both ordinary and contained table flow.</summary>
        private static PdfCore.TableBlock? BuildNativeTableBlock(WordTable table, Func<WordParagraph, (int Level, string Marker)?>? getMarker, NativeNoteNumbering? footnoteNumbersById, WordPdfExportOptions? options, double? contentWidth, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap, bool supportsPositionedTables, int tableNestingDepth = 0, INativePdfFlow? flow = null) {
            EnsureNativeTableDepth(tableNestingDepth);
            TableLayout layout = TableLayoutCache.GetLayout(table);
            if (layout.Rows.Count == 0) return null;
            bool hasExplicitDefaultTableStyle = options?.PdfOptions?.HasExplicitDefaultTableStyle == true;
            NativeTableStyleDefaults tableStyleDefaults = GetNativeTableStyleDefaults(
                table,
                nativeDefaults,
                ignoreFallbackTableStyle: hasExplicitDefaultTableStyle);
            bool hasNestedTables = HasNativeNestedTables(table);
            bool preservesNestedTables = hasNestedTables &&
                CanProjectNativeContainedTable(table, options, nativeDefaults, nativeFontMap, tableNestingDepth);
            if (hasNestedTables && !preservesNestedTables && options != null)
                AddNativeNestedTableLayoutWarning(options, "table");
            bool usesAutoFitLayout = ShouldUseNativeAutoFitTableLayout(table, tableStyleDefaults);
            var rows = new List<PdfCore.PdfTableCell[]>();
            var directCellBorders = new Dictionary<(int Row, int Column), NativeDirectCellBorders>();
            var cellPaddings = new Dictionary<(int Row, int Column), PdfCore.PdfCellPadding>();
            var cellAlignments = new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeAlignment>();
            var cellVerticalAlignments = new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeTextVerticalAlignment>();
            NativeTableColumnAlignments tableAlignments = CreateNativeTableColumnAlignments(layout);
            List<global::OfficeIMO.OfficeAlignment>? horizontalAlignments = tableAlignments.Horizontal;
            List<global::OfficeIMO.OfficeTextVerticalAlignment>? verticalAlignments = tableAlignments.Vertical;
            int tableColumnCount = GetNativeTableColumnCount(layout);
            int repeatedHeaderRowCount = GetNativeTableRepeatedHeaderRowCount(table, layout.Rows.Count);
            int visualHeaderRowCount = GetNativeTableVisualHeaderRowCount(table, layout.Rows.Count, repeatedHeaderRowCount);
            int footerStartRowIndex = table.ConditionalFormattingLastRow == true && layout.Rows.Count > visualHeaderRowCount
                ? layout.Rows.Count - 1
                : layout.Rows.Count;
            IReadOnlyList<WordTableRow> sourceRows = GetNativeVisibleTableRows(table);
            // Equations wrap inside the margins the table style gives their row or column, resolved once for the tables that have one.
            var equationMargins = new Lazy<PdfCore.PdfTableStyle>(() => {
                var margins = new PdfCore.PdfTableStyle { HeaderRowCount = visualHeaderRowCount };
                ApplyNativeTableConditionalPaddings(table, layout, tableStyleDefaults, margins);
                return margins;
            });
            double? fixedTableWidth = usesAutoFitLayout ? null
                : GetNativeTablePreferredWidth(table.PropertiesNode().WChild("tblW"), contentWidth) ??
                    GetNativeTablePreferredWidth(tableStyleDefaults.PreferredWidth, contentWidth);
            // The fills of a configured style decide the color of the text built below.
            PdfCore.PdfTableStyle style = CreateNativeTableStyle(
                table,
                layout.Rows.Count,
                options,
                contentWidth,
                nativeDefaults,
                tableStyleDefaults,
                layout,
                nativeFontMap);
            bool usesConfiguredStyle = hasExplicitDefaultTableStyle && ResolveNativeWordTableStyle(table, hasExplicitDefaultTableStyle) == null;
            for (int rowIndex = 0; rowIndex < layout.Rows.Count; rowIndex++) {
                IReadOnlyList<WordTableCell> row = layout.Rows[rowIndex];
                PdfCore.PdfCellPadding? rowMargins = ReadNativeTableRowMarginExceptions(sourceRows[rowIndex]);
                var nativeCells = new List<PdfCore.PdfTableCell>();
                int logicalColumnIndex = GetNativeTableRowStartColumn(layout, rowIndex);
                AddNativeTableGridBeforePlaceholders(nativeCells, logicalColumnIndex);
                for (int columnIndex = 0; columnIndex < row.Count; columnIndex++) {
                    WordTableCell cell = row[columnIndex];
                    if (IsNativeHorizontalMergeContinuation(cell)) {
                        continue;
                    }

                    int columnSpan = GetNativeCellColumnSpan(cell);
                    // Vertical continuations still contribute margins to the physical row box,
                    // even though their text/content is rendered by the spanning anchor.
                    PdfCore.PdfCellPadding? padding = CreateNativeTableCellPadding(cell);
                    if (rowMargins != null) padding = MergeNativeCellPadding(rowMargins, padding);
                    if (padding != null) {
                        cellPaddings[(rowIndex, logicalColumnIndex)] = padding;
                    }
                    if (IsNativeVerticalMergeContinuation(cell)) {
                        logicalColumnIndex += columnSpan;
                        continue;
                    }

                    using NativeConfiguredCellFillScope cellFill = EnterNativeConfiguredCellFill(cell, style, usesConfiguredStyle,
                        rowIndex, layout.Rows.Count, logicalColumnIndex, options?.PdfOptions.Theme);
                    NativeTableStyleDefaults cellStyleDefaults = GetNativeTableCellStyleDefaults(
                        table,
                        tableStyleDefaults,
                        rowIndex,
                        logicalColumnIndex,
                        columnSpan,
                        tableColumnCount,
                        visualHeaderRowCount,
                        footerStartRowIndex);
                    // The nested tables of an ordered cell bring their own pictures and drawings.
                    bool ordersBlocks = preservesNestedTables && IsNativeContainedFlowCell(cell);
                    Dictionary<OfficeXmlNode, NativeCellDrawings>? drawings = flow == null || nativeDefaults.NoteContentSection != null ? null
                        : CreateNativeCellDrawings(flow, cell, getMarker, footnoteNumbersById, options, nativeDefaults, nativeFontMap);
                    NativeTableCellEmbeddedContent embeddedContent = CreateNativeTableCellEmbeddedContent(cell, options,
                        // As in the body, a line of pictures alone stands on the leading that its text would carry.
                        paragraph => MeasureNativePictureLines(paragraph, GetNativeRuns(paragraph, includeInlineContentControls: true), nativeDefaults, nativeFontMap, cellStyleDefaults,
                            labelled: getMarker?.Invoke(paragraph) != null),
                        interactiveControls: nativeDefaults.RunningContentContext == null, drawings: drawings, includeNestedTables: !ordersBlocks, nativeFontMap: nativeFontMap,
                        layOutGroupText: drawings == null ? null : paragraph => CreateNativeGroupTextLayout(flow!, paragraph.GetBodySection() ?? nativeDefaults.RunningContentSection,
                            getMarker, footnoteNumbersById, options, nativeDefaults, nativeFontMap));
                    NativeCellText cellText = CreateNativeCellText(
                        cell,
                        footnoteNumbersById,
                        nativeFontMap.MathFonts != null && cell.Node().HasDescendant(WordXml.M, "oMath")
                            ? nativeDefaults with {
                                EquationWidth = ResolveNativeCellEquationWidth(table, layout, cell, logicalColumnIndex, columnSpan,
                                    MergeNativeCellPadding(equationMargins.Value.CellPaddings != null &&
                                        equationMargins.Value.CellPaddings.TryGetValue((rowIndex, logicalColumnIndex), out PdfCore.PdfCellPadding? conditional)
                                            ? conditional : null, padding),
                                    cellStyleDefaults, fixedTableWidth, contentWidth)
                            } : nativeDefaults,
                        cellStyleDefaults,
                        nativeFontMap,
                        getMarker,
                        ignoreFallbackTableStyle: hasExplicitDefaultTableStyle,
                        options: options,
                        inlineImages: embeddedContent.InlineImages,
                        tableNestingDepth: tableNestingDepth,
                        drawings: drawings,
                        preserveNestedBlocks: ordersBlocks, flow: flow);
                    int rowSpan = GetNativeCellRowSpan(cell);
                    nativeCells.Add(new PdfCore.PdfTableCell(
                        cellText.Runs,
                        cellText.Paragraphs,
                        columnSpan,
                        rowSpan: rowSpan,
                        checkBoxes: embeddedContent.CheckBoxes.Count == 0 ? null : embeddedContent.CheckBoxes,
                        formFields: embeddedContent.FormFields.Count == 0 ? null : embeddedContent.FormFields,
                        images: embeddedContent.Images.Count == 0 ? null : embeddedContent.Images,
                        // Word no-wrap changes automatic sizing. Fixed-layout tables and
                        // cells with absolute preferred widths still wrap their content.
                        noWrap: usesAutoFitLayout && WordTableWidthNative.CanDisableCellWrapping(cell) && !cell.WrapText,
                        textRotation: GetNativeCellTextRotation(cell),
                        blocks: cellText.Blocks) {
                        // The end of a cell takes no line below a nested table, also when that table is hidden.
                        SuppressEmptyLine = cellText.Blocks != null ? cellText.Blocks.Count == 0 && IsNativeContainedFlowCell(cell)
                            : cellText.Runs.Count == 0 && cellText.Paragraphs.Count <= 1 && HasNativeHiddenCellMark(cell),
                        OrientedRowTextHeight = GetNativeOrientedCellMarkHeight(cell, cellText.Runs, embeddedContent,
                            nativeDefaults, cellStyleDefaults, nativeFontMap)
                    });

                    NativeDirectCellBorders cellBorders = GetNativeDirectCellBorders(layout, cell, rowIndex, logicalColumnIndex);
                    if (HasNativeDirectCellBorder(cellBorders)) {
                        directCellBorders[(rowIndex, logicalColumnIndex)] = cellBorders;
                    }

                    global::OfficeIMO.OfficeAlignment cellAlignment = GetNativeCellHorizontalAlignment(cell);
                    if (cellAlignment != global::OfficeIMO.OfficeAlignment.Left) {
                        cellAlignments[(rowIndex, logicalColumnIndex)] = cellAlignment;
                    }

                    global::OfficeIMO.OfficeTextVerticalAlignment? cellVerticalAlignment = ResolveNativeTableCellVerticalAlignment(cell, cellStyleDefaults);
                    if (cellVerticalAlignment.HasValue) {
                        cellVerticalAlignments[(rowIndex, logicalColumnIndex)] = cellVerticalAlignment.Value;
                    }

                    logicalColumnIndex += columnSpan;
                }

                AddNativeTableGridAfterPlaceholders(nativeCells, GetNativeTableRowTrailingColumnCount(layout, rowIndex));
                rows.Add(nativeCells.ToArray());
            }

            if (rows.Count == 0) {
                return null;
            }

            OfficeXmlNode tablePosition = GetNativeTablePosition(table);
            if (IsNativeFloatingTablePosition(tablePosition)) {
                // A nested table floats in its cell.
                style.ConsumesVerticalFlow = tableNestingDepth > 0;
                if (!supportsPositionedTables && tableNestingDepth == 0 && options != null) {
                    AddNativeExportWarning(options,
                        "native-positioned-table-wrap-approximation",
                        "table",
                        "Positioned table wrapping in a flow container without positioned-table support is approximated.");
                }
                if (supportsPositionedTables || tableNestingDepth > 0) {
                    // Word draws floating tables over each other also where w:tblOverlap forbids it.
                    style.Position = CreateNativeTablePosition(tablePosition, allowOverlap: true, UsesModernNativeWordLayout(table.Document),
                        framedRows: GetNativeTableRowGroup(table)?.Position.Exists == true);
                    // tblpX is a placement coordinate, not a width reservation.
                    style.IndentStart = global::OfficeIMO.OfficeLength.Points(0);
                }
            }
            ApplyNativeDirectCellBorders(style, layout, directCellBorders);
            if (style.CellBorders != null && !UsesNativeSeparateTableCellBorders(table, style, tableStyleDefaults)) {
                ReconcileNativeSharedBorders(table, layout, tableStyleDefaults, style, directCellBorders, options);
            }

            if (cellPaddings.Count > 0) {
                if (style.CellPaddings == null) {
                    style.CellPaddings = cellPaddings;
                } else {
                    var mergedPaddings = style.CellPaddings.ToDictionary(static pair => pair.Key, static pair => pair.Value);
                    foreach (var cellPadding in cellPaddings) {
                        mergedPaddings[cellPadding.Key] = MergeNativeCellPadding(
                            mergedPaddings.TryGetValue(cellPadding.Key, out PdfCore.PdfCellPadding? existing) ? existing : null,
                            cellPadding.Value)!;
                    }

                    style.CellPaddings = mergedPaddings;
                }
            }

            if (cellAlignments.Count > 0) {
                style.CellAlignments = cellAlignments;
            }

            if (cellVerticalAlignments.Count > 0) {
                if (style.CellVerticalAlignments == null) {
                    style.CellVerticalAlignments = cellVerticalAlignments;
                } else {
                    var mergedVerticalAlignments = style.CellVerticalAlignments.ToDictionary(static pair => pair.Key, static pair => pair.Value);
                    foreach (var cellVerticalAlignment in cellVerticalAlignments) {
                        mergedVerticalAlignments[cellVerticalAlignment.Key] = cellVerticalAlignment.Value;
                    }

                    style.CellVerticalAlignments = mergedVerticalAlignments;
                }
            }

            ApplyNativeTablePercentageWidth(table, layout, style, contentWidth, tableStyleDefaults);
            ApplyNativeTableBorderFrame(table, layout, style, tableStyleDefaults);
            ApplyNativeUnspacedTableRowMargins(table, layout, style, tableStyleDefaults,
                cellsSetBorders: directCellBorders.Count > 0 || HasNativeConditionalCellBorders(table, tableStyleDefaults));
            // An explicit PDF table style retains its presentation placement.
            // Source compatibility geometry applies to the Word-owned style path.
            if (!usesConfiguredStyle)
                ApplyNativeInlineTablePlacement(table, layout, style, tableStyleDefaults, containedTable: tableNestingDepth > 0);
            if (tableNestingDepth > 0) {
                // The containing cell is already a physical frame. Retain its
                // authored cell margins while compressing only grid flexibility.
                if (!style.AutoFitColumns) style.CompressFixedColumnsAboveMinimums = true;
                ApplyNativeContainedTablePercentageWidth(table, layout, style, tableStyleDefaults);
            }
            ApplyNativeFixedTableMinimumWidths(layout, style,
                includeConstrainedAutoFit: style.PreserveAuthoredPreferencesAtWidthLimit);
            ApplyNativeZeroSpacingCellMargins(layout, style);
            ApplyNativeFixedPercentageColumnPreferences(layout, style);
            ApplyNativeAutomaticTableFrameWidth(layout, style, contentWidth,
                tableNestingDepth > 0 ? 0D : GetNativeLegacyFrameMargins(table, layout, style, tableStyleDefaults));
            ApplyNativeColumnWidths(table, layout, style, contentWidth);
            ApplyNativeCellMarginMinimumWidths(layout, style);
            ApplyNativeJoinedTableColumns(table, layout, style, nativeDefaults, tableStyleDefaults, contentWidth);
            ShrinkNativeFixedColumns(style);
            if (tableNestingDepth == 0) LimitNativeFixedTableExtent(table, layout, style, tableStyleDefaults);
            SettleNativeFixedCellWidths(layout, style);
            ApplyNativeAutomaticColumnFit(table, layout, style, contentWidth, tableStyleDefaults,
                // A table with a style of its own in the document takes nothing from the caller's.
                usesConfiguredStyle
                    ? options!.PdfOptions!.DefaultTableStyle : null, containedTable: tableNestingDepth > 0);
            style = CreateNativeNoteTableStyle(table, style, nativeDefaults);

            if (horizontalAlignments != null) {
                style.Alignments = horizontalAlignments;
            }

            if (verticalAlignments != null) {
                style.VerticalAlignments = verticalAlignments;
            }

            var block = new PdfCore.TableBlock(rows, MapNativeTableAlignment(ResolveNativeTableAlignment(table, tableStyleDefaults)), style);
            if (tableStyleDefaults.RightToLeft) block = MirrorNativeTable(block, IsNativeFloatingTablePosition(tablePosition));
            if (block.Style is { Position: { } position, BorderFrame.ReserveCellBorderOutsets: true } positioned) {
                var (tops, bottoms) = PdfCore.PdfWriter.MeasureTableCellBorderFlowOutsets(block);
                positioned.Position = position.WithBorderOutsets(tops.FirstOrDefault(), bottoms.LastOrDefault());
            }
            return block;
        }

    }
}
