using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private static void RenderNativeTable(INativePdfFlow pdf, WordTable table, Func<WordParagraph, (int Level, string Marker)?> getMarker, NativeNoteNumbering footnoteNumbersById, WordPdfExportOptions? options, double? contentWidth, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
            RecordNativeBodyTableDiagnostics(table, options, "body table");
            RenderNativeTableRowGroups(table, () => RenderNativeTableRows(pdf, table, getMarker, footnoteNumbersById, options,
                contentWidth, nativeDefaults, nativeFontMap));
        }

        private static void RenderNativeTableRows(INativePdfFlow pdf, WordTable table, Func<WordParagraph, (int Level, string Marker)?> getMarker, NativeNoteNumbering footnoteNumbersById, WordPdfExportOptions? options, double? contentWidth, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
            PdfCore.TableBlock? block = BuildNativeTableBlock(table, getMarker, footnoteNumbersById, options,
                contentWidth, nativeDefaults, nativeFontMap, pdf.SupportsPositionedTables, flow: pdf);
            if (block == null) return;
            // Headers, footers and notes have no pages to break.
            if (nativeDefaults.RunningContentContext == null && nativeDefaults.NoteContentSection == null) {
                // A first row that starts a new page takes the whole table there.
                IReadOnlyList<WordTableRow> rows = GetNativeVisibleTableRows(table);
                if (rows.Count > 0 && StartsNativeTableRowOnNewPage(rows[0])) pdf.PageBreak();
                ApplyNativeTableRowPageBreaks(table, block);
            }
            pdf.Table(block.Cells.Select(row => row.ToArray()), block.Alignment, block.Style);
        }

        /// <summary>
        /// Starts each later row whose first paragraph has page-break-before on a new page, repeating header rows
        /// there as Word does. Positioned tables are left as they are: Word moves their rows too, but its page count
        /// for them is not yet understood.
        /// </summary>
        private static void ApplyNativeTableRowPageBreaks(WordTable table, PdfCore.TableBlock block) {
            if (block.Style is not { Position: null } style) return;
            IReadOnlyList<WordTableRow> rows = GetNativeVisibleTableRows(table);
            int count = Math.Min(rows.Count, block.Cells.Count);
            bool[]? breaks = null;
            for (int index = 1; index < count; index++) {
                if (!StartsNativeTableRowOnNewPage(rows[index])) continue;
                // Breaks set by the caller's table style stay.
                breaks ??= Enumerable.Range(0, Math.Max(count, style.RowPageBreakBefore?.Count ?? 0))
                    .Select(row => PdfCore.PdfWriter.GetTableRowPageBreakBefore(style, row)).ToArray();
                breaks[index] = true;
            }
            if (breaks != null) style.RowPageBreakBefore = breaks;
        }

        /// <summary>
        /// Word starts a table row on a new page when the first paragraph of the row's first cell, content controls
        /// looked through, has page-break-before, set directly or by its style. The setting on any other paragraph
        /// of the row moves nothing.
        /// </summary>
        private static bool StartsNativeTableRowOnNewPage(WordTableRow row) {
            IReadOnlyList<WordTableCell> cells = row.Cells;
            if (cells.Count == 0) return false;
            return EnumerateNativeTableCellElements(cells[0]).FirstOrDefault() is WordParagraph paragraph &&
                HasNativePageBreakBefore(paragraph);
        }

        private static PdfCore.PdfTableStyle CreateNativeTableStyle(WordTable table, int rowCount, WordPdfExportOptions? options) =>
            CreateNativeTableStyle(table, rowCount, options, null);

        private static PdfCore.PdfTableStyle CreateNativeTableStyle(WordTable table, int rowCount, WordPdfExportOptions? options, double? contentWidth) =>
            CreateNativeTableStyle(table, rowCount, options, contentWidth, GetNativeDocumentDefaults(table.Document));

        private static PdfCore.PdfTableStyle CreateNativeTableStyle(WordTable table, int rowCount, WordPdfExportOptions? options, double? contentWidth, NativeDocumentDefaults nativeDefaults) {
            bool hasExplicitDefaultTableStyle = options?.PdfOptions?.HasExplicitDefaultTableStyle == true;
            NativeTableStyleDefaults tableStyleDefaults = GetNativeTableStyleDefaults(
                table,
                nativeDefaults,
                ignoreFallbackTableStyle: hasExplicitDefaultTableStyle);
            return CreateNativeTableStyle(table, rowCount, options, contentWidth, nativeDefaults, tableStyleDefaults, TableLayoutCache.GetLayout(table));
        }

        private static PdfCore.PdfTableStyle CreateNativeTableStyle(
            WordTable table,
            int rowCount,
            WordPdfExportOptions? options,
            double? contentWidth,
            NativeDocumentDefaults nativeDefaults,
            NativeTableStyleDefaults tableStyleDefaults,
            TableLayout layout,
            NativeFontMap? nativeFontMap = null) {
            bool hasExplicitDefaultTableStyle = options?.PdfOptions?.HasExplicitDefaultTableStyle == true;
            PdfCore.PdfTableStyle? wordStyle = ResolveNativeWordTableStyle(table, hasExplicitDefaultTableStyle);
            bool usesConfiguredDefaultStyle = wordStyle == null && hasExplicitDefaultTableStyle;
            PdfCore.PdfTableStyle style = wordStyle ?? CreateNativeDefaultTableStyle(options);
            // The caller sets rows and cells of the whole table.
            if (usesConfiguredDefaultStyle && GetNativeTableRowGroup(table) is { } group)
                style = PdfCore.DeferredTableBlock.CreateRowsStyle(style, Enumerable.Range(group.FirstRow, group.Rows.Count).ToArray());
            style.ClipTextToCellBounds = true;
            if (!usesConfiguredDefaultStyle) {
                // Word tables do not infer a two-row first/last-fragment group from
                // the shared renderer's presentation defaults. Source paragraph and
                // row rules govern pagination unless a PDF table policy is configured.
                style.MinimumBodyRowsOnFirstPage = 0;
                style.MinimumBodyRowsOnLastPage = 0;
                style.FontSize ??= global::OfficeIMO.OfficeLength.Points(nativeDefaults.FontSize);
                double? tableParagraphLineHeight = ResolveNativeTableStyleParagraphLineHeight(
                    tableStyleDefaults,
                    style.FontSize?.ToPoints() ?? nativeDefaults.FontSize,
                    nativeDefaults.FontFamily,
                    nativeFontMap);
                style.LineHeight ??= tableParagraphLineHeight ?? nativeDefaults.ParagraphLineHeight;
            }

            style.ContinuedRowsKeepMinimumHeight = true;
            int repeatedHeaderRowCount = GetNativeTableRepeatedHeaderRowCount(table, rowCount);
            style.HeaderRowCount = GetNativeTableVisualHeaderRowCount(table, rowCount, repeatedHeaderRowCount);
            // Word does not repeat the header rows of a table in a table cell.
            if (table.IsNestedTable) repeatedHeaderRowCount = 0;
            style.RepeatHeaderRowCount = repeatedHeaderRowCount;
            if (!usesConfiguredDefaultStyle && repeatedHeaderRowCount > 0) {
                // A repeated source header starts with body content. Removing
                // presentation row groups must not leave a header by itself.
                // Word 2013 and later keep the header with the first legal fragment of the
                // following row, the shared renderer's default. Earlier layout and native DOC
                // keep it with the whole first row.
                if (!UsesModernNativeWordLayout(table.Document)) {
                    style.MinimumBodyRowsOnFirstPage = 1;
                    style.KeepsRepeatedHeaderWithWholeRowsOnly = true;
                }
            }
            if (repeatedHeaderRowCount > 0) {
                style.PageContinuationSpacingBefore = global::OfficeIMO.OfficeLength.Points(Math.Max(style.PageContinuationSpacingBefore.ToPoints(), NativeTablePageContinuationSpacingBefore));
            }

            if (options?.DefaultTableBorders == true && style.BorderColor == null) {
                style.BorderColor = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.9D, 0.9D, 0.9D);
                if (style.BorderWidth.ToPoints() <= 0D) {
                    style.BorderWidth = global::OfficeIMO.OfficeLength.Points(0.5D);
                }
            }

            ApplyNativeTableAccessibilityText(table, style);
            ApplyNativeTableBorders(table, style, tableStyleDefaults);
            ApplyNativeTableDefaultCellMargins(
                table,
                style,
                usesConfiguredDefaultStyle,
                tableStyleDefaults);
            ApplyNativeTableConditionalStyles(table, style, tableStyleDefaults, rowCount, layout);
            if (HasNativeConditionalCellBorders(table, tableStyleDefaults)) {
                MaterializeNativeTableBorderGrid(style, layout);
            }
            ApplyNativeTableConditionalBorders(table, layout, tableStyleDefaults, style);
            ApplyNativeTableConditionalPaddings(table, layout, tableStyleDefaults, style);
            ApplyNativeTableLayoutOptions(table, layout, style, contentWidth, tableStyleDefaults);
            style.CellPaddingFromBorderInterior = !usesConfiguredDefaultStyle && style.CellSpacing.ToPoints() <= 0D;
            style.UsesWord2013TableLayout = UsesModernNativeWordLayout(table.Document);
            if (style.CellPaddingFromBorderInterior && style.Position == null && style.ConsumesVerticalFlow) {
                style.BorderFrame = new PdfCore.PdfTableBorderFrame {
                    ReserveCellBorderOutsets = true, StaysOnPage = nativeDefaults.RunningContentContext != null
                };
                // Container continuation already reserves the border's actual
                // outward paint and repeats source headers without a synthetic gap.
                style.PageContinuationSpacingBefore = global::OfficeIMO.OfficeLength.Points(0D);
            }
            ApplyNativeTableRowOptions(table, style);
            style.RowKeepWithNext = GetNativeTableRowKeeps(table, layout, nativeDefaults, tableStyleDefaults);
            // The last row stays with what follows the table, so a table of kept rows, such as a heading in a one-row table, moves with it.
            if (style.Position == null && style.RowKeepWithNext?.All(kept => kept) == true) style.KeepWithNext = true;
            SuppressNativeTableRoleBoundariesCrossedByRowSpans(style, layout);
            ApplyNativeTableCellBackgrounds(table, layout, style);
            return style;
        }

        private static void ApplyNativeTableAccessibilityText(WordTable table, PdfCore.PdfTableStyle style) {
            string? alternativeText = FirstNonWhiteSpace(table.Description, table.Title);
            if (!string.IsNullOrWhiteSpace(alternativeText)) {
                style.AltText = alternativeText;
            }
        }

        private static double? ResolveNativeTableStyleParagraphLineHeight(
            NativeTableStyleDefaults tableStyleDefaults,
            double fontSize,
            string? documentFontFamily,
            NativeFontMap? nativeFontMap = null) {
            // An absent table declaration must still inherit document spacing;
            // resolving it as natural single spacing would mask that fallback.
            if (!tableStyleDefaults.LineSpacing.Value.HasValue && !tableStyleDefaults.LineSpacing.GridPitch.HasValue) {
                return tableStyleDefaults.ParagraphLineHeight;
            }
            return tableStyleDefaults.LineSpacing.Resolve(fontSize,
                ResolveNativeWordSingleLineHeight(nativeFontMap, tableStyleDefaults.RunStyle.FontFamily, documentFontFamily))
                ?? tableStyleDefaults.ParagraphLineHeight;
        }

        private static PdfCore.PdfTableStyle CreateNativeDefaultTableStyle(WordPdfExportOptions? options) {
            PdfCore.PdfTableStyle? configuredStyle = options?.PdfOptions?.HasExplicitDefaultTableStyle == true
                ? options.PdfOptions.DefaultTableStyle
                : null;
            if (configuredStyle != null) {
                PdfCore.PdfTableStyle configured = configuredStyle.Clone();
                configured.DropPaddingInNarrowColumns = true;
                configured.CentersCompleteLineBoxes = true;
                return configured;
            }

            return new PdfCore.PdfTableStyle {
                BorderColor = null,
                BorderWidth = global::OfficeIMO.OfficeLength.Points(0D),
                HeaderFill = null,
                FooterFill = null,
                HeaderBold = false,
                FooterBold = false,
                BandedRowFill = null,
                DropPaddingInNarrowColumns = true,
                CentersCompleteLineBoxes = true
            };
        }

        /// <summary>Projects source shading once per cell, preserving explicit no-fill over opted-in PDF presentation defaults.</summary>
        private static void ApplyNativeTableCellBackgrounds(WordTable table, TableLayout layout, PdfCore.PdfTableStyle style) {
            var fills = new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor>();
            for (int rowIndex = 0; rowIndex < layout.Rows.Count; rowIndex++) {
                bool header = rowIndex < style.HeaderRowCount;
                bool footer = !header && style.FooterRowCount > 0 && rowIndex >= layout.Rows.Count - style.FooterRowCount;
                global::OfficeIMO.OfficeColor? rowFill = header ? style.HeaderFill : footer ? style.FooterFill
                    : (rowIndex - style.HeaderRowCount) % 2 == 1 ? style.BandedRowFill : null;
                int column = GetNativeTableRowStartColumn(layout, rowIndex);
                foreach (WordTableCell cell in layout.Rows[rowIndex]) {
                    if (IsNativeHorizontalMergeContinuation(cell)) continue;
                    int span = GetNativeCellColumnSpan(cell);
                    if (!IsNativeVerticalMergeContinuation(cell)) {
                        OfficeXmlNode source = WordConverterNodes.ResolveTableCellShading(cell);
                        global::OfficeIMO.OfficeColor? fill;
                        if (source.Exists) {
                            fill = ParseNativeColor(WordConverterNodes.ResolveShadingFillColorHex(source, table.Document));
                        } else {
                            fill = rowFill;
                            if (!header && !footer && style.BodyColumnFills != null && column < style.BodyColumnFills.Count)
                                fill = style.BodyColumnFills[column] ?? fill;
                            if (style.CellFills?.TryGetValue((rowIndex, column), out global::OfficeIMO.OfficeColor configured) == true)
                                fill = configured;
                        }
                        if (fill.HasValue) fills[(rowIndex, column)] = fill.Value;
                    }
                    column += span;
                }
            }
            style.CellFills = fills.Count == 0 ? null : fills;
            // Generic row and column paint would remain visible beneath a source nil/clear cell.
            style.HeaderFill = style.FooterFill = style.BandedRowFill = null;
            style.BodyColumnFills = null;
        }

        private static void ApplyNativeTableConditionalStyles(WordTable table, PdfCore.PdfTableStyle style, NativeTableStyleDefaults tableStyleDefaults, int rowCount, TableLayout layout) {
            ApplyNativeFirstRowConditionalStyle(table, style, tableStyleDefaults);
            ApplyNativeLastRowConditionalStyle(table, style, tableStyleDefaults, rowCount, layout);
        }

        private static void ApplyNativeFirstRowConditionalStyle(WordTable table, PdfCore.PdfTableStyle style, NativeTableStyleDefaults tableStyleDefaults) {
            if (table.ConditionalFormattingFirstRow != true || style.HeaderRowCount <= 0) {
                return;
            }

            ApplyNativeHeaderConditionalStyle(style, tableStyleDefaults.FirstRowStyle);
        }

        private static void ApplyNativeLastRowConditionalStyle(WordTable table, PdfCore.PdfTableStyle style, NativeTableStyleDefaults tableStyleDefaults, int rowCount, TableLayout layout) {
            if (table.ConditionalFormattingLastRow != true || rowCount <= style.HeaderRowCount) {
                return;
            }

            if (!HasNativeCellSpanningRowBoundary(layout, rowCount - 1)) {
                style.FooterRowCount = 1;
            }
            ApplyNativeFooterConditionalStyle(style, tableStyleDefaults.LastRowStyle);
        }

        private static void SuppressNativeTableRoleBoundariesCrossedByRowSpans(PdfCore.PdfTableStyle style, TableLayout layout) {
            if (style.HeaderRowCount > 0 && HasNativeCellSpanningRowBoundary(layout, style.HeaderRowCount)) {
                // A repeated or semantic header cannot contain only part of a vertically merged Word cell.
                // Preserve fill formatting that otherwise depends on the header role before clearing it.
                ProjectNativeHeaderFillToCells(style, layout, style.HeaderRowCount);
                style.HeaderRowCount = 0;
                style.RepeatHeaderRowCount = 0;
            }
        }

        private static void ProjectNativeHeaderFillToCells(PdfCore.PdfTableStyle style, TableLayout layout, int headerRowCount) {
            if (!style.HeaderFill.HasValue || headerRowCount <= 0) {
                return;
            }

            var cellFills = style.CellFills == null
                ? new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor>()
                : style.CellFills.ToDictionary(static pair => pair.Key, static pair => pair.Value);
            int projectedRowCount = System.Math.Min(headerRowCount, layout.Rows.Count);
            for (int rowIndex = 0; rowIndex < projectedRowCount; rowIndex++) {
                IReadOnlyList<WordTableCell> row = layout.Rows[rowIndex];
                int logicalColumnIndex = GetNativeTableRowStartColumn(layout, rowIndex);
                foreach (WordTableCell cell in row) {
                    if (IsNativeHorizontalMergeContinuation(cell)) {
                        continue;
                    }

                    int columnSpan = GetNativeCellColumnSpan(cell);
                    if (!IsNativeVerticalMergeContinuation(cell)) {
                        (int Row, int Column) key = (rowIndex, logicalColumnIndex);
                        if (!cellFills.ContainsKey(key)) {
                            cellFills[key] = style.HeaderFill.Value;
                        }
                    }

                    logicalColumnIndex += columnSpan;
                }
            }

            style.CellFills = cellFills;
        }

        private static bool HasNativeCellSpanningRowBoundary(TableLayout layout, int boundaryRowIndex) {
            for (int rowIndex = 0; rowIndex < boundaryRowIndex && rowIndex < layout.Rows.Count; rowIndex++) {
                foreach (WordTableCell cell in layout.Rows[rowIndex]) {
                    if (IsNativeHorizontalMergeContinuation(cell) || IsNativeVerticalMergeContinuation(cell)) {
                        continue;
                    }

                    if (rowIndex + GetNativeCellRowSpan(cell) > boundaryRowIndex) {
                        return true;
                    }
                }
            }

            return false;
        }

        private static void ApplyNativeHeaderConditionalStyle(PdfCore.PdfTableStyle style, NativeTableConditionalStyleDefaults conditionalStyle) {
            if (conditionalStyle.TextColor.HasValue) {
                style.HeaderTextColor = conditionalStyle.TextColor.Value;
            }

            if (conditionalStyle.FontSize.HasValue) {
                style.HeaderFontSize = global::OfficeIMO.OfficeLength.Points(conditionalStyle.FontSize.Value);
            }

            if (conditionalStyle.Bold.HasValue) {
                // Conditional weight is already resolved into each run. A role-level
                // force would overwrite an explicit run Bold=false.
                style.HeaderBold = false;
            }
        }

        private static void ApplyNativeFooterConditionalStyle(PdfCore.PdfTableStyle style, NativeTableConditionalStyleDefaults conditionalStyle) {
            if (conditionalStyle.TextColor.HasValue) {
                style.FooterTextColor = conditionalStyle.TextColor.Value;
            }

            if (conditionalStyle.FontSize.HasValue) {
                style.FooterFontSize = global::OfficeIMO.OfficeLength.Points(conditionalStyle.FontSize.Value);
            }

            if (conditionalStyle.Bold.HasValue) {
                // Preserve direct run weight over the resolved conditional default.
                style.FooterBold = false;
            }
        }

        private static NativeTableStyleDefaults GetNativeTableCellStyleDefaults(WordTable table, NativeTableStyleDefaults tableStyleDefaults, int rowIndex, int logicalColumnIndex, int columnSpan, int columnCount, int headerRowCount, int footerStartRowIndex) {
            NativeTableStyleDefaults result = tableStyleDefaults;
            result = ApplyNativeTableConditionalStyleDefaults(result,
                GetNativeHorizontalBandStyle(table, tableStyleDefaults, rowIndex, headerRowCount, footerStartRowIndex));
            result = ApplyNativeTableConditionalStyleDefaults(result,
                GetNativeVerticalBandStyle(table, tableStyleDefaults, rowIndex, logicalColumnIndex, headerRowCount, footerStartRowIndex));
            if (table.ConditionalFormattingFirstColumn == true && logicalColumnIndex == 0) {
                result = ApplyNativeTableConditionalStyleDefaults(result, tableStyleDefaults.FirstColumnStyle);
            }

            if (table.ConditionalFormattingLastColumn == true && columnCount > 0 && logicalColumnIndex + columnSpan >= columnCount) {
                result = ApplyNativeTableConditionalStyleDefaults(result, tableStyleDefaults.LastColumnStyle);
            }

            if (table.ConditionalFormattingFirstRow == true && rowIndex == 0) {
                result = ApplyNativeTableConditionalStyleDefaults(result, tableStyleDefaults.FirstRowStyle);
            }
            if (table.ConditionalFormattingLastRow == true && rowIndex >= footerStartRowIndex) {
                result = ApplyNativeTableConditionalStyleDefaults(result, tableStyleDefaults.LastRowStyle);
            }

            return result;
        }

        private static NativeTableStyleDefaults ApplyNativeTableConditionalStyleDefaults(NativeTableStyleDefaults tableStyleDefaults, NativeTableConditionalStyleDefaults conditionalStyle) {
            if (!conditionalStyle.CellFill.HasValue &&
                conditionalStyle.ParagraphPagination == default &&
                !conditionalStyle.TextColorDeclared &&
                !conditionalStyle.FontSize.HasValue &&
                !conditionalStyle.ComplexScript.FontSize.HasValue &&
                !conditionalStyle.ComplexScript.Enabled.HasValue &&
                conditionalStyle.TextSpacing == default &&
                !conditionalStyle.SuppressAutoHyphens.HasValue &&
                string.IsNullOrWhiteSpace(conditionalStyle.FontFamily) &&
                conditionalStyle.FontFamilies == default &&
                !conditionalStyle.Bold.HasValue &&
                !conditionalStyle.Italic.HasValue &&
                !conditionalStyle.UnderlineStyle.HasValue &&
                !conditionalStyle.StrikeStyle.HasValue &&
                !conditionalStyle.AllCaps.HasValue &&
                !conditionalStyle.SmallCaps.HasValue &&
                conditionalStyle.Baseline == null &&
                conditionalStyle.Highlight == null &&
                !conditionalStyle.CellVerticalAlignment.HasValue &&
                !conditionalStyle.ParagraphLineHeight.HasValue &&
                !conditionalStyle.ParagraphLineSpacingPoints.HasValue &&
                conditionalStyle.ParagraphLineSpacingRule == null &&
                !conditionalStyle.LineSpacing.Value.HasValue && conditionalStyle.LineSpacing.Rule == null &&
                conditionalStyle.LineSpacing.FontAlignment == null &&
                conditionalStyle.ParagraphSpacing == default &&
                !conditionalStyle.ParagraphSpacingBefore.HasValue &&
                !conditionalStyle.ParagraphSpacingAfter.HasValue &&
                conditionalStyle.ParagraphAlignment == null &&
                !conditionalStyle.ParagraphLeftIndent.HasValue &&
                !conditionalStyle.ParagraphRightIndent.HasValue &&
                !conditionalStyle.ParagraphFirstLineIndent.HasValue) {
                return tableStyleDefaults;
            }

            NativeTableRunStyleDefaults runStyle = tableStyleDefaults.RunStyle;
            return tableStyleDefaults with {
                ParagraphSpacing = conditionalStyle.ParagraphSpacing.Inherit(tableStyleDefaults.ParagraphSpacing),
                CellFill = conditionalStyle.CellFill ?? tableStyleDefaults.CellFill,
                CellVerticalAlignment = conditionalStyle.CellVerticalAlignment ?? tableStyleDefaults.CellVerticalAlignment,
                ParagraphLineHeight = conditionalStyle.ParagraphLineHeight ?? tableStyleDefaults.ParagraphLineHeight,
                ParagraphLineSpacingPoints = conditionalStyle.ParagraphLineSpacingPoints ?? tableStyleDefaults.ParagraphLineSpacingPoints,
                ParagraphLineSpacingRule = conditionalStyle.ParagraphLineSpacingRule ?? tableStyleDefaults.ParagraphLineSpacingRule,
                LineSpacing = conditionalStyle.LineSpacing.Inherit(tableStyleDefaults.LineSpacing),
                ParagraphPagination = conditionalStyle.ParagraphPagination.Inherit(tableStyleDefaults.ParagraphPagination),
                ParagraphSpacingBefore = conditionalStyle.ParagraphSpacingBefore ?? tableStyleDefaults.ParagraphSpacingBefore,
                ParagraphSpacingAfter = conditionalStyle.ParagraphSpacingAfter ?? tableStyleDefaults.ParagraphSpacingAfter,
                ParagraphAlignment = conditionalStyle.ParagraphAlignment ?? tableStyleDefaults.ParagraphAlignment,
                ParagraphLeftIndent = conditionalStyle.ParagraphLeftIndent ?? tableStyleDefaults.ParagraphLeftIndent,
                ParagraphRightIndent = conditionalStyle.ParagraphRightIndent ?? tableStyleDefaults.ParagraphRightIndent,
                ParagraphFirstLineIndent = conditionalStyle.ParagraphFirstLineIndent ?? tableStyleDefaults.ParagraphFirstLineIndent,
                RunStyle = runStyle with {
                    FontSize = conditionalStyle.FontSize ?? runStyle.FontSize,
                    ComplexScript = runStyle.ComplexScript.Merge(conditionalStyle.ComplexScript),
                    TextSpacing = runStyle.TextSpacing.Merge(conditionalStyle.TextSpacing),
                    SuppressAutoHyphens = conditionalStyle.SuppressAutoHyphens ?? runStyle.SuppressAutoHyphens,
                    Kinsoku = conditionalStyle.ParagraphSpacing.Kinsoku ?? runStyle.Kinsoku,
                    FontFamily = conditionalStyle.FontFamilies.Inherit(runStyle.FontFamilies).Primary ?? conditionalStyle.FontFamily ?? runStyle.FontFamily,
                    FontFamilies = conditionalStyle.FontFamilies.Inherit(runStyle.FontFamilies),
                    Bold = conditionalStyle.Bold ?? runStyle.Bold,
                    Italic = conditionalStyle.Italic ?? runStyle.Italic,
                    UnderlineStyle = conditionalStyle.UnderlineStyle ?? runStyle.UnderlineStyle,
                    StrikeStyle = conditionalStyle.StrikeStyle ?? runStyle.StrikeStyle,
                    AllCaps = conditionalStyle.AllCaps ?? runStyle.AllCaps,
                    SmallCaps = conditionalStyle.SmallCaps ?? runStyle.SmallCaps,
                    Baseline = conditionalStyle.Baseline ?? runStyle.Baseline,
                    // A declared automatic color overrides the whole-table run color.
                    Color = conditionalStyle.TextColorDeclared ? conditionalStyle.TextColor : runStyle.Color,
                    ColorHex = conditionalStyle.TextColorDeclared && !conditionalStyle.TextColor.HasValue ? "auto" : runStyle.ColorHex,
                    Highlight = conditionalStyle.Highlight ?? runStyle.Highlight
                }
            };
        }

        private static global::OfficeIMO.OfficeTextVerticalAlignment? ResolveNativeTableCellVerticalAlignment(WordTableCell cell, NativeTableStyleDefaults cellStyleDefaults) {
            global::OfficeIMO.OfficeTextVerticalAlignment? directAlignment = MapNativeNullableCellVerticalAlign(cell.VerticalAlignment);
            if (directAlignment.HasValue) {
                return directAlignment.Value;
            }

            return cellStyleDefaults.CellVerticalAlignment;
        }

        private static void ApplyNativeTableBorders(WordTable table, PdfCore.PdfTableStyle style, NativeTableStyleDefaults tableStyleDefaults) {
            OfficeXmlNode directBorders = ResolveNativeTableBorderColors(table.PropertiesNode().WChild("tblBorders"), table.Document);
            if (!directBorders.HasChildren()) directBorders = default;
            OfficeXmlNode tableBorders = directBorders.IsNone
                ? tableStyleDefaults.Borders
                : MergeNativeTableBorders(tableStyleDefaults.Borders, directBorders);
            (global::OfficeIMO.OfficeColor Color, double Width)? border = directBorders.IsNone
                ? tableStyleDefaults.TableBorder
                : GetNativeUniformTableBorder(tableBorders);
            // A row's table property exceptions can replace the table borders for that row only.
            bool rowBorderExceptions = GetNativeVisibleTableRows(table).Any(row => row.Node().WChild("tblPrEx").WChild("tblBorders").HasChildren());
            // Rows without exceptions keep the configured fallback grid of a table that declares no borders. Borders
            // declared as none or nil stay off.
            (global::OfficeIMO.OfficeColor Color, double Width)? fallback = null;
            if (rowBorderExceptions && border == null && !tableBorders.HasChildren() && style.BorderColor is { } fallbackColor &&
                style.BorderWidth.ToPoints() > 0D) {
                fallback = (fallbackColor, style.BorderWidth.ToPoints());
                tableBorders = CreateNativeFallbackTableBorders(fallbackColor, fallback.Value.Width);
            }
            // A table with one line for all its borders closes and opens with that line anyway.
            if ((border == null || rowBorderExceptions) && fallback == null && tableBorders.HasChildren())
                style.BreakBorders = CreateNativeTableBreakBorders(table, tableBorders, rowBorderExceptions);
            // One grid for the whole table would also draw around the columns that a row leaves out.
            bool perCell = rowBorderExceptions || border != null && HasNativeRowWithoutAllColumns(TableLayoutCache.GetLayout(table));
            if (border != null && !perCell) {
                style.BorderColor = border.Value.Color;
                style.BorderWidth = global::OfficeIMO.OfficeLength.Points(border.Value.Width);
                return;
            }

            Dictionary<(int Row, int Column), PdfCore.PdfCellBorder>? cellBorders = CreateNativeTableBorderCellMap(table, tableBorders, rowBorderExceptions, perCell);
            if (cellBorders == null) {
                if (directBorders.Exists || rowBorderExceptions) {
                    style.BorderColor = null;
                    style.BorderWidth = global::OfficeIMO.OfficeLength.Points(0D);
                    style.CellBorders = null;
                }
                return;
            }

            // Word border sizes are whole eighths of a point; the fallback grid keeps its configured width.
            if (fallback is { } grid) RestoreNativeFallbackBorderWidth(table, cellBorders, grid.Color, grid.Width);
            style.BorderColor = null;
            style.BorderWidth = global::OfficeIMO.OfficeLength.Points(0D);
            style.CellBorders = cellBorders;
        }

        /// <summary>
        /// Rows with their own border exception keep the widths they declare; the other rows take the fallback grid,
        /// which goes back to its configured width.
        /// </summary>
        private static void RestoreNativeFallbackBorderWidth(WordTable table,
            Dictionary<(int Row, int Column), PdfCore.PdfCellBorder> cellBorders, global::OfficeIMO.OfficeColor color, double width) {
            IReadOnlyList<IReadOnlyList<WordTableCell>> rows = TableLayoutCache.GetLayout(table).Rows;
            double rounded = GetNativeFallbackBorderSize(width) / 8D;
            void Restore(PdfCore.PdfCellBorderSide? side) {
                if (side != null && side.Color == color && Math.Abs(side.Width.ToPoints() - rounded) < 0.0001D)
                    side.Width = global::OfficeIMO.OfficeLength.Points(width);
            }
            foreach (KeyValuePair<(int Row, int Column), PdfCore.PdfCellBorder> entry in cellBorders) {
                if (entry.Key.Row < 0 || entry.Key.Row >= rows.Count || rows[entry.Key.Row].Count == 0 ||
                    rows[entry.Key.Row][0].Node().Ancestor(WordXml.W, "tr").WChild("tblPrEx").WChild("tblBorders").HasChildren()) continue;
                PdfCore.PdfCellBorder cell = entry.Value;
                if (cell.Color == color && Math.Abs(cell.Width.ToPoints() - rounded) < 0.0001D)
                    cell.Width = global::OfficeIMO.OfficeLength.Points(width);
                Restore(cell.TopBorder);
                Restore(cell.RightBorder);
                Restore(cell.BottomBorder);
                Restore(cell.LeftBorder);
            }
        }

        private static int GetNativeFallbackBorderSize(double width) => Math.Max(1, (int)Math.Round(width * 8D));

        /// <summary>
        /// The direct table border sides over the inherited ones, as a detached <c>w:tblBorders</c> of copies that only
        /// the renderer reads.
        /// </summary>
        private static OfficeXmlNode MergeNativeTableBorders(OfficeXmlNode inherited, OfficeXmlNode direct) {
            OfficeXmlNode merged = OfficeXmlNode.None.CreateElement(WordXml.W, "tblBorders");
            foreach (string side in new[] { "top", "left", "bottom", "right", "insideH", "insideV" }) {
                // Logical start and end sides stand for left and right, as in conditional borders.
                string logical = side == "left" ? "start" : side == "right" ? "end" : side;
                OfficeXmlNode source = FirstNativeBorderSide(direct, side, logical);
                if (source.IsNone) source = FirstNativeBorderSide(inherited, side, logical);
                if (source.IsNone) continue;
                if (source.LocalName == side) {
                    merged.Append(source.Clone());
                    continue;
                }
                OfficeXmlNode physical = OfficeXmlNode.None.CreateElement(WordXml.W, side);
                foreach (string attribute in new[] { "val", "sz", "space", "color", "themeColor", "themeTint", "themeShade", "shadow", "frame" })
                    if (source.WAttr(attribute) is { } value) physical.SetAttribute(WordXml.W, attribute, value);
                merged.Append(physical);
            }
            return merged;
        }

        /// <summary>The configured fallback grid as table borders, so row exceptions replace it only for their row.</summary>
        private static OfficeXmlNode CreateNativeFallbackTableBorders(global::OfficeIMO.OfficeColor color, double width) {
            OfficeXmlNode borders = OfficeXmlNode.None.CreateElement(WordXml.W, "tblBorders");
            string size = GetNativeFallbackBorderSize(width).ToString(System.Globalization.CultureInfo.InvariantCulture);
            string hex = color.ToRgbHex();
            foreach (string side in new[] { "top", "left", "bottom", "right", "insideH", "insideV" }) {
                OfficeXmlNode border = OfficeXmlNode.None.CreateElement(WordXml.W, side);
                border.SetAttribute(WordXml.W, "val", "single");
                border.SetAttribute(WordXml.W, "sz", size);
                border.SetAttribute(WordXml.W, "color", hex);
                borders.Append(border);
            }
            return borders;
        }

        private static (global::OfficeIMO.OfficeColor Color, double Width)? GetNativeUniformTableBorder(OfficeXmlNode borders) {
            if (borders.IsNone) {
                return null;
            }

            OfficeXmlNode[] allBorders = {
                borders.WChild("top"),
                borders.WChild("bottom"),
                borders.WChild("left"),
                borders.WChild("right"),
                borders.WChild("insideH"),
                borders.WChild("insideV")
            };

            if (allBorders.Any(border => border.IsNone || !HasNativeBorder(border.WVal()))) {
                return null;
            }

            string? style = allBorders[0].WVal();
            if (allBorders.Any(border => border.WVal() != style)) {
                return null;
            }
            // The uniform grid stores only color and width. Patterned and paired
            // strokes need the existing per-cell border representation.
            if (ToNativeBorderDashStyle(style) != OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid ||
                GetNativeCompoundBorderStrokes(style, size: null) != null) {
                return null;
            }

            uint size = allBorders[0].WUInt32("sz") ?? 4U;
            if (allBorders.Any(border => (border.WUInt32("sz") ?? 4U) != size)) {
                return null;
            }

            string? color = NormalizeNativeBorderColor(allBorders[0].WAttr("color"));
            if (allBorders.Any(border => !string.Equals(color, NormalizeNativeBorderColor(border.WAttr("color")), StringComparison.OrdinalIgnoreCase))) {
                return null;
            }

            return (ParseNativeColor(color) ?? global::OfficeIMO.OfficeColor.Black, size / 8D);
        }

        private static Dictionary<(int Row, int Column), PdfCore.PdfCellBorder>? CreateNativeTableBorderCellMap(WordTable table, OfficeXmlNode borders,
            bool rowBorderExceptions, bool perCell) {
            if (!perCell && (!HasNativeTableBorder(borders) || GetNativeUniformTableBorder(borders) != null)) {
                return null;
            }

            TableLayout layout = TableLayoutCache.GetLayout(table);
            int rowCount = layout.Rows.Count;
            int columnCount = GetNativeTableColumnCount(layout);
            if (rowCount == 0 || columnCount == 0) {
                return null;
            }

            var cellBorders = new Dictionary<(int Row, int Column), PdfCore.PdfCellBorder>();
            for (int rowIndex = 0; rowIndex < rowCount; rowIndex++) {
                IReadOnlyList<WordTableCell> row = layout.Rows[rowIndex];
                int logicalColumn = GetNativeTableRowStartColumn(layout, rowIndex);
                int firstColumn = logicalColumn, endColumn = GetNativeTableRowEndColumn(layout, rowIndex);
                OfficeXmlNode rowBorders = borders;
                if (rowBorderExceptions && row.Count > 0) {
                    OfficeXmlNode exceptions = GetNativeTableRowBorderExceptions(row[0]);
                    if (exceptions.HasChildren())
                        rowBorders = MergeNativeTableBorders(borders, ResolveNativeTableBorderColors(exceptions, table.Document));
                }
                for (int cellIndex = 0; cellIndex < row.Count; cellIndex++) {
                    WordTableCell cell = row[cellIndex];
                    if (IsNativeHorizontalMergeContinuation(cell)) {
                        continue;
                    }

                    int columnSpan = GetNativeCellColumnSpan(cell);
                    if (IsNativeVerticalMergeContinuation(cell)) {
                        logicalColumn += columnSpan;
                        continue;
                    }

                    PdfCore.PdfCellBorder? cellBorder = CreateNativeTableBorderCell(
                        rowBorders,
                        rowIndex,
                        rowCount,
                        logicalColumn == firstColumn,
                        logicalColumn + columnSpan >= endColumn,
                        GetNativeCellRowSpan(cell));
                    if (cellBorder != null) {
                        cellBorders[(rowIndex, logicalColumn)] = cellBorder;
                    }

                    logicalColumn += columnSpan;
                }
            }

            return cellBorders.Count == 0 ? null : cellBorders;
        }

        private static bool HasNativeRowWithoutAllColumns(TableLayout layout) {
            int columns = GetNativeTableColumnCount(layout);
            for (int row = 0; row < layout.Rows.Count; row++)
                if (GetNativeTableRowStartColumn(layout, row) > 0 || GetNativeTableRowEndColumn(layout, row) < columns) return true;
            return false;
        }

        private static void AddNativeTableGridBeforePlaceholders(List<PdfCore.PdfTableCell> cells, int count) {
            for (int i = 0; i < count; i++) {
                cells.Add(new PdfCore.PdfTableCell(Array.Empty<PdfCore.PdfTextRun>(), paragraphs: null) {
                    SuppressEmptyLine = true,
                    IsGridFiller = true
                });
            }
        }

        private static void AddNativeTableGridAfterPlaceholders(List<PdfCore.PdfTableCell> cells, int count) =>
            AddNativeTableGridBeforePlaceholders(cells, count);

        private static PdfCore.PdfCellBorder? CreateNativeTableBorderCell(OfficeXmlNode borders, int rowIndex, int rowCount, bool first, bool last, int rowSpan) {
            OfficeXmlNode top = borders.WChild(rowIndex == 0 ? "top" : "insideH");
            OfficeXmlNode bottom = borders.WChild(rowIndex + rowSpan >= rowCount ? "bottom" : "insideH");
            OfficeXmlNode left = borders.WChild(first ? "left" : "insideV");
            OfficeXmlNode right = borders.WChild(last ? "right" : "insideV");
            bool hasTop = HasNativeBorder(top.WVal());
            bool hasRight = HasNativeBorder(right.WVal());
            bool hasBottom = HasNativeBorder(bottom.WVal());
            bool hasLeft = HasNativeBorder(left.WVal());
            if (!hasTop && !hasRight && !hasBottom && !hasLeft) {
                return null;
            }

            return new PdfCore.PdfCellBorder {
                Color = null,
                Width = global::OfficeIMO.OfficeLength.Points(0D),
                TopBorder = CreateNativeCellBorderSide(top),
                RightBorder = CreateNativeCellBorderSide(right),
                BottomBorder = CreateNativeCellBorderSide(bottom),
                LeftBorder = CreateNativeCellBorderSide(left),
                Top = hasTop,
                Right = hasRight,
                Bottom = hasBottom,
                Left = hasLeft
            };
        }

        private static bool HasNativeTableBorder(OfficeXmlNode borders) =>
            borders.Exists &&
            (HasNativeBorder(borders.WChild("top").WVal()) ||
                HasNativeBorder(borders.WChild("right").WVal()) ||
                HasNativeBorder(borders.WChild("bottom").WVal()) ||
                HasNativeBorder(borders.WChild("left").WVal()) ||
                HasNativeBorder(borders.WChild("insideH").WVal()) ||
                HasNativeBorder(borders.WChild("insideV").WVal()));

        private static PdfCore.PdfTableStyle? ResolveNativeWordTableStyle(WordTable table, bool preferConfiguredDefaultStyle) {
            string? wordStyle = GetNativeTableStyleId(table);
            if (string.IsNullOrWhiteSpace(wordStyle)) {
                return null;
            }

            if (preferConfiguredDefaultStyle && IsNativeFallbackTableStyleId(wordStyle)) {
                return null;
            }

            if (IsNativeNormalTableStyleId(wordStyle)) {
                return null;
            }

            // Style IDs identify authored XML, not a presentation preset. The
            // resolved style chain supplies its actual borders, fills and text.
            return CreateNativeDefaultTableStyle(null);
        }

        private static int GetNativeTableVisualHeaderRowCount(WordTable table, int rowCount, int repeatedHeaderRowCount) {
            if (rowCount == 0) {
                return 0;
            }

            int headerRowCount = repeatedHeaderRowCount;
            if (table.ConditionalFormattingFirstRow == true || headerRowCount > 0) {
                headerRowCount = System.Math.Max(headerRowCount, 1);
            }

            return System.Math.Min(headerRowCount, rowCount);
        }

        private static int GetNativeTableRepeatedHeaderRowCount(WordTable table, int rowCount) {
            if (rowCount == 0) return 0;
            int repeatedHeaderRowCount = 0;
            foreach (WordTableRow row in GetNativeVisibleTableRows(table)) {
                if (!row.RepeatHeaderRow) {
                    break;
                }

                repeatedHeaderRowCount++;
                if (repeatedHeaderRowCount == rowCount) {
                    break;
                }
            }

            return repeatedHeaderRowCount;
        }

    }
}
