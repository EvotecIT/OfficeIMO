using OfficeIMO.Excel.Utilities;
using OfficeIMO.Drawing;
using System.Globalization;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        private static void ReportAccountingUnderlineApproximations(
            IReadOnlyList<WorksheetPdfExportPlan> plans,
            ExcelPdfExportOptions options) {
            foreach (WorksheetPdfExportPlan plan in plans) {
                ExcelCellStyleInfo?[,]? styles = plan.ExportData.Styles;
                if (styles == null) continue;
                int count = 0;
                for (int row = 0; row < styles.GetLength(0); row++) {
                    for (int column = 0; column < styles.GetLength(1); column++) {
                        if (styles[row, column]?.UnderlineStyle is OfficeTextDecorationStyle.SingleAccounting
                            or OfficeTextDecorationStyle.DoubleAccounting) count++;
                    }
                }
                if (count == 0) continue;
                AddWarning(
                    options,
                    plan.SheetName,
                    "accounting-underline-approximation",
                    count.ToString(CultureInfo.InvariantCulture)
                    + " accounting underline cell(s) use a glyph-width line in PDF output instead of Excel's cell-width accounting line.");
            }
        }

        private static IReadOnlyDictionary<string, IReadOnlyList<WorksheetImageExportData>> CreateWorksheetImageMap(WorksheetPdfExportPlan plan) {
            if (!plan.HasTable || plan.Images.Count == 0 || plan.ExportData.CellReferences == null) {
                return new Dictionary<string, IReadOnlyList<WorksheetImageExportData>>(StringComparer.Ordinal);
            }

            var attachableCellReferences = new HashSet<string>(StringComparer.Ordinal);
            int rows = Math.Min(plan.ExportedRows, plan.ExportData.CellReferences.GetLength(0));
            int columns = plan.ExportData.CellReferences.GetLength(1);
            for (int row = 0; row < rows; row++) {
                for (int column = 0; column < columns; column++) {
                    if (plan.ExportData.MergedCells?.IsContinuation(row, column) == true) {
                        continue;
                    }

                    string? cellReference = plan.ExportData.CellReferences[row, column];
                    if (!string.IsNullOrWhiteSpace(cellReference)) {
                        attachableCellReferences.Add(NormalizeCellReference(cellReference!));
                    }
                }
            }

            var imagesByCellReference = new Dictionary<string, List<WorksheetImageExportData>>(StringComparer.Ordinal);
            foreach (WorksheetImageExportData image in plan.Images) {
                string cellReference = NormalizeCellReference(image.CellReference);
                if (!attachableCellReferences.Contains(cellReference)) {
                    continue;
                }

                if (!imagesByCellReference.TryGetValue(cellReference, out List<WorksheetImageExportData>? images)) {
                    images = new List<WorksheetImageExportData>();
                    imagesByCellReference[cellReference] = images;
                }

                images.Add(image);
            }

            var result = new Dictionary<string, IReadOnlyList<WorksheetImageExportData>>(StringComparer.Ordinal);
            foreach (KeyValuePair<string, List<WorksheetImageExportData>> item in imagesByCellReference) {
                result[item.Key] = item.Value;
            }

            return result;
        }

        private static ISet<string>? CreateExportedCellReferenceSet(string?[,]? cellReferences, int exportedRows) {
            if (cellReferences == null) {
                return null;
            }

            var exported = new HashSet<string>(StringComparer.Ordinal);
            int rows = Math.Min(exportedRows, cellReferences.GetLength(0));
            int columns = cellReferences.GetLength(1);
            for (int row = 0; row < rows; row++) {
                for (int column = 0; column < columns; column++) {
                    string? reference = cellReferences[row, column];
                    if (!string.IsNullOrWhiteSpace(reference)) {
                        exported.Add(NormalizeCellReference(reference!));
                    }
                }
            }

            return exported;
        }

        private static string NormalizeCellReference(string cellReference) {
            return cellReference.Replace("$", string.Empty).ToUpperInvariant();
        }

        private static IReadOnlyList<TableChunk> CreateTableChunks(WorksheetPdfExportPlan plan, ExcelPdfExportOptions options, int exportedColumns, long maximumProjectedCells, bool honorRowBreaks = true, bool honorColumnBreaks = true) {
            IReadOnlyList<TableAxisChunk> rowChunks = CreateTableAxisChunks(
                plan.ExportedRows,
                options.Uses(ExcelPdfWorksheetFeatures.PageBreaks) && honorRowBreaks ? GetManualRowBreakOffsets(plan) : new List<int>());
            IReadOnlyList<TableAxisChunk> columnChunks = CreateTableAxisChunks(
                exportedColumns,
                options.Uses(ExcelPdfWorksheetFeatures.PageBreaks) && honorColumnBreaks ? GetManualColumnBreakOffsets(plan) : new List<int>());
            {
                long projectedRows = 0;
                IReadOnlyList<int> titleRows = plan.ExportData.RepeatingRowIndexes;
                int titleRowCount = 0;
                foreach (TableAxisChunk rowChunk in rowChunks) {
                    while (titleRowCount < titleRows.Count && titleRows[titleRowCount] < rowChunk.Start) titleRowCount++;
                    projectedRows += rowChunk.Count + titleRowCount;
                    if (projectedRows > maximumProjectedCells)
                        throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxMaterializedWorksheetCells", maximumProjectedCells, message: "Worksheet page projection exceeds the supported cell budget.");
                }
                long projectedColumns = 0;
                IReadOnlyList<int> titleColumns = plan.ExportData.PrintTitleColumnIndexes;
                int titleColumnCount = 0;
                foreach (TableAxisChunk columnChunk in columnChunks) {
                    while (titleColumnCount < titleColumns.Count && titleColumns[titleColumnCount] < columnChunk.Start) titleColumnCount++;
                    projectedColumns += columnChunk.Count + titleColumnCount;
                    if (projectedColumns > maximumProjectedCells)
                        throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxMaterializedWorksheetCells", maximumProjectedCells, message: "Worksheet page projection exceeds the supported cell budget.");
                }
                if (projectedColumns > 0 && projectedRows > maximumProjectedCells / projectedColumns)
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxMaterializedWorksheetCells", null, message: "Worksheet page projection exceeds the supported cell budget.");
            }
            var chunks = new List<TableChunk>(rowChunks.Count * columnChunks.Count);
            if (plan.PageSetup?.PageOrder == ExcelPageOrder.OverThenDown) {
                foreach (TableAxisChunk rowChunk in rowChunks) {
                    AddChunksForRow(plan, rowChunk, columnChunks, chunks);
                }
            } else {
                foreach (TableAxisChunk columnChunk in columnChunks) {
                    foreach (TableAxisChunk rowChunk in rowChunks) {
                        IReadOnlyList<int> rowIndexes = CreateChunkRowIndexes(plan, rowChunk);
                        int chunkHeaderRows = GetChunkHeaderRowCount(plan, rowIndexes);
                        chunks.Add(new TableChunk(rowIndexes, chunkHeaderRows, columnChunk.Start, columnChunk.Count, CreateChunkColumnIndexes(plan, columnChunk.Start, columnChunk.Count)));
                    }
                }
            }

            return chunks;
        }

        private static void AddChunksForRow(WorksheetPdfExportPlan plan, TableAxisChunk rowChunk, IReadOnlyList<TableAxisChunk> columnChunks, List<TableChunk> chunks) {
            IReadOnlyList<int> rowIndexes = CreateChunkRowIndexes(plan, rowChunk);
            int chunkHeaderRows = GetChunkHeaderRowCount(plan, rowIndexes);
            foreach (TableAxisChunk columnChunk in columnChunks) {
                chunks.Add(new TableChunk(rowIndexes, chunkHeaderRows, columnChunk.Start, columnChunk.Count, CreateChunkColumnIndexes(plan, columnChunk.Start, columnChunk.Count)));
            }
        }

        private static IReadOnlyList<TableAxisChunk> CreateTableAxisChunks(int itemCount, IReadOnlyList<int> breakOffsets) {
            if (itemCount <= 0 || breakOffsets.Count == 0) {
                return new[] { new TableAxisChunk(0, itemCount) };
            }

            var chunks = new List<TableAxisChunk>();
            int start = 0;
            foreach (int breakOffset in breakOffsets) {
                if (breakOffset <= start || breakOffset >= itemCount) {
                    continue;
                }

                chunks.Add(new TableAxisChunk(start, breakOffset - start));
                start = breakOffset;
            }

            if (start < itemCount) {
                chunks.Add(new TableAxisChunk(start, itemCount - start));
            }

            return chunks.Count == 0 ? new[] { new TableAxisChunk(0, itemCount) } : chunks;
        }

        private static List<int> GetManualRowBreakOffsets(WorksheetPdfExportPlan plan) {
            var offsets = new SortedSet<int>();
            string?[,]? references = plan.ExportData.CellReferences;
            if (references == null) {
                return offsets.ToList();
            }

            int rows = Math.Min(plan.ExportedRows, references.GetLength(0));
            foreach (int breakRow in plan.ManualRowBreaks) {
                if (breakRow < plan.ExportData.FirstBodyRowNumber) {
                    continue;
                }

                for (int row = 0; row < rows; row++) {
                    int originalRow = GetOriginalRowNumber(references, row);
                    if (originalRow > breakRow) {
                        offsets.Add(row);

                        break;
                    }
                }
            }

            return offsets.ToList();
        }

        private static List<int> GetManualColumnBreakOffsets(WorksheetPdfExportPlan plan) {
            var offsets = new SortedSet<int>();
            string?[,]? references = plan.ExportData.CellReferences;
            if (references == null) {
                return offsets.ToList();
            }

            int rows = Math.Min(plan.ExportedRows, references.GetLength(0));
            int columns = references.GetLength(1);
            foreach (int breakColumn in plan.ManualColumnBreaks) {
                for (int column = 0; column < columns; column++) {
                    int originalColumn = GetOriginalColumnNumber(references, column, rows);
                    if (originalColumn > breakColumn) {
                        offsets.Add(column);

                        break;
                    }
                }
            }

            return offsets.ToList();
        }

        private static int GetOriginalRowNumber(string?[,] references, int row) {
            int columns = references.GetLength(1);
            for (int column = 0; column < columns; column++) {
                string? reference = references[row, column];
                if (string.IsNullOrWhiteSpace(reference)) {
                    continue;
                }

                (int Row, int Col) cell = ExcelA1.ParseCellRef(reference!.Replace("$", string.Empty));
                if (cell.Row > 0) {
                    return cell.Row;
                }
            }

            return 0;
        }

        private static int GetOriginalColumnNumber(string?[,] references, int column, int rows) {
            for (int row = 0; row < rows; row++) {
                string? reference = references[row, column];
                if (string.IsNullOrWhiteSpace(reference)) {
                    continue;
                }

                (int Row, int Col) cell = ExcelA1.ParseCellRef(reference!.Replace("$", string.Empty));
                if (cell.Col > 0) {
                    return cell.Col;
                }
            }

            return 0;
        }

        /// <summary>
        /// The cells of one print area that hold only text and formatting, which columns of labels, dates and states
        /// repeat many times. Such a cell never changes, so its repeats can be the same object.
        /// </summary>
        private sealed class RepeatedPdfCells {
            private const int MaxCells = 4096;
            private const int MaxTextLength = 64;
            private readonly Dictionary<(string Text, ExcelCellStyleInfo? Style, ExcelTableCellVisual? Visual, string? FormatColor, double Scale), PdfCore.PdfTableCell> _cells = new();

            public bool TryGet(string text, ExcelCellStyleInfo? style, ExcelTableCellVisual? visual, string? formatColor, double scale, out PdfCore.PdfTableCell? cell) {
                cell = null;
                return text.Length <= MaxTextLength && _cells.TryGetValue((text, style, visual, formatColor, scale), out cell);
            }

            public void Add(string text, ExcelCellStyleInfo? style, ExcelTableCellVisual? visual, string? formatColor, double scale, PdfCore.PdfTableCell cell) {
                if (text.Length <= MaxTextLength && _cells.Count < MaxCells) _cells[(text, style, visual, formatColor, scale)] = cell;
            }
        }

        private static IEnumerable<PdfCore.PdfTableCell[]> CreatePdfRows(object?[,] values, ExcelCellStyleInfo?[,]? styles, ExcelHyperlinkInfo?[,]? hyperlinks, string?[,]? cellReferences, IReadOnlyList<ExcelTableVisual> structuredTables, MergeLayoutData? mergedCells, IReadOnlyDictionary<string, IReadOnlyList<WorksheetImageExportData>>? imagesByCellReference, IReadOnlyList<int> rowIndexes, int startColumn, int columnCount, string emptyCellText, IReadOnlyDictionary<string, string> sheetDestinations, IReadOnlyDictionary<string, string> cellDestinations, string sheetName, PdfCore.PdfStandardFont defaultFontFamily, double fontScale = 1D, bool preserveWorksheetNoWrap = false, ExcelDateSystem dateSystem = ExcelDateSystem.NineteenHundred, IReadOnlyDictionary<(int Row, int Column), string>? textOverrides = null, string?[,]? formattedTexts = null, System.Globalization.CultureInfo? culture = null, IReadOnlyDictionary<string, IReadOnlyList<ExcelRichTextRun>>? richText = null, RepeatedPdfCells? repeatedCells = null) {
            int endColumn = Math.Min(values.GetLength(1), startColumn + columnCount);
            for (int localRow = 0; localRow < rowIndexes.Count; localRow++) {
                int row = rowIndexes[localRow];
                if (row < 0 || row >= values.GetLength(0)) {
                    continue;
                }

                var cells = new List<PdfCore.PdfTableCell>(columnCount);
                for (int column = startColumn; column < endColumn; column++) {
                    if (mergedCells?.IsContinuation(row, column) == true) {
                        continue;
                    }

                    ExcelCellStyleInfo? style = GetCellStyle(styles, row, column);
                    ExcelTableCellVisual? tableVisual = GetStructuredTableCellVisual(structuredTables, cellReferences, row, column);
                    ExcelHyperlinkInfo? hyperlink = GetHyperlink(hyperlinks, row, column);
                    string text;
                    if (textOverrides != null && textOverrides.TryGetValue((row, column), out string? overrideText)) {
                        text = overrideText;
                        // Overflowing text, and its link, are painted over the neighbours instead.
                        if (text.Length == 0) hyperlink = null;
                    } else {
                        text = formattedTexts?[row, column] ?? FormatCellValue(values[row, column], style, emptyCellText, dateSystem, culture);
                    }
                    MergeSpan? span = mergedCells?.GetSpan(row, column);
                    string? cellDestinationName = TryGetCellDestinationName(cellReferences, row, column, sheetName, cellDestinations, out string? destinationName)
                        ? destinationName
                        : null;
                    IReadOnlyList<WorksheetImageExportData>? cellImages = GetCellImages(imagesByCellReference, cellReferences, row, column, span?.ImageAnchorReference);
                    string? formatColor = GetNumericFormatColor(values[row, column], style);
                    IReadOnlyList<ExcelCellTextPart>? parts = GetCellTextParts(richText, span?.ImageAnchorReference ?? cellReferences?[row, column], text, style);
                    // A cell that is only text and formatting is the same object wherever it repeats.
                    bool plainCell = repeatedCells != null && hyperlink == null && span == null && cellDestinationName == null && cellImages == null && parts == null;
                    if (plainCell && repeatedCells!.TryGet(text, style, tableVisual, formatColor, fontScale, out PdfCore.PdfTableCell? repeated)) {
                        cells.Add(repeated!);
                        continue;
                    }
                    PdfCore.PdfTableCell cell = CreatePdfCell(text, style, tableVisual, hyperlink, span, sheetDestinations, cellDestinations, sheetName, cellDestinationName, cellImages, defaultFontFamily, fontScale, preserveWorksheetNoWrap, formatColor, parts);
                    if (plainCell) repeatedCells!.Add(text, style, tableVisual, formatColor, fontScale, cell);
                    cells.Add(cell);
                }

                yield return cells.ToArray();
            }
        }

        private static IReadOnlyList<WorksheetImageExportData>? GetCellImages(IReadOnlyDictionary<string, IReadOnlyList<WorksheetImageExportData>>? imagesByCellReference, string?[,]? cellReferences, int row, int column, string? imageAnchorReference = null) {
            if (imagesByCellReference == null || imagesByCellReference.Count == 0 || cellReferences == null || row >= cellReferences.GetLength(0) || column >= cellReferences.GetLength(1)) {
                return null;
            }

            string? cellReference = imageAnchorReference ?? cellReferences[row, column];
            if (string.IsNullOrWhiteSpace(cellReference)) {
                return null;
            }

            return imagesByCellReference.TryGetValue(NormalizeCellReference(cellReference!), out IReadOnlyList<WorksheetImageExportData>? images)
                ? images
                : null;
        }

        private static PdfCore.PdfTableCell CreatePdfCell(string text, ExcelCellStyleInfo? style, ExcelTableCellVisual? tableVisual, ExcelHyperlinkInfo? hyperlink, MergeSpan? span, IReadOnlyDictionary<string, string> sheetDestinations, IReadOnlyDictionary<string, string> cellDestinations, string sheetName, string? cellDestinationName, IReadOnlyList<WorksheetImageExportData>? cellImages, PdfCore.PdfStandardFont defaultFontFamily, double fontScale, bool preserveWorksheetNoWrap, string? formatColor, IReadOnlyList<ExcelCellTextPart>? parts = null) {
            int rowSpan = span?.RowSpan ?? 1;
            int columnSpan = span?.ColumnSpan ?? 1;
            string? linkUri = hyperlink?.IsExternal == true ? hyperlink.Target : null;
            string? linkDestinationName = TryGetInternalHyperlinkDestinationName(hyperlink, sheetName, sheetDestinations, cellDestinations, out string? destinationName)
                ? destinationName
                : null;
            string? linkContents = linkUri == null && linkDestinationName == null || string.IsNullOrWhiteSpace(text) ? null : text;
            IReadOnlyList<PdfCore.PdfTableCellImage>? pdfImages = ToPdfTableCellImages(cellImages);
            IReadOnlyList<PdfCore.PdfTextRun> runs = parts == null
                ? new[] { CreatePdfRun(text, style, tableVisual, defaultFontFamily, fontScale, formatColor) }
                : parts.Select(part => CreatePdfRun(part.Text, part.Style, tableVisual, defaultFontFamily, fontScale, formatColor)).ToArray();

            bool wraps = style?.WrapText == true;
            return new PdfCore.PdfTableCell(
                runs,
                paragraphs: null,
                columnSpan: columnSpan,
                linkUri: linkUri,
                linkContents: linkContents,
                rowSpan: rowSpan,
                images: pdfImages,
                linkDestinationName: linkDestinationName,
                namedDestinationName: cellDestinationName,
                noWrap: preserveWorksheetNoWrap && !wraps,
                viewport: span?.Viewport,
                shrinkTextToFit: style?.ShrinkToFit == true && !wraps);
        }

        private static string? GetNumericFormatColor(object? value, ExcelCellStyleInfo? style) =>
            style != null && value != null && TryGetDouble(value, out double number)
                ? ExcelNumberFormatDisplay.GetNumericFormatColor(number, style.NumberFormatId, style.NumberFormatCode)
                : null;

        private static PdfCore.PdfTextRun CreatePdfRun(string text, ExcelCellStyleInfo? style, ExcelTableCellVisual? tableVisual, PdfCore.PdfStandardFont defaultFontFamily, double fontScale, string? formatColor) {
            global::OfficeIMO.OfficeColor? textColor = ToPdfColor(formatColor)
                ?? (style?.OverridesTableFontColor == true ? null : ToPdfColor(tableVisual?.Text))
                ?? ToPdfColor(style?.FontColorHex);
            bool bold = style?.Bold == true || tableVisual?.Bold == true && style?.IsExplicitlyNotBold != true;
            PdfCore.PdfStandardFont? font = MapFont(style?.FontFamily, defaultFontFamily);
            double? fontSize = style?.FontSize is global::OfficeIMO.OfficeLength authoredFontSize && authoredFontSize > global::OfficeIMO.OfficeLength.Zero
                ? authoredFontSize.ToPoints() * fontScale
                : null;
            string? fontFamily = string.IsNullOrWhiteSpace(style?.FontFamily) ? null : style!.FontFamily;
            if (!textColor.HasValue && !bold && !(style != null && (style.Italic || style.Underline || style.Strikethrough || style.Baseline.HasValue || fontSize.HasValue || font.HasValue || fontFamily != null))) {
                return PdfCore.PdfTextRun.Create(text);
            }

            return new PdfCore.PdfTextRun(
                text,
                bold: bold,
                underline: style?.Underline == true,
                color: textColor,
                italic: style?.Italic == true,
                strikethrough: style?.Strikethrough == true,
                fontSize: fontSize is double points ? global::OfficeIMO.OfficeLength.Points(points) : null,
                standardFont: font,
                baseline: MapExcelPdfBaseline(style?.Baseline),
                fontFamily: fontFamily,
                underlineStyle: MapExcelPdfUnderline(style?.UnderlineStyle),
                strikethroughStyle: style?.Strikethrough == true ? OfficeTextDecorationStyle.Single : OfficeTextDecorationStyle.None);
        }

        private static OfficeTextDecorationStyle MapExcelPdfUnderline(OfficeTextDecorationStyle? style) => style switch {
            OfficeTextDecorationStyle.Double or OfficeTextDecorationStyle.DoubleAccounting => OfficeTextDecorationStyle.Double,
            OfficeTextDecorationStyle.Single or OfficeTextDecorationStyle.SingleAccounting => OfficeTextDecorationStyle.Single,
            _ => OfficeTextDecorationStyle.None
        };

        private static global::OfficeIMO.OfficeTextBaseline MapExcelPdfBaseline(OfficeTextBaseline? alignment) => alignment switch {
            OfficeTextBaseline.Superscript => global::OfficeIMO.OfficeTextBaseline.Superscript,
            OfficeTextBaseline.Subscript => global::OfficeIMO.OfficeTextBaseline.Subscript,
            _ => global::OfficeIMO.OfficeTextBaseline.Normal
        };

        private static PdfCore.PdfStandardFont? MapFont(string? fontName, PdfCore.PdfStandardFont defaultFontFamily) {
            if (!PdfCore.PdfStandardFontMapper.TryMapFontFamily(fontName, out PdfCore.PdfStandardFont font)) {
                return null;
            }

            return PdfCore.PdfStandardFontMapper.GetFontFamily(font) == defaultFontFamily
                ? null
                : font;
        }

        private static IReadOnlyList<PdfCore.PdfTableCellImage>? ToPdfTableCellImages(IReadOnlyList<WorksheetImageExportData>? images) {
            if (images == null || images.Count == 0) {
                return null;
            }

            var pdfImages = new List<PdfCore.PdfTableCellImage>(images.Count);
            foreach (WorksheetImageExportData image in images) {
                pdfImages.Add(new PdfCore.PdfTableCellImage(image.Bytes, global::OfficeIMO.OfficeLength.Points(image.WidthPoints), global::OfficeIMO.OfficeLength.Points(image.HeightPoints), CreateConverterImageStyle(image),
                    image.LinkUri, image.LinkUri != null ? image.AlternativeText : null));
            }

            return pdfImages;
        }

        private static bool TryGetCellDestinationName(string?[,]? cellReferences, int row, int column, string sheetName, IReadOnlyDictionary<string, string> cellDestinations, out string? destinationName) {
            destinationName = null;
            if (cellReferences == null || row >= cellReferences.GetLength(0) || column >= cellReferences.GetLength(1)) {
                return false;
            }

            string? cellReference = cellReferences[row, column];
            return !string.IsNullOrWhiteSpace(cellReference) &&
                cellDestinations.TryGetValue(CreateCellDestinationKey(sheetName, cellReference!), out destinationName);
        }

        private static bool TryGetInternalHyperlinkDestinationName(ExcelHyperlinkInfo? hyperlink, string currentSheetName, IReadOnlyDictionary<string, string> sheetDestinations, IReadOnlyDictionary<string, string> cellDestinations, out string? destinationName) {
            destinationName = null;
            if (hyperlink == null || hyperlink.IsExternal || !TryParseInternalTarget(hyperlink.Target, currentSheetName, out string? sheetName, out string? cellReference)) {
                return false;
            }

            if (!string.IsNullOrEmpty(cellReference)) {
                return cellDestinations.TryGetValue(CreateCellDestinationKey(sheetName!, cellReference!), out destinationName);
            }

            return sheetDestinations.TryGetValue(sheetName!, out destinationName);
        }

        private static bool TryParseInternalSheetName(string? value, string currentSheetName, out string? sheetName) {
            if (TryParseInternalTarget(value, currentSheetName, out sheetName, out _)) {
                return true;
            }

            sheetName = null;
            return false;
        }

        private static bool TryParseInternalTarget(string? value, string currentSheetName, out string? sheetName, out string? cellReference) {
            sheetName = null;
            cellReference = null;
            if (string.IsNullOrWhiteSpace(value)) {
                return false;
            }

            string trimmedValue = value!.Trim();
            int bangIndex = trimmedValue.LastIndexOf('!');
            if (bangIndex < 0) {
                string sameSheetReferenceToken = trimmedValue.Replace("$", string.Empty);
                if (!TryGetTopLeftCellReference(sameSheetReferenceToken, out string? sameSheetReference)) {
                    return false;
                }

                sheetName = currentSheetName;
                cellReference = sameSheetReference;
                return true;
            }

            if (bangIndex == 0 || bangIndex >= trimmedValue.Length - 1) {
                return false;
            }

            string sheetToken = trimmedValue.Substring(0, bangIndex).Trim();
            string referenceToken = trimmedValue.Substring(bangIndex + 1).Trim().Replace("$", string.Empty);
            if (sheetToken.Length == 0 || sheetToken.IndexOf('[') >= 0 || sheetToken.IndexOf(']') >= 0) {
                return false;
            }

            if (!TryGetTopLeftCellReference(referenceToken, out string? normalizedReference)) {
                return false;
            }

            string unquoted = UnquoteInternalSheetName(sheetToken);
            if (unquoted.Length == 0) {
                return false;
            }

            sheetName = unquoted;
            cellReference = normalizedReference;
            return true;
        }

        private static bool TryGetTopLeftCellReference(string referenceToken, out string? cellReference) {
            cellReference = null;
            if (string.IsNullOrWhiteSpace(referenceToken)) {
                return false;
            }

            string token = referenceToken.Trim();
            if (ExcelA1.TryParseRange(token, out int firstRow, out int firstColumn, out _, out _)) {
                cellReference = ExcelA1.CellReference(firstRow, firstColumn);
                return true;
            }

            (int Row, int Col) cell = ExcelA1.ParseCellRef(token);
            if (cell.Row <= 0 || cell.Col <= 0) {
                return false;
            }

            cellReference = ExcelA1.CellReference(cell.Row, cell.Col);
            return true;
        }

        private static string UnquoteInternalSheetName(string sheetToken) {
            string trimmedToken = sheetToken.Trim();
            if (trimmedToken.Length >= 2 && trimmedToken[0] == '\'' && trimmedToken[trimmedToken.Length - 1] == '\'') {
                return trimmedToken.Substring(1, trimmedToken.Length - 2).Replace("''", "'");
            }

            return trimmedToken;
        }

    }
}
