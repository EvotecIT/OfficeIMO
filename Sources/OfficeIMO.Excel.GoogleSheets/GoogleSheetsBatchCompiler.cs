using OfficeIMO.GoogleWorkspace;
using System.Globalization;

namespace OfficeIMO.Excel.GoogleSheets {
    internal static partial class GoogleSheetsBatchCompiler {
        private const string DefaultTableFooterColorArgb = "FFE8EAED";
        private const int DefaultGoogleSheetsRowCount = 1000;
        private const int DefaultGoogleSheetsColumnCount = 26;
        private const long MaximumGoogleSheetsCells = 10_000_000L;

        internal static GoogleSheetsBatch Build(ExcelDocument document, GoogleSheetsSaveOptions options) {
            var plan = GoogleSheetsPlanBuilder.Build(document, options);
            var report = plan.Report;
            var workbookSnapshot = document.Inspect(new ExcelReaderOptions {
                UseCachedFormulaResult = true,
                TreatDatesUsingNumberFormat = true,
                NumericAsDecimal = false,
            });
            var title = ResolveTitle(document, workbookSnapshot, options);
            var batch = new GoogleSheetsBatch(title, plan, report);
            batch.ChartDataSheetName = BuildUniqueChartDataSheetName(workbookSnapshot.Worksheets.Select(worksheet => worksheet.Name));

            batch.Add(new GoogleSheetsUpdateSpreadsheetPropertiesRequest {
                Locale = options.Spreadsheet.Locale,
                TimeZone = options.Spreadsheet.TimeZone,
                RecalculationInterval = options.Spreadsheet.RecalculationInterval,
            });
            if (options.Identity.WriteDeveloperMetadata) {
                batch.Add(new GoogleSheetsDeleteDeveloperMetadataRequest { Key = options.Identity.SourceKey });
                batch.Add(new GoogleSheetsCreateDeveloperMetadataRequest { Key = options.Identity.SourceKey, Value = options.Identity.SourceValue });
                batch.Add(new GoogleSheetsDeleteDeveloperMetadataRequest { Key = options.Identity.SchemaKey });
                batch.Add(new GoogleSheetsCreateDeveloperMetadataRequest { Key = options.Identity.SchemaKey, Value = options.Identity.SchemaValue });
            }

            bool styleNoticeAdded = false;
            bool builtInNameNoticeAdded = false;
            bool tableStyleNoticeAdded = false;
            bool multipleFilterNoticeAdded = false;
            bool protectionNoticeAdded = false;
            bool protectionPermissionsNoticeAdded = false;
            bool tableTotalsNoticeAdded = false;
            bool customFilterNoticeAdded = false;
            bool cellValidationNoticeAdded = false;

            foreach (var worksheet in workbookSnapshot.Worksheets) {
                ExcelSheet? sourceSheet = document.Sheets.FirstOrDefault(sheet => string.Equals(sheet.Name, worksheet.Name, StringComparison.OrdinalIgnoreCase));
                IReadOnlyList<NativePivotCompilation> nativePivots = sourceSheet == null
                    ? Array.Empty<NativePivotCompilation>()
                    : CompilePivotTables(sourceSheet, workbookSnapshot, report, options.FallbackFor(options.UnsupportedFeatures.PivotTables));
                ResolveGridSize(worksheet, sourceSheet, workbookSnapshot.NamedRanges, nativePivots, options, out int rowCount, out int columnCount);
                batch.Add(new GoogleSheetsAddSheetRequest {
                    SheetName = worksheet.Name,
                    SheetIndex = worksheet.Index,
                    Hidden = worksheet.Hidden,
                    RightToLeft = worksheet.RightToLeft,
                    TabColorArgb = worksheet.TabColorArgb,
                    RowCount = rowCount,
                    ColumnCount = columnCount,
                    FrozenRowCount = worksheet.FrozenRowCount,
                    FrozenColumnCount = worksheet.FrozenColumnCount,
                    HideGridlines = !worksheet.ShowGridlines,
                });

                if (worksheet.Protection != null) {
                    if (!protectionNoticeAdded) {
                        report.Add(
                            OfficeDiagnosticSeverity.Information,
                            "SheetProtection",
                            "Worksheet protection is compiled into Google Sheets protected-sheet requests.");
                        protectionNoticeAdded = true;
                    }

                    if (!protectionPermissionsNoticeAdded && HasUnmappedProtectionPermissions(worksheet.Protection)) {
                        report.Add(
                            OfficeDiagnosticSeverity.Information,
                            "SheetProtectionPermissions",
                            "Excel worksheet-protection permission flags are preserved in the OfficeIMO inspection snapshot, but Google Sheets currently applies whole-sheet protection without exact per-operation permission parity.");
                        protectionPermissionsNoticeAdded = true;
                    }

                    batch.Add(new GoogleSheetsAddProtectedRangeRequest {
                        SheetName = worksheet.Name,
                        Description = BuildProtectionDescription(worksheet.Name, worksheet.Protection),
                        WarningOnly = options.Protection.WarningOnly,
                        DomainUsersCanEdit = options.Protection.DomainUsersCanEdit,
                        EditorEmailAddresses = options.Protection.EditorEmailAddresses.ToArray(),
                        UnprotectedA1Ranges = options.Protection.UnprotectedRangesBySheet.TryGetValue(worksheet.Name, out var unprotectedRanges)
                            ? unprotectedRanges.ToArray()
                            : Array.Empty<string>(),
                    });
                }

                foreach (var column in worksheet.Columns.Where(column => column.StartIndex <= columnCount)) {
                    batch.Add(new GoogleSheetsUpdateDimensionPropertiesRequest {
                        SheetName = worksheet.Name,
                        DimensionKind = GoogleSheetsDimensionKind.Columns,
                        StartIndex = column.StartIndex - 1,
                        EndIndexExclusive = Math.Min(column.EndIndex, columnCount),
                        PixelSize = (column.Width?.CharacterCount) is double width ? ConvertExcelColumnWidthToPixels(width) : null,
                        Hidden = column.Hidden,
                        OutlineLevel = column.OutlineLevel,
                    });
                }

                foreach (var row in worksheet.Rows) {
                    batch.Add(new GoogleSheetsUpdateDimensionPropertiesRequest {
                        SheetName = worksheet.Name,
                        DimensionKind = GoogleSheetsDimensionKind.Rows,
                        StartIndex = row.Index - 1,
                        EndIndexExclusive = row.Index,
                        PixelSize = (row.Height?.ToPoints()) is double height ? ConvertPointsToPixels(height) : null,
                        Hidden = row.Hidden,
                        OutlineLevel = row.OutlineLevel,
                    });
                }

                AppendDimensionGroups(batch, worksheet, columnCount);

                foreach (var table in worksheet.Tables) {
                    if (!tableStyleNoticeAdded && !string.IsNullOrWhiteSpace(table.StyleName)) {
                        report.Add(
                            OfficeDiagnosticSeverity.Information,
                            "TableStyles",
                            "Excel table structure is now compiled into native Google Sheets tables, but Excel table style names are currently preserved as diagnostics rather than translated into matching Google visual themes.");
                        tableStyleNoticeAdded = true;
                    }

                    if (!tableTotalsNoticeAdded && table.TotalsRowShown) {
                        report.Add(
                            OfficeDiagnosticSeverity.Information,
                            "TableTotals",
                            "Excel table totals rows now compile into native Google table footers while preserving worksheet totals-row cells and formulas. Per-column totals-row function metadata is still preserved primarily as diagnostics for now.");
                        tableTotalsNoticeAdded = true;
                    }

                    batch.Add(new GoogleSheetsAddTableRequest {
                        SheetName = worksheet.Name,
                        TableName = string.IsNullOrWhiteSpace(table.Name) ? $"Table_{worksheet.Name}_{table.StartRow}_{table.StartColumn}" : table.Name,
                        A1Range = table.Range,
                        StartRowIndex = table.StartRow - 1,
                        EndRowIndexExclusive = table.EndRow,
                        StartColumnIndex = table.StartColumn - 1,
                        EndColumnIndexExclusive = table.EndColumn,
                        HasHeaderRow = table.HasHeaderRow,
                        TotalsRowShown = table.TotalsRowShown,
                        StyleName = table.StyleName,
                        HeaderColorArgb = ResolveTableHeaderColorArgb(worksheet, table),
                        FirstBandColorArgb = ResolveTableFirstBandColorArgb(worksheet, table),
                        SecondBandColorArgb = ResolveTableSecondBandColorArgb(worksheet, table),
                        FooterColorArgb = ResolveTableFooterColorArgb(worksheet, table),
                        Columns = BuildTableColumns(workbookSnapshot, worksheet, table),
                    });
                }

                var filterRequests = BuildFilterRequests(worksheet, report, ref multipleFilterNoticeAdded, ref customFilterNoticeAdded);
                foreach (var filterRequest in filterRequests) {
                    batch.Add(filterRequest);
                }

                var updateCells = new GoogleSheetsUpdateCellsRequest {
                    SheetName = worksheet.Name
                };

                var displayedComments = new Dictionary<(int Row, int Column), ExcelCommentInfo>();
                foreach (ExcelCommentInfo comment in sourceSheet?.GetDisplayedComments() ?? Array.Empty<ExcelCommentInfo>())
                    displayedComments[(comment.Row, comment.Column)] = comment;

                foreach (var cell in worksheet.Cells) {
                    if (nativePivots.Any(pivot => TryRangeContainsCell(pivot.OutputRange, cell.Row, cell.Column))) {
                        continue;
                    }

                    if (!styleNoticeAdded && cell.Style != null) {
                        report.Add(
                            OfficeDiagnosticSeverity.Information,
                            "Styles",
                            "The current Google Sheets compiler now emits basic cell styling, hyperlinks, and row/column dimensions alongside workbook structure, values, formulas, frozen panes, merges, and named ranges.");
                        styleNoticeAdded = true;
                    }

                    var cellValue = BuildCellValue(cell, options.Formulas);
                    displayedComments.TryGetValue((cell.Row, cell.Column), out ExcelCommentInfo? displayedComment);
                    updateCells.AddCell(new GoogleSheetsCellData {
                        RowIndex = cell.Row - 1,
                        ColumnIndex = cell.Column - 1,
                        Value = cellValue,
                        NumberFormatHint = GetNumberFormatHint(cell.Value, cell.Style),
                        Style = BuildCellStyle(cell.Style),
                        DataValidationRule = BuildCellValidationRule(workbookSnapshot, worksheet, cell.Row, cell.Column, report, ref cellValidationNoticeAdded),
                        Hyperlink = BuildHyperlink(cell.Hyperlink),
                        Comment = BuildComment(displayedComment ?? cell.Comment),
                        TextFormatRuns = BuildTextFormatRuns(document, cell.RichTextRuns),
                    });
                }

                if (updateCells.Cells.Count > 0) {
                    batch.Add(updateCells);
                }

                AppendValidationRanges(workbookSnapshot, worksheet, batch, report, ref cellValidationNoticeAdded);

                foreach (var mergedRange in worksheet.MergedRanges) {
                    batch.Add(new GoogleSheetsMergeCellsRequest {
                        SheetName = worksheet.Name,
                        A1Range = mergedRange.A1Range,
                        StartRowIndex = mergedRange.StartRow - 1,
                        EndRowIndexExclusive = mergedRange.EndRow,
                        StartColumnIndex = mergedRange.StartColumn - 1,
                        EndColumnIndexExclusive = mergedRange.EndColumn,
                    });
                }

                if (sourceSheet != null) {
                    AppendConditionalFormatting(batch, sourceSheet, report);
                    AppendCharts(batch, sourceSheet, worksheet, report, options.FallbackFor(options.UnsupportedFeatures.Charts));
                    foreach (NativePivotCompilation pivot in nativePivots) {
                        batch.Add(pivot.Request);
                    }
                }
            }

            var reservedNamedRangeNames = new HashSet<string>(
                workbookSnapshot.NamedRanges
                    .Where(namedRange => !namedRange.IsBuiltIn && string.IsNullOrWhiteSpace(namedRange.SheetName))
                    .Select(namedRange => namedRange.Name),
                StringComparer.OrdinalIgnoreCase);
            foreach (var namedRange in workbookSnapshot.NamedRanges) {
                if (namedRange.IsBuiltIn) {
                    if (!builtInNameNoticeAdded) {
                        report.Add(
                            OfficeDiagnosticSeverity.Information,
                            "BuiltInNames",
                            "Built-in Excel names such as print areas are detected, but they are kept as diagnostics rather than emitted as Google named ranges in the first compiler slice.");
                        builtInNameNoticeAdded = true;
                    }
                    continue;
                }

                string targetName = string.IsNullOrWhiteSpace(namedRange.SheetName)
                    ? namedRange.Name
                    : BuildSheetScopedNamedRangeName(namedRange, reservedNamedRangeNames, report);
                batch.Add(new GoogleSheetsAddNamedRangeRequest {
                    Name = targetName,
                    SourceName = namedRange.Name,
                    SheetName = namedRange.SheetName,
                    A1Range = namedRange.Reference,
                });
            }

            EnsureSpreadsheetGridWithinLimits(batch);
            return batch;
        }

        private static void EnsureSpreadsheetGridWithinLimits(GoogleSheetsBatch batch) {
            long totalCells = 0L;
            foreach (GoogleSheetsAddSheetRequest sheet in batch.Requests.OfType<GoogleSheetsAddSheetRequest>()) {
                totalCells = checked(totalCells + ((long)sheet.RowCount * sheet.ColumnCount));
                if (totalCells > MaximumGoogleSheetsCells) {
                    throw new NotSupportedException(
                        $"The compiled spreadsheet requires {totalCells.ToString(CultureInfo.InvariantCulture)} grid cells across all sheets, which exceeds Google Sheets limits.");
                }
            }
        }

        private static void ResolveGridSize(
            ExcelWorksheetInfo worksheet,
            ExcelSheet? sourceSheet,
            IReadOnlyList<ExcelNamedRangeInfo> namedRanges,
            IReadOnlyList<NativePivotCompilation> nativePivots,
            GoogleSheetsSaveOptions options,
            out int rowCount,
            out int columnCount) {
            rowCount = 1;
            columnCount = 1;
            string usedRange = worksheet.UsedRangeA1.Replace("$", string.Empty);
            if (ExcelA1.TryParseRange(usedRange, out _, out _, out int lastRow, out int lastColumn)) {
                rowCount = Math.Max(rowCount, lastRow);
                columnCount = Math.Max(columnCount, lastColumn);
            }

            // A comment on an empty cell can lie outside the used range.
            foreach (var cell in worksheet.Cells) {
                rowCount = Math.Max(rowCount, cell.Row);
                columnCount = Math.Max(columnCount, cell.Column);
            }

            foreach (ExcelDataValidation validation in worksheet.Validations) {
                foreach (string a1Range in validation.Ranges) {
                    ExpandGridToInclude(a1Range, ref rowCount, ref columnCount);
                }
            }

            foreach (ExcelMergedRangeInfo mergedRange in worksheet.MergedRanges) {
                ExpandGridToInclude(mergedRange.A1Range, ref rowCount, ref columnCount);
            }

            foreach (ExcelTableInfo table in worksheet.Tables) {
                ExpandGridToInclude(table.Range, ref rowCount, ref columnCount);
            }

            foreach (NativePivotCompilation pivot in nativePivots) {
                ExpandGridToInclude(pivot.OutputRange, ref rowCount, ref columnCount);
            }

            if (worksheet.AutoFilter != null) {
                ExpandGridToInclude(worksheet.AutoFilter.Range, ref rowCount, ref columnCount);
                foreach (ExcelAutoFilterColumnInfo column in worksheet.AutoFilter.Columns) {
                    if (column.Values.Count > 0 || column.Conditions.Count > 0) {
                        columnCount = Math.Max(columnCount, worksheet.AutoFilter.StartColumn + (int)column.ColumnOffset);
                    }
                }
            }

            if (sourceSheet != null) {
                foreach (ExcelConditionalFormat rule in sourceSheet.GetConditionalFormattingRules().Where(static rule => TryMapConditionalRule(rule, out _, out _))) {
                    foreach (string area in SplitAreas(rule.Range)) ExpandGridToInclude(area, ref rowCount, ref columnCount);
                }

                foreach (ExcelChart chart in sourceSheet.ClassicCharts) {
                    if (chart.TryGetSnapshot(out ExcelChartInfo snapshot)) {
                        rowCount = Math.Max(rowCount, snapshot.RowIndex);
                        columnCount = Math.Max(columnCount, snapshot.ColumnIndex);
                    }
                }
            }

            foreach (ExcelRowInfo row in worksheet.Rows) {
                rowCount = Math.Max(rowCount, row.Index);
            }

            columnCount = Math.Max(columnCount, GetLastFormattedColumn(worksheet.Columns));

            if (worksheet.Protection != null
                && options.Protection.UnprotectedRangesBySheet.TryGetValue(worksheet.Name, out var unprotectedRanges)) {
                foreach (string a1Range in unprotectedRanges) {
                    ExpandGridToInclude(a1Range, ref rowCount, ref columnCount);
                }
            }

            foreach (ExcelNamedRangeInfo namedRange in namedRanges.Where(range => !range.IsBuiltIn)) {
                string? targetSheetName = namedRange.SheetName;
                string rangeText = namedRange.Reference.TrimStart('=').Replace("$", string.Empty);
                if (TrySplitSheetQualifiedRange(rangeText, out string? explicitSheetName, out string unqualifiedRange)) {
                    targetSheetName = explicitSheetName;
                    rangeText = unqualifiedRange;
                }

                if (string.Equals(targetSheetName, worksheet.Name, StringComparison.OrdinalIgnoreCase)) {
                    ExpandGridToInclude(rangeText, ref rowCount, ref columnCount);
                }
            }

            rowCount = Math.Max(rowCount, worksheet.FrozenRowCount);
            columnCount = Math.Max(columnCount, Math.Max(worksheet.FrozenColumnCount, DefaultGoogleSheetsColumnCount));
            // The spare rows of a new sheet are left out when only they would exceed the limit.
            if ((long)Math.Max(rowCount, DefaultGoogleSheetsRowCount) * columnCount <= MaximumGoogleSheetsCells) {
                rowCount = Math.Max(rowCount, DefaultGoogleSheetsRowCount);
            }
            if (columnCount > 18_278 || checked((long)rowCount * columnCount) > MaximumGoogleSheetsCells) {
                throw new NotSupportedException(
                    $"Worksheet '{worksheet.Name}' requires a {rowCount} by {columnCount} grid, which exceeds Google Sheets limits.");
            }
        }

        /// <summary>
        /// The last column with formatting of its own. Formatting that continues to Excel's last column covers the whole
        /// sheet instead of describing used columns, so that block does not count.
        /// </summary>
        private static int GetLastFormattedColumn(IReadOnlyList<ExcelColumnInfo> columns) {
            int openFrom = ExcelA1.MaxColumns + 1;
            foreach (ExcelColumnInfo column in columns.OrderByDescending(column => column.EndIndex)) {
                if (column.EndIndex < openFrom - 1) return column.EndIndex;
                openFrom = Math.Min(openFrom, column.StartIndex);
            }
            return 0;
        }

        // A range that ends at Excel's last row or column is open-ended there and is sent without that bound.
        private static void ExpandGridToInclude(string a1Range, ref int rowCount, ref int columnCount) {
            string normalizedRange = a1Range.Replace("$", string.Empty);
            if (!ExcelA1.TryParseRange(normalizedRange, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                (firstRow, firstColumn) = ExcelA1.ParseCellRef(normalizedRange);
                if (firstRow <= 0 || firstColumn <= 0) {
                    return;
                }
                lastRow = firstRow;
                lastColumn = firstColumn;
            }

            rowCount = Math.Max(rowCount, lastRow == ExcelA1.MaxRows ? firstRow : lastRow);
            columnCount = Math.Max(columnCount, lastColumn == ExcelA1.MaxColumns ? firstColumn : lastColumn);
        }

        private static string ResolveTitle(ExcelDocument document, ExcelWorkbookInfo workbookSnapshot, GoogleSheetsSaveOptions options) {
            if (!string.IsNullOrWhiteSpace(options.Title)) {
                return options.Title!;
            }

            if (!string.IsNullOrWhiteSpace(workbookSnapshot.Title)) {
                return workbookSnapshot.Title!;
            }

            if (!string.IsNullOrWhiteSpace(workbookSnapshot.FilePath)) {
                return Path.GetFileNameWithoutExtension(workbookSnapshot.FilePath);
            }

            if (!string.IsNullOrWhiteSpace(document.FilePath)) {
                return Path.GetFileNameWithoutExtension(document.FilePath);
            }

            return "Workbook";
        }

        private static bool HasUnmappedProtectionPermissions(ExcelWorksheetProtectionInfo protection) {
            return protection.AllowSelectLockedCells
                || protection.AllowSelectUnlockedCells
                || protection.AllowFormatCells
                || protection.AllowFormatColumns
                || protection.AllowFormatRows
                || protection.AllowInsertColumns
                || protection.AllowInsertRows
                || protection.AllowInsertHyperlinks
                || protection.AllowDeleteColumns
                || protection.AllowDeleteRows
                || protection.AllowSort
                || protection.AllowAutoFilter
                || protection.AllowPivotTables;
        }

        private static string BuildProtectionDescription(string sheetName, ExcelWorksheetProtectionInfo protection) {
            var allowedOperations = new List<string>();

            if (protection.AllowSelectLockedCells) allowedOperations.Add("select locked cells");
            if (protection.AllowSelectUnlockedCells) allowedOperations.Add("select unlocked cells");
            if (protection.AllowFormatCells) allowedOperations.Add("format cells");
            if (protection.AllowFormatColumns) allowedOperations.Add("format columns");
            if (protection.AllowFormatRows) allowedOperations.Add("format rows");
            if (protection.AllowInsertColumns) allowedOperations.Add("insert columns");
            if (protection.AllowInsertRows) allowedOperations.Add("insert rows");
            if (protection.AllowInsertHyperlinks) allowedOperations.Add("insert hyperlinks");
            if (protection.AllowDeleteColumns) allowedOperations.Add("delete columns");
            if (protection.AllowDeleteRows) allowedOperations.Add("delete rows");
            if (protection.AllowSort) allowedOperations.Add("sort");
            if (protection.AllowAutoFilter) allowedOperations.Add("use autofilter");
            if (protection.AllowPivotTables) allowedOperations.Add("use pivot tables");

            if (allowedOperations.Count == 0) {
                return $"OfficeIMO worksheet protection for '{sheetName}'.";
            }

            return $"OfficeIMO worksheet protection for '{sheetName}' allows: {string.Join(", ", allowedOperations)}.";
        }
    }
}
