using OfficeIMO.GoogleWorkspace;
using OfficeIMO.GoogleWorkspace.Drive;
using System.Globalization;
using System.Text;

namespace OfficeIMO.Excel.GoogleSheets {
    /// <summary>
    /// Imports Google spreadsheets through either loss-minimizing Drive conversion or the native Sheets model.
    /// </summary>
    public sealed class GoogleSheetsImporter : IGoogleSheetsImporter {
        private const string NativeFields =
            "spreadsheetId,spreadsheetUrl,properties(title,locale,timeZone)," +
            "namedRanges(name,range)," +
            "sheets(properties(sheetId,title,index,hidden,rightToLeft,tabColor,gridProperties)," +
            "data(startRow,startColumn,rowData(values(userEnteredValue,effectiveValue,formattedValue,userEnteredFormat,textFormatRuns,note,dataValidation,pivotTable)),rowMetadata(hiddenByUser,pixelSize),columnMetadata(hiddenByUser,pixelSize))," +
            "merges,conditionalFormats,charts,tables,filterViews,basicFilter,rowGroups,columnGroups)";

        /// <summary>Loads a Google spreadsheet and returns a caller-owned Excel document with source metadata.</summary>
        /// <remarks>Drive-exported XLSX is the default mode; native mode projects selected Sheets objects and records fidelity notices.</remarks>
        public async Task<GoogleSheetsImportResult> ImportAsync(
            string spreadsheetId,
            GoogleWorkspaceSession session,
            GoogleSheetsImportOptions? options = null,
            CancellationToken cancellationToken = default) {
            ArgumentException.ThrowIfNullOrWhiteSpace(spreadsheetId);
            ArgumentNullException.ThrowIfNull(session);

            GoogleSheetsImportOptions effectiveOptions = options ?? new GoogleSheetsImportOptions();
            ValidateOptions(effectiveOptions);
            return effectiveOptions.Mode == GoogleWorkspaceImportMode.DriveExport
                ? await ImportViaDriveAsync(spreadsheetId, session, effectiveOptions, cancellationToken).ConfigureAwait(false)
                : await ImportNativeAsync(spreadsheetId, session, effectiveOptions, cancellationToken).ConfigureAwait(false);
        }

        private static async Task<GoogleSheetsImportResult> ImportViaDriveAsync(
            string spreadsheetId,
            GoogleWorkspaceSession session,
            GoogleSheetsImportOptions options,
            CancellationToken cancellationToken) {
            var report = new TranslationReport();
            using var drive = new GoogleDriveClient(session);
            GoogleDriveFile source = await drive.GetFileAsync(spreadsheetId, report: report, cancellationToken: cancellationToken).ConfigureAwait(false);
            EnsureSpreadsheet(source, spreadsheetId);
            EnsureDownloadable(source, spreadsheetId);

            byte[] xlsx = await drive.ExportAsync(
                spreadsheetId,
                GoogleDriveMimeTypes.MicrosoftExcel,
                options.Progress,
                report,
                options.MaxInputBytes,
                cancellationToken: cancellationToken).ConfigureAwait(false);

            var stream = new MemoryStream(xlsx, writable: true);
            ExcelDocument document;
            try {
                document = ExcelDocument.Load(stream, options.LoadOptions);
            } catch {
                stream.Dispose();
                throw;
            }

            report.Add(
                OfficeDiagnosticSeverity.Information,
                "DriveExportImport",
                "The Google spreadsheet was exported to XLSX through Drive and loaded by OfficeIMO.",
                code: "SHEETS.IMPORT.DRIVE_EXPORT",
                action: TranslationAction.Preserve,
                targetId: spreadsheetId);
            if (options.Ranges.Count > 0) {
                report.Add(
                    OfficeDiagnosticSeverity.Warning,
                    "PartialImport",
                    "Drive-export import always returns the complete workbook; range selection applies only to native import.",
                    code: "SHEETS.IMPORT.RANGES_IGNORED",
                    action: TranslationAction.Preserve,
                    count: options.Ranges.Count);
            }

            return new GoogleSheetsImportResult(document, BuildReference(source, spreadsheetId, report), report);
        }

        private static async Task<GoogleSheetsImportResult> ImportNativeAsync(
            string spreadsheetId,
            GoogleWorkspaceSession session,
            GoogleSheetsImportOptions options,
            CancellationToken cancellationToken) {
            var report = new TranslationReport();
            using var drive = new GoogleDriveClient(session);
            GoogleDriveFile source = await drive.GetFileAsync(spreadsheetId, report: report, cancellationToken: cancellationToken).ConfigureAwait(false);
            EnsureSpreadsheet(source, spreadsheetId);
            EnsureDownloadable(source, spreadsheetId);

            GoogleWorkspaceAccessToken token = await session
                .AcquireAccessTokenAsync(new[] { GoogleWorkspaceScopeCatalog.SpreadsheetsReadonly }, cancellationToken)
                .ConfigureAwait(false);
            string uri = BuildNativeReadUri(spreadsheetId, options);
            GoogleSheetsNativeSpreadsheet spreadsheet;
            using (var transport = new GoogleWorkspaceHttpTransport(session)) {
                spreadsheet = await transport.SendJsonAsync<GoogleSheetsNativeSpreadsheet>(
                    token.AccessToken,
                    HttpMethod.Get,
                    uri,
                    null,
                    GoogleWorkspaceRequestSafety.Safe,
                    "Google Sheets API",
                    report,
                    GoogleSheetsJsonSerializerContext.Default.GoogleSheetsNativeSpreadsheet,
                    options.MaxInputBytes,
                    cancellationToken: cancellationToken).ConfigureAwait(false);
            }

            ValidateNativeSpreadsheet(spreadsheet, options);
            ExcelDocument document = ProjectNativeSpreadsheet(spreadsheet, report);
            report.Add(
                OfficeDiagnosticSeverity.Information,
                "NativeImport",
                "Native Sheets values, formulas, core styles, sheet settings, merges, notes, and named ranges were projected into OfficeIMO.",
                code: "SHEETS.IMPORT.NATIVE",
                action: TranslationAction.Preserve,
                targetId: spreadsheetId);
            return new GoogleSheetsImportResult(document, BuildReference(source, spreadsheetId, report, spreadsheet), report);
        }

        private static ExcelDocument ProjectNativeSpreadsheet(
            GoogleSheetsNativeSpreadsheet spreadsheet,
            TranslationReport report) {
            var stream = new MemoryStream();
            ExcelDocument document = ExcelDocument.Create(stream);
            try {
                var sheetNames = new Dictionary<int, string>();
                foreach (GoogleSheetsNativeSheet nativeSheet in spreadsheet.Sheets.OrderBy(sheet => sheet.Properties.Index)) {
                    string title = string.IsNullOrWhiteSpace(nativeSheet.Properties.Title)
                        ? $"Sheet{nativeSheet.Properties.Index + 1}"
                        : nativeSheet.Properties.Title;
                    ExcelSheet sheet = document.AddSheet(title);
                    sheetNames[nativeSheet.Properties.SheetId] = sheet.Name;
                    ApplySheetProperties(sheet, nativeSheet.Properties);
                    ApplyGridData(sheet, nativeSheet.Data, report);
                    ApplyDimensionGroups(sheet, nativeSheet.Properties, nativeSheet.RowGroups, "ROWS", report);
                    ApplyDimensionGroups(sheet, nativeSheet.Properties, nativeSheet.ColumnGroups, "COLUMNS", report);
                    ApplyMerges(sheet, nativeSheet.Merges);
                    AddNativeObjectDiagnostics(nativeSheet, report);
                }

                foreach (GoogleSheetsNativeNamedRange namedRange in spreadsheet.NamedRanges) {
                    if (string.IsNullOrWhiteSpace(namedRange.Name)
                        || !sheetNames.TryGetValue(namedRange.Range.SheetId, out string? sheetName)
                        || !TryBuildA1Range(namedRange.Range, out string? a1Range)) {
                        report.Add(
                            OfficeDiagnosticSeverity.Warning,
                            "NamedRanges",
                            $"Native named range '{namedRange.Name}' could not be represented as an Excel range.",
                            code: "SHEETS.IMPORT.NAMED_RANGE_SKIPPED",
                            action: TranslationAction.Skip);
                        continue;
                    }

                    document.SetNamedRange(namedRange.Name, $"'{EscapeSheetName(sheetName)}'!{a1Range}", save: false);
                }

                document.Save();
                return document;
            } catch {
                document.Dispose();
                stream.Dispose();
                throw;
            }
        }

        private static void ApplySheetProperties(ExcelSheet sheet, GoogleSheetsNativeSheetProperties properties) {
            if (properties.Hidden) sheet.Hidden(true);
            if (properties.RightToLeft) sheet.View.RightToLeft = true;
            if (properties.TabColor != null) sheet.TabColor(OfficeColor.Parse(ToHex(properties.TabColor), OfficeColorSyntax.Hex));
            if (properties.GridProperties != null) {
                if (properties.GridProperties.FrozenRowCount > 0 || properties.GridProperties.FrozenColumnCount > 0) {
                    sheet.View.Freeze(properties.GridProperties.FrozenRowCount, properties.GridProperties.FrozenColumnCount);
                }
                sheet.View.ShowGridlines = !properties.GridProperties.HideGridlines;
            }
        }

        private static void ApplyGridData(
            ExcelSheet sheet,
            IReadOnlyList<GoogleSheetsNativeGridData> data,
            TranslationReport report) {
            foreach (GoogleSheetsNativeGridData block in data) {
                ApplyDimensionMetadata(sheet, block);
                for (int rowOffset = 0; rowOffset < block.RowData.Count; rowOffset++) {
                    GoogleSheetsNativeRowData row = block.RowData[rowOffset];
                    for (int columnOffset = 0; columnOffset < row.Values.Count; columnOffset++) {
                        int rowIndex = block.StartRow + rowOffset + 1;
                        int columnIndex = block.StartColumn + columnOffset + 1;
                        ApplyCell(sheet, rowIndex, columnIndex, row.Values[columnOffset], report);
                    }
                }
            }
        }

        private static void ApplyDimensionMetadata(ExcelSheet sheet, GoogleSheetsNativeGridData block) {
            for (int offset = 0; offset < block.RowMetadata.Count; offset++) {
                int rowIndex = block.StartRow + offset + 1;
                if (rowIndex > 1048576) break;
                GoogleSheetsNativeDimensionProperties metadata = block.RowMetadata[offset];
                if (metadata.PixelSize is int pixels && pixels > 0) {
                    sheet.RowHeight(rowIndex, OfficeIMO.OfficeLength.Points(pixels * 72d / 96d));
                }
                if (metadata.HiddenByUser == true) {
                    sheet.RowHidden(rowIndex, true);
                }
            }

            for (int offset = 0; offset < block.ColumnMetadata.Count; offset++) {
                int columnIndex = block.StartColumn + offset + 1;
                if (columnIndex > 16384) break;
                GoogleSheetsNativeDimensionProperties metadata = block.ColumnMetadata[offset];
                if (metadata.PixelSize is int pixels && pixels > 0) {
                    sheet.ColumnWidth(columnIndex, OfficeIMO.Excel.ExcelColumnWidth.Characters(ConvertPixelsToExcelColumnWidth(pixels)));
                }
                if (metadata.HiddenByUser == true) {
                    sheet.ColumnHidden(columnIndex, true);
                }
            }
        }

        private static void ApplyDimensionGroups(
            ExcelSheet sheet,
            GoogleSheetsNativeSheetProperties properties,
            IReadOnlyList<GoogleSheetsNativeDimensionGroup> groups,
            string dimension,
            TranslationReport report) {
            int maximum = string.Equals(dimension, "ROWS", StringComparison.Ordinal) ? 1048576 : 16384;
            var levels = new Dictionary<int, byte>();
            foreach (GoogleSheetsNativeDimensionGroup group in groups) {
                GoogleSheetsNativeDimensionRange range = group.Range;
                if (range.SheetId != properties.SheetId
                    || !string.Equals(range.Dimension, dimension, StringComparison.OrdinalIgnoreCase)
                    || range.StartIndex < 0
                    || range.EndIndex <= range.StartIndex
                    || group.Depth <= 0) {
                    report.Add(
                        OfficeDiagnosticSeverity.Warning,
                        "DimensionGroups",
                        $"A native {dimension.ToLowerInvariant()} group on '{properties.Title}' had an invalid range or depth and was skipped.",
                        path: properties.Title,
                        code: "SHEETS.IMPORT.DIMENSION_GROUP_SKIPPED",
                        action: TranslationAction.Skip);
                    continue;
                }

                byte level = (byte)Math.Min(7, group.Depth);
                if (group.Depth > 7) {
                    report.AddUnique(
                        OfficeDiagnosticSeverity.Warning,
                        "DimensionGroups",
                        $"Google Sheets outline depth exceeds Excel's maximum of 7 on '{properties.Title}'; deeper groups were flattened to level 7.",
                        path: properties.Title,
                        code: "SHEETS.IMPORT.DIMENSION_GROUP_DEPTH_FLATTENED",
                        action: TranslationAction.Flatten);
                }
                int end = Math.Min(maximum, range.EndIndex);
                for (int index = range.StartIndex; index < end; index++) {
                    int oneBasedIndex = index + 1;
                    if (!levels.TryGetValue(oneBasedIndex, out byte existing) || level > existing) {
                        levels[oneBasedIndex] = level;
                    }
                }
            }

            foreach (KeyValuePair<int, byte> item in levels.OrderBy(item => item.Key)) {
                if (string.Equals(dimension, "ROWS", StringComparison.Ordinal)) {
                    sheet.RowOutline(item.Key, item.Value, save: false);
                } else {
                    sheet.ColumnOutline(item.Key, item.Value, save: false);
                }
            }
        }

        private static double ConvertPixelsToExcelColumnWidth(int pixels) {
            const double maximumDigitWidth = 7d;
            double roundingOffset = Math.Truncate(128d / maximumDigitWidth) / 256d;
            return Math.Max(0d, (pixels / maximumDigitWidth) - roundingOffset);
        }

        private static void ApplyCell(
            ExcelSheet sheet,
            int row,
            int column,
            GoogleSheetsNativeCellData cell,
            TranslationReport report) {
            GoogleSheetsNativeExtendedValue? entered = cell.UserEnteredValue;
            GoogleSheetsNativeExtendedValue? effective = cell.EffectiveValue;
            if (!string.IsNullOrWhiteSpace(entered?.FormulaValue)) {
                string formula = entered!.FormulaValue!;
                sheet.Cell(row, column).Formula(formula.StartsWith("=", StringComparison.Ordinal) ? formula.Substring(1) : formula);
            } else if (entered?.StringValue != null) {
                sheet.Cell(row, column).Value(entered.StringValue);
            } else if (entered?.NumberValue is double number) {
                sheet.Cell(row, column).Value(number);
            } else if (entered?.BoolValue is bool boolean) {
                sheet.Cell(row, column).Value(boolean);
            } else if (effective?.StringValue != null) {
                sheet.Cell(row, column).Value(effective.StringValue);
            } else if (effective?.NumberValue is double effectiveNumber) {
                sheet.Cell(row, column).Value(effectiveNumber);
            } else if (effective?.BoolValue is bool effectiveBoolean) {
                sheet.Cell(row, column).Value(effectiveBoolean);
            } else if (effective?.ErrorValue != null) {
                sheet.Cell(row, column).Value(cell.FormattedValue ?? effective.ErrorValue.Type ?? "#ERROR!");
                report.AddUnique(
                    OfficeDiagnosticSeverity.Warning,
                    "FormulaErrors",
                    "Native formula errors are imported as their displayed value.",
                    path: sheet.Name,
                    code: "SHEETS.IMPORT.FORMULA_ERROR",
                    action: TranslationAction.Flatten);
            } else if (!string.IsNullOrEmpty(cell.FormattedValue)) {
                sheet.Cell(row, column).Value(cell.FormattedValue!);
            }

            ApplyCellFormat(sheet, row, column, cell.UserEnteredFormat);
            ApplyRichText(sheet, row, column, cell, report);
            if (!string.IsNullOrWhiteSpace(cell.Note)) {
                sheet.AddComment(row, column, cell.Note!, "Google Sheets");
            }

            if (cell.DataValidation != null) {
                report.AddUnique(
                    OfficeDiagnosticSeverity.Warning,
                    "DataValidation",
                    "Native data-validation metadata is detected; use Drive-export import when exact validation preservation is required.",
                    path: sheet.Name,
                    code: "SHEETS.IMPORT.DATA_VALIDATION_FALLBACK",
                    action: TranslationAction.Flatten);
            }
            if (cell.PivotTable != null) {
                report.AddUnique(
                    OfficeDiagnosticSeverity.Warning,
                    "PivotTables",
                    "Native pivot tables are detected; use Drive-export import for pivot preservation.",
                    path: sheet.Name,
                    code: "SHEETS.IMPORT.PIVOT_FALLBACK",
                    action: TranslationAction.Flatten);
            }
        }

        private static void ApplyCellFormat(
            ExcelSheet sheet,
            int row,
            int column,
            GoogleSheetsNativeCellFormat? format) {
            if (format == null) return;
            if (!string.IsNullOrWhiteSpace(format.NumberFormat?.Pattern)) sheet.Cell(row, column).NumberFormat(format.NumberFormat!.Pattern!);
            if (format.BackgroundColor != null) sheet.Cell(row, column).FillColor(OfficeColor.Parse(ToHex(format.BackgroundColor), OfficeColorSyntax.Hex));
            if (format.TextFormat != null) {
                GoogleSheetsNativeTextFormat text = format.TextFormat;
                if (text.Bold == true) sheet.Cell(row, column).Bold();
                if (text.Italic == true) sheet.Cell(row, column).Italic();
                if (text.Underline == true) sheet.Cell(row, column).Underline();
                if (text.Strikethrough == true) sheet.Cell(row, column).Strikethrough();
                if (!string.IsNullOrWhiteSpace(text.FontFamily)) sheet.Cell(row, column).FontFamily(text.FontFamily!);
                if (text.FontSize is int fontSize && fontSize > 0) sheet.Cell(row, column).FontSize(global::OfficeIMO.OfficeLength.Points(fontSize));
                if (text.ForegroundColor != null) sheet.Cell(row, column).Color(OfficeColor.Parse(ToHex(text.ForegroundColor), OfficeColorSyntax.Hex));
            }

            switch (format.HorizontalAlignment) {
                case "LEFT": sheet.Cell(row, column).HorizontalAlignment(ExcelHorizontalAlignment.Left); break;
                case "CENTER": sheet.Cell(row, column).HorizontalAlignment(ExcelHorizontalAlignment.Center); break;
                case "RIGHT": sheet.Cell(row, column).HorizontalAlignment(ExcelHorizontalAlignment.Right); break;
                case "JUSTIFY": sheet.Cell(row, column).HorizontalAlignment(ExcelHorizontalAlignment.Justify); break;
            }
            switch (format.VerticalAlignment) {
                case "TOP": sheet.Cell(row, column).VerticalAlignment(ExcelVerticalAlignment.Top); break;
                case "MIDDLE": sheet.Cell(row, column).VerticalAlignment(ExcelVerticalAlignment.Center); break;
                case "BOTTOM": sheet.Cell(row, column).VerticalAlignment(ExcelVerticalAlignment.Bottom); break;
            }
            if (string.Equals(format.WrapStrategy, "WRAP", StringComparison.Ordinal)) sheet.Cell(row, column).WrapText();
            if (format.TextRotation?.Vertical == true) sheet.Cell(row, column).TextRotation(255);
            else if (format.TextRotation?.Angle is int angle) sheet.Cell(row, column).TextRotation(angle >= 0 ? angle : 90 - angle);
        }

        private static void ApplyRichText(
            ExcelSheet sheet,
            int row,
            int column,
            GoogleSheetsNativeCellData cell,
            TranslationReport report) {
            if (cell.TextFormatRuns.Count == 0) return;
            string? text = cell.UserEnteredValue?.StringValue;
            if (text == null || !HasValidTextFormatRunIndexes(cell.TextFormatRuns, text.Length)) {
                report.AddUnique(
                    OfficeDiagnosticSeverity.Warning,
                    "RichText",
                    "Native rich-text runs could not be projected because their source value or character indexes were invalid.",
                    path: sheet.Name,
                    code: "SHEETS.IMPORT.RICH_TEXT_FALLBACK",
                    action: TranslationAction.Flatten);
                return;
            }

            GoogleSheetsNativeTextFormat? baseFormat = cell.UserEnteredFormat?.TextFormat;
            var projected = new List<ExcelRichTextRun>();
            int cursor = 0;
            for (int index = 0; index < cell.TextFormatRuns.Count; index++) {
                GoogleSheetsNativeTextFormatRun sourceRun = cell.TextFormatRuns[index];
                if (sourceRun.StartIndex > cursor) {
                    projected.Add(CreateRichTextRun(text.Substring(cursor, sourceRun.StartIndex - cursor), baseFormat, null));
                }

                int endIndex = index + 1 < cell.TextFormatRuns.Count
                    ? cell.TextFormatRuns[index + 1].StartIndex
                    : text.Length;
                if (endIndex > sourceRun.StartIndex) {
                    projected.Add(CreateRichTextRun(text.Substring(sourceRun.StartIndex, endIndex - sourceRun.StartIndex), baseFormat, sourceRun.Format));
                }
                cursor = endIndex;
            }

            if (projected.Count > 0) sheet.Cell(row, column).RichText(projected);
        }

        private static bool HasValidTextFormatRunIndexes(IReadOnlyList<GoogleSheetsNativeTextFormatRun> runs, int textLength) {
            int previous = -1;
            foreach (GoogleSheetsNativeTextFormatRun run in runs) {
                if (run.StartIndex < 0 || run.StartIndex > textLength || run.StartIndex <= previous) return false;
                previous = run.StartIndex;
            }
            return true;
        }

        private static ExcelRichTextRun CreateRichTextRun(
            string text,
            GoogleSheetsNativeTextFormat? baseFormat,
            GoogleSheetsNativeTextFormat? runFormat) {
            GoogleSheetsNativeColor? color = runFormat?.ForegroundColor ?? baseFormat?.ForegroundColor;
            return new ExcelRichTextRun(text) {
                Bold = runFormat?.Bold ?? baseFormat?.Bold ?? false,
                Italic = runFormat?.Italic ?? baseFormat?.Italic ?? false,
                Underline = runFormat?.Underline ?? baseFormat?.Underline ?? false,
                Strikethrough = runFormat?.Strikethrough ?? baseFormat?.Strikethrough ?? false,
                FontFamily = runFormat?.FontFamily ?? baseFormat?.FontFamily,
                FontSize = (runFormat?.FontSize ?? baseFormat?.FontSize) is int points ? global::OfficeIMO.OfficeLength.Points(points) : (global::OfficeIMO.OfficeLength?)null,
                Color = color == null ? null : OfficeColor.Parse(ToHex(color), OfficeColorSyntax.Hex),
            };
        }

        private static void ApplyMerges(ExcelSheet sheet, IReadOnlyList<GoogleSheetsNativeGridRange> ranges) {
            foreach (GoogleSheetsNativeGridRange range in ranges) {
                if (TryBuildA1Range(range, out string? a1Range)) {
                    sheet.Range(a1Range!).Merge();
                }
            }
        }

        private static void AddNativeObjectDiagnostics(GoogleSheetsNativeSheet sheet, TranslationReport report) {
            AddFallbackNotice(report, sheet.Properties.Title, "ConditionalFormatting", "conditional-format rules", sheet.ConditionalFormats.Count);
            AddFallbackNotice(report, sheet.Properties.Title, "Charts", "charts", sheet.Charts.Count);
            AddFallbackNotice(report, sheet.Properties.Title, "Tables", "tables", sheet.Tables.Count);
            AddFallbackNotice(report, sheet.Properties.Title, "FilterViews", "filter views", sheet.FilterViews.Count);
            AddFallbackNotice(report, sheet.Properties.Title, "BasicFilters", "basic filters", sheet.BasicFilter == null ? 0 : 1);
        }

        private static void AddFallbackNotice(TranslationReport report, string sheet, string feature, string description, int count) {
            if (count == 0) return;
            report.Add(
                OfficeDiagnosticSeverity.Warning,
                feature,
                $"Native import detected {count} {description} on '{sheet}'. Use Drive-export import for broad object preservation.",
                path: sheet,
                code: "SHEETS.IMPORT." + feature.ToUpperInvariant() + "_FALLBACK",
                action: TranslationAction.Flatten,
                count: count);
        }

        private static string BuildNativeReadUri(string spreadsheetId, GoogleSheetsImportOptions options) {
            var uri = new StringBuilder("https://sheets.googleapis.com/v4/spreadsheets/")
                .Append(Uri.EscapeDataString(spreadsheetId))
                .Append("?fields=")
                .Append(Uri.EscapeDataString(string.IsNullOrWhiteSpace(options.Fields) ? NativeFields : options.Fields!));
            foreach (string range in options.Ranges.Where(range => !string.IsNullOrWhiteSpace(range))) {
                uri.Append("&ranges=").Append(Uri.EscapeDataString(range));
            }
            return uri.ToString();
        }

        private static void ValidateOptions(GoogleSheetsImportOptions options) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxInputBytes, nameof(options.MaxInputBytes));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxSheets, nameof(options.MaxSheets));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxCells, nameof(options.MaxCells));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxDimensionGroupMembers, nameof(options.MaxDimensionGroupMembers));
        }

        private static void ValidateNativeSpreadsheet(
            GoogleSheetsNativeSpreadsheet spreadsheet,
            GoogleSheetsImportOptions options) {
            if (spreadsheet.Sheets.Count > options.MaxSheets) {
                throw new OfficeLimitExceededException("google-workspace", "MaxSheets", options.MaxSheets, message: $"Google Sheets native import exceeded the configured {options.MaxSheets} sheet limit.");
            }

            long projectedEntries = 0;
            long dimensionGroupMembers = 0;
            foreach (GoogleSheetsNativeSheet sheet in spreadsheet.Sheets) {
                foreach (GoogleSheetsNativeGridData block in sheet.Data) {
                    long dimensionMetadataEntries = (long)block.RowMetadata.Count + block.ColumnMetadata.Count;
                    if (dimensionMetadataEntries > options.MaxCells - projectedEntries) {
                        throw new OfficeLimitExceededException("google-workspace", "MaxCells", options.MaxCells, message: $"Google Sheets native import exceeded the configured {options.MaxCells} cell and dimension-metadata limit.");
                    }
                    projectedEntries += dimensionMetadataEntries;

                    foreach (GoogleSheetsNativeRowData row in block.RowData) {
                        if (row.Values.Count > options.MaxCells - projectedEntries) {
                            throw new OfficeLimitExceededException("google-workspace", "MaxCells", options.MaxCells, message: $"Google Sheets native import exceeded the configured {options.MaxCells} cell limit.");
                        }
                        projectedEntries += row.Values.Count;
                    }
                }
                CountDimensionGroupMembers(sheet.RowGroups, sheet.Properties.SheetId, "ROWS", 1048576,
                    options, ref dimensionGroupMembers);
                CountDimensionGroupMembers(sheet.ColumnGroups, sheet.Properties.SheetId, "COLUMNS", 16384,
                    options, ref dimensionGroupMembers);
            }
        }

        private static void CountDimensionGroupMembers(
            IReadOnlyList<GoogleSheetsNativeDimensionGroup> groups,
            int sheetId,
            string dimension,
            int maximum,
            GoogleSheetsImportOptions options,
            ref long total) {
            foreach (GoogleSheetsNativeDimensionGroup group in groups) {
                GoogleSheetsNativeDimensionRange range = group.Range;
                if (range.SheetId != sheetId
                    || !string.Equals(range.Dimension, dimension, StringComparison.OrdinalIgnoreCase)
                    || range.StartIndex < 0
                    || range.StartIndex >= maximum
                    || range.EndIndex <= range.StartIndex
                    || group.Depth <= 0) {
                    continue;
                }

                long members = Math.Min(maximum, range.EndIndex) - (long)range.StartIndex;
                if (members > options.MaxDimensionGroupMembers - total) {
                    throw new OfficeLimitExceededException("google-workspace", "MaxDimensionGroupMembers", options.MaxDimensionGroupMembers, message: $"Google Sheets native import exceeded the configured {options.MaxDimensionGroupMembers} dimension-group member limit.");
                }
                total += members;
            }
        }

        private static void EnsureSpreadsheet(GoogleDriveFile source, string spreadsheetId) {
            if (!string.Equals(source.MimeType, GoogleDriveMimeTypes.Spreadsheet, StringComparison.Ordinal)) {
                throw new InvalidOperationException($"Drive file '{spreadsheetId}' is not a Google spreadsheet (mimeType: '{source.MimeType}').");
            }
        }

        private static void EnsureDownloadable(GoogleDriveFile source, string spreadsheetId) {
            if (source.Capabilities != null && !source.Capabilities.CanDownload) {
                throw new InvalidOperationException($"Drive file '{spreadsheetId}' cannot be downloaded or exported by the current principal.");
            }
        }

        private static GoogleSpreadsheetReference BuildReference(
            GoogleDriveFile source,
            string spreadsheetId,
            TranslationReport report,
            GoogleSheetsNativeSpreadsheet? native = null) {
            return new GoogleSpreadsheetReference {
                SpreadsheetId = native?.SpreadsheetId ?? source.Id ?? spreadsheetId,
                FileId = source.Id ?? spreadsheetId,
                Name = native?.Properties?.Title ?? source.Name,
                MimeType = source.MimeType,
                WebViewLink = native?.SpreadsheetUrl ?? source.WebViewLink,
                DriveVersion = source.Version,
                ModifiedTime = source.ModifiedTime,
                Report = report,
            };
        }

        private static bool TryBuildA1Range(GoogleSheetsNativeGridRange range, out string? a1Range) {
            a1Range = null;
            bool hasRows = range.StartRowIndex.HasValue && range.EndRowIndex.HasValue;
            bool hasColumns = range.StartColumnIndex.HasValue && range.EndColumnIndex.HasValue;
            if ((!hasRows && (range.StartRowIndex.HasValue || range.EndRowIndex.HasValue))
                || (!hasColumns && (range.StartColumnIndex.HasValue || range.EndColumnIndex.HasValue))
                || (!hasRows && !hasColumns)
                || (hasRows && range.EndRowIndex <= range.StartRowIndex)
                || (hasColumns && range.EndColumnIndex <= range.StartColumnIndex)) {
                return false;
            }

            if (!hasRows) {
                a1Range = ToColumnName(range.StartColumnIndex!.Value + 1)
                    + "1:"
                    + ToColumnName(range.EndColumnIndex!.Value)
                    + "1048576";
            } else if (!hasColumns) {
                a1Range = "A"
                    + (range.StartRowIndex!.Value + 1).ToString(CultureInfo.InvariantCulture)
                    + ":"
                    + "XFD"
                    + range.EndRowIndex!.Value.ToString(CultureInfo.InvariantCulture);
            } else {
                a1Range = ToColumnName(range.StartColumnIndex!.Value + 1)
                    + (range.StartRowIndex!.Value + 1).ToString(CultureInfo.InvariantCulture)
                    + ":"
                    + ToColumnName(range.EndColumnIndex!.Value)
                    + range.EndRowIndex!.Value.ToString(CultureInfo.InvariantCulture);
            }
            return true;
        }

        private static string ToColumnName(int column) {
            var builder = new StringBuilder();
            while (column > 0) {
                column--;
                builder.Insert(0, (char)('A' + (column % 26)));
                column /= 26;
            }
            return builder.ToString();
        }

        private static string ToHex(GoogleSheetsNativeColor color) {
            int red = ToByte(color.Red);
            int green = ToByte(color.Green);
            int blue = ToByte(color.Blue);
            return $"#{red:X2}{green:X2}{blue:X2}";
        }

        private static int ToByte(double component) => Math.Max(0, Math.Min(255, (int)Math.Round(component * 255d)));
        private static string EscapeSheetName(string name) => name.Replace("'", "''");
    }
}
