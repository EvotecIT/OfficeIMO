using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        // Measures buffered cells through the same paths as worksheet cells, so the widths match
        // the DOM route and the cells can still reach a direct writer. Formats the buffer does
        // not reproduce are left to that route.
        private bool TryAutoFitPendingCells(IReadOnlyList<int>? columns, ExcelExecutionMode? mode, CancellationToken ct) {
            AutoFitMeasurementPlan? plan = null;
            Locking.ExecuteWrite(_excelDocument.EnsureLock(), () => plan = TryBuildPendingCellAutoFitPlan(columns, ct));
            if (plan == null) {
                return false;
            }

            if (plan.Columns.Count > 0) {
                AutoFitColumnsInternal(plan, mode, ct);
                RefreshTablePrintDefaults();
            }

            return true;
        }

        // A workbook that has not opened its package holds written values as recorded changes. Opening it replays them
        // into the cell buffer, where they are measured without building the worksheet's cell markup.
        private bool TryAutoFitRecordedCells(IReadOnlyList<int>? columns, ExcelExecutionMode? mode, CancellationToken ct) {
            if (!_excelDocument.IsPackageDeferred) return false;
            _excelDocument.OpenDeferredPackageBeforeReadingRecordedChanges();
            return TryAutoFitPendingCells(columns, mode, ct);
        }

        private AutoFitMeasurementPlan? TryBuildPendingCellAutoFitPlan(IReadOnlyList<int>? columns, CancellationToken ct) {
            ExcelCellValueBuffer? buffer = _pendingCellValueDirectSaveBuffer;
            if (buffer == null || buffer.CellCount < PendingDirectCellValueMinimumCellCount) {
                return null;
            }

            var targets = new Dictionary<int, int>();
            var columnsList = new List<int>();
            if (columns != null) {
                columnsList.AddRange(columns);
                for (int i = 0; i < columnsList.Count; i++) {
                    targets[columnsList[i]] = i;
                }
            }

            HashSet<string> sharedTexts = CollectPendingTextsThatFitSharedStrings();
            var measurements = new List<AutoFitMeasurement>();
            var uniqueMeasurements = new HashSet<AutoFitMeasurementKey>();
            var simpleTextMaxLengths = new Dictionary<(int TargetIndex, uint StyleIndex), int>();
            var textContext = CreateAutoFitTextContext(includeSharedStrings: false);
            // Read only when recorded text reuses an existing shared string, which may carry its own runs.
            AutoFitTextContext? sharedStringContext = null;
            ExcelWorksheetGrid grid = GetOrCreateSheetData();
            Dictionary<int, uint>? rowStyles = CollectInheritedRowStyles(grid);
            Dictionary<int, uint>? columnStyles = null;
            for (int rowIndex = 0; rowIndex < buffer.WrittenRowCount; rowIndex++) {
                ct.ThrowIfCancellationRequested();
                uint? rowStyle = rowStyles != null && rowStyles.TryGetValue(buffer.GetRowNumber(rowIndex), out uint styled) ? styled : null;
                int end = buffer.GetEndCellIndex(rowIndex);
                for (int cellIndex = buffer.GetFirstCellIndex(rowIndex); cellIndex < end; cellIndex++) {
                    int column = buffer.GetColumn(cellIndex);
                    if (!targets.TryGetValue(column, out int targetIndex)) {
                        if (columns != null) {
                            continue;
                        }

                        targetIndex = columnsList.Count;
                        targets[column] = targetIndex;
                        columnsList.Add(column);
                    }

                    ExcelBufferedCell cell = buffer.GetCell(cellIndex);
                    if (cell.Kind == ExcelBufferedCellKind.Blank
                        || cell.Kind == ExcelBufferedCellKind.StyleOnly
                        || cell.Kind == ExcelBufferedCellKind.Formula) {
                        continue;
                    }

                    // A new cell takes its row's style, or else its column's, as the worksheet cell does.
                    uint inherited = rowStyle ?? GetInheritedColumnStyle(grid, column, ref columnStyles);
                    uint style = GetEffectiveBufferedStyle(buffer, cellIndex, inherited);
                    // A date or time can add its automatic number format here; measure it with that format, not as a serial.
                    if (textContext.Styles.LacksFormat(style)) {
                        textContext = CreateAutoFitTextContext(includeSharedStrings: false);
                        sharedStringContext = null;
                    }
                    if (cell.Reference is string text) {
                        bool existing = _excelDocument.TryGetExistingSharedStringIndex(text, out int sharedIndex, out _, out _);
                        if (existing || sharedTexts.Contains(text)) {
                            string displayText = FormatAutoFitTextValue(text, style, textContext);
                            IReadOnlyList<AutoFitTextRun>? runs = existing
                                ? GetSharedStringAutoFitRichTextRuns(sharedIndex, style, sharedStringContext ??= CreateAutoFitTextContext())
                                : null;
                            if (!string.IsNullOrWhiteSpace(displayText) && uniqueMeasurements.Add(new AutoFitMeasurementKey(targetIndex, style, displayText, runs))) {
                                measurements.Add(new AutoFitMeasurement(targetIndex, style, displayText, runs));
                            }

                            continue;
                        }
                    }

                    if (!TryGetBufferedAutoFitValue(cell, out ExcelCellValueType dataType, out string raw)) return null;
                    if (TryPrepareAutoFitMeasurement(dataType, raw, null, style, targetIndex, textContext, simpleTextMaxLengths, out string display)
                        && uniqueMeasurements.Add(new AutoFitMeasurementKey(targetIndex, style, display, null))) {
                        measurements.Add(new AutoFitMeasurement(targetIndex, style, display, null));
                    }
                }
            }

            if (columns == null) {
                AddDeclaredColumns(targets, columnsList);
            }

            return new AutoFitMeasurementPlan(columnsList, measurements);
        }

        // Rows whose style applies to new cells; null when the worksheet has none.
        private static Dictionary<int, uint>? CollectInheritedRowStyles(ExcelWorksheetGrid grid) {
            Dictionary<int, uint>? styles = null;
            foreach (ExcelGridRow row in grid.Rows) {
                if (row.Markup.BooleanAttribute("customFormat") == true && row.StyleIndex is uint style) {
                    (styles ??= new Dictionary<int, uint>())[row.EffectiveIndex] = style;
                }
            }

            return styles;
        }

        private static uint GetInheritedColumnStyle(ExcelWorksheetGrid grid, int column, ref Dictionary<int, uint>? styles) {
            styles ??= new Dictionary<int, uint>();
            if (!styles.TryGetValue(column, out uint style)) {
                style = ResolveInheritedCellStyle(grid, null, column);
                styles[column] = style;
            }

            return style;
        }

        private void AddDeclaredColumns(Dictionary<int, int> targets, List<int> columnsList) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            var declared = WorksheetMetadataRoot.Child(spreadsheet, "cols");
            foreach (var column in declared.Children(spreadsheet, "col")) {
                uint max = Math.Min(column.UInt32Attribute("max") ?? 0, ExcelA1.MaxColumns);
                for (uint index = column.UInt32Attribute("min") ?? 0; index <= max; index++) {
                    if (!targets.ContainsKey((int)index)) {
                        targets[(int)index] = columnsList.Count;
                        columnsList.Add((int)index);
                    }
                }
            }
        }

        // Follows the DOM route, where text joins the shared table until it holds
        // CellValuePlainStringPromotionSharedStringCount entries and later text stays plain.
        private HashSet<string> CollectPendingTextsThatFitSharedStrings() {
            var texts = new HashSet<string>(StringComparer.Ordinal);
            int capacity = CellValuePlainStringPromotionSharedStringCount - _excelDocument.SharedStringCount;
            foreach (ExcelSheet sheet in _excelDocument.PendingDirectCellValueSheets) {
                foreach (string text in sheet._pendingCellValueDirectSaveBuffer!.EnumerateText()) {
                    if (texts.Count >= capacity) {
                        return texts;
                    }

                    texts.Add(text);
                }
            }

            return texts;
        }

        private bool TryGetBufferedAutoFitValue(in ExcelBufferedCell cell, out ExcelCellValueType dataType, out string raw) {
            dataType = ExcelCellValueType.Number;
            switch (cell.Kind) {
                case ExcelBufferedCellKind.Text:
                    dataType = ExcelCellValueType.String;
                    raw = Utilities.ExcelSanitizer.EncodeXString((string)cell.Reference!);
                    break;
                case ExcelBufferedCellKind.Number:
                    raw = InvariantNumberText.Get(cell.NumberValue);
                    break;
                case ExcelBufferedCellKind.Int32:
                    raw = InvariantNumberText.Get((int)cell.Bits);
                    break;
                case ExcelBufferedCellKind.Int64:
                    raw = InvariantNumberText.Get(cell.Bits);
                    break;
                case ExcelBufferedCellKind.Boolean:
                    dataType = ExcelCellValueType.Boolean;
                    raw = cell.Bits != 0L ? "1" : "0";
                    break;
                case ExcelBufferedCellKind.DateTime:
                    raw = InvariantNumberText.Get(ExcelDateSystemConverter.ToSerial(cell.DateTimeValue, _excelDocument.DateSystem));
                    break;
                default:
                    raw = string.Empty;
                    return false;
            }
            return true;
        }
    }
}
