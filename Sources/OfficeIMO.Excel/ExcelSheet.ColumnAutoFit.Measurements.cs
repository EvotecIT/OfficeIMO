using System.Collections.Concurrent;
using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private AutoFitMeasurementPlan BuildAutoFitMeasurementPlanForAllColumns(CancellationToken ct) {
            EnsureAutoFitSharedStringPart();
            // The scan runs in its own method: a lock scope around the loops keeps them from compiling as tightly.
            using (EnterCellReadLock()) return ScanAutoFitMeasurementPlanForAllColumns(ct);
        }

        private AutoFitMeasurementPlan ScanAutoFitMeasurementPlanForAllColumns(CancellationToken ct) {
            ExcelWorksheetGrid sheetData = GetOrCreateSheetData();

            var columnsList = new List<int>();
            var targetColumns = new Dictionary<int, int>();
            var measurements = new List<AutoFitMeasurement>();
            var uniqueMeasurements = new HashSet<AutoFitMeasurementKey>();
            var sharedStringMeasurements = new HashSet<(int TargetIndex, uint StyleIndex, int SharedStringId)>();
            var simpleTextMaxLengths = new Dictionary<(int TargetIndex, uint StyleIndex), int>();
            var textContext = CreateAutoFitTextContext();

            foreach (var row in sheetData.Rows) {
                ct.ThrowIfCancellationRequested();

                foreach (ExcelWorksheetScan.CellValueView cell in ExcelWorksheetScan.ReadCells(row, row.EffectiveIndex)) {
                    int columnIndex = cell.Column;
                    if (columnIndex <= 0) continue;
                    if (!targetColumns.TryGetValue(columnIndex, out int targetIndex)) {
                        targetIndex = columnsList.Count;
                        targetColumns[columnIndex] = targetIndex;
                        columnsList.Add(columnIndex);
                    }

                    AddAutoFitMeasurement(cell, targetIndex, textContext, uniqueMeasurements, sharedStringMeasurements, simpleTextMaxLengths, measurements);
                }
            }

            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode column in sheetData.Metadata.Child(ns, "cols").Children(ns, "col")) {
                uint min = column.UInt32Attribute("min") ?? 0;
                uint max = Math.Min(column.UInt32Attribute("max") ?? 0, (uint)ExcelA1.MaxColumns);
                if (min == 0U) continue;
                for (uint i = min; i <= max; i++) {
                    int columnIndex = (int)i;
                    if (!targetColumns.ContainsKey(columnIndex)) {
                        targetColumns[columnIndex] = columnsList.Count;
                        columnsList.Add(columnIndex);
                    }
                }
            }

            return new AutoFitMeasurementPlan(columnsList, measurements);
        }

        private AutoFitMeasurementPlan BuildAutoFitMeasurementPlan(IReadOnlyList<int> columnsList, CancellationToken ct) {
            if (columnsList.Count == 0) {
                return new AutoFitMeasurementPlan(columnsList, new List<AutoFitMeasurement>());
            }
            EnsureAutoFitSharedStringPart();
            using (EnterCellReadLock()) return ScanAutoFitMeasurementPlan(columnsList, ct);
        }

        private AutoFitMeasurementPlan ScanAutoFitMeasurementPlan(IReadOnlyList<int> columnsList, CancellationToken ct) {
            ExcelWorksheetGrid sheetData = GetOrCreateSheetData();

            var targetColumns = new Dictionary<int, int>(columnsList.Count);
            for (int i = 0; i < columnsList.Count; i++) {
                targetColumns[columnsList[i]] = i;
            }

            var measurements = new List<AutoFitMeasurement>();
            var uniqueMeasurements = new HashSet<AutoFitMeasurementKey>();
            var sharedStringMeasurements = new HashSet<(int TargetIndex, uint StyleIndex, int SharedStringId)>();
            var simpleTextMaxLengths = new Dictionary<(int TargetIndex, uint StyleIndex), int>();
            var textContext = CreateAutoFitTextContext();
            foreach (var row in sheetData.Rows) {
                ct.ThrowIfCancellationRequested();

                foreach (ExcelWorksheetScan.CellValueView cell in ExcelWorksheetScan.ReadCells(row, row.EffectiveIndex)) {
                    int columnIndex = cell.Column;
                    if (columnIndex <= 0) continue;
                    if (!targetColumns.TryGetValue(columnIndex, out int targetIndex)) {
                        continue;
                    }

                    AddAutoFitMeasurement(cell, targetIndex, textContext, uniqueMeasurements, sharedStringMeasurements, simpleTextMaxLengths, measurements);
                }
            }

            return new AutoFitMeasurementPlan(columnsList, measurements);
        }

        private void AddAutoFitMeasurement(
            ExcelWorksheetScan.CellValueView cell,
            int targetIndex,
            AutoFitTextContext textContext,
            HashSet<AutoFitMeasurementKey> uniqueMeasurements,
            HashSet<(int TargetIndex, uint StyleIndex, int SharedStringId)> sharedStringMeasurements,
            Dictionary<(int TargetIndex, uint StyleIndex), int> simpleTextMaxLengths,
            List<AutoFitMeasurement> measurements) {
            uint styleIndex = ResolveDisplayStyleIndex(cell.StyleIndex, cell.Row, cell.Column);
            ExcelCellValueType? dataType = cell.ValueType;
            string raw = cell.ValueText ?? string.Empty;
            int? sharedId = null;
            if (dataType == ExcelCellValueType.SharedString
                && int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out int sharedStringId)) {
                if (!sharedStringMeasurements.Add((targetIndex, styleIndex, sharedStringId))) return;
                sharedId = sharedStringId;
            }

            string? richText = dataType == ExcelCellValueType.SharedString
                ? sharedId is int id ? GetCachedSharedStringText(id, textContext) : string.Empty
                : dataType == ExcelCellValueType.InlineString ? ReadInlineCellText(cell.InlineString) : null;
            if (!TryPrepareAutoFitMeasurement(dataType, raw, richText, styleIndex, targetIndex, textContext, simpleTextMaxLengths, out string text)) {
                return;
            }

            var runs = richText == null ? null : GetCellAutoFitRichTextRuns(cell, styleIndex, sharedId, textContext);
            if (uniqueMeasurements.Add(new AutoFitMeasurementKey(targetIndex, styleIndex, text, runs))) {
                measurements.Add(new AutoFitMeasurement(targetIndex, styleIndex, text, runs));
            }
        }

        private bool TryPrepareAutoFitMeasurement(ExcelCellValueType? dataType, string raw, string? richText,
            uint styleIndex, int targetIndex, AutoFitTextContext textContext,
            Dictionary<(int TargetIndex, uint StyleIndex), int> simpleTextMaxLengths, out string text) {
            if (TryGetDateAutoFitSample(dataType, styleIndex, raw, textContext, out text)) return true;

            if (CanSkipRawSimpleAutoFitMeasurement(dataType, raw, targetIndex, styleIndex, textContext, simpleTextMaxLengths)) {
                return false;
            }

            text = richText == null
                ? GetAutoFitText(dataType, styleIndex, raw, textContext, _excelDocument.DateSystem)
                : FormatAutoFitTextValue(richText, styleIndex, textContext);
            if (string.IsNullOrWhiteSpace(text)) return false;

            if (CanUseSimpleAutoFitLengthShortcut(dataType, text)) {
                var simpleKey = (targetIndex, styleIndex);
                if (simpleTextMaxLengths.TryGetValue(simpleKey, out int maxLength) && text.Length <= maxLength) return false;
                simpleTextMaxLengths[simpleKey] = text.Length;
            }

            return true;
        }

        /// <summary>
        /// The canonical date sample of a numeric cell value in a date format, from the cell's parts. The sample formats a
        /// fixed date, so the value only selects the format section; without conditional sections that depends on its sign
        /// alone, and the sample is cached per format and sign.
        /// </summary>
        private static bool TryGetDateAutoFitSample(ExcelCellValueType? dataType, uint styleIndex, string raw,
            AutoFitTextContext textContext, out string sample) {
            sample = string.Empty;
            if (dataType != null && dataType != ExcelCellValueType.Number) {
                return false;
            }

            uint numberFormatId = GetCellNumberFormatId(styleIndex, textContext);
            string? formatCode = GetNumberFormatCode(numberFormatId, textContext);
            if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out double value)) {
                return false;
            }

            bool cacheable = formatCode == null || formatCode.IndexOf('[') < 0;
            var key = (numberFormatId, value < 0 ? 1 : value == 0 ? 2 : 0);
            if (cacheable && textContext.DateSamples.TryGetValue(key, out string? cached)) {
                sample = cached ?? string.Empty;
                return cached != null;
            }

            bool found = ExcelNumberFormatDisplay.IsDateNumberFormat(numberFormatId, formatCode)
                && ExcelNumberFormatDisplay.TryGetDateSample(numberFormatId, formatCode, out sample, value);
            if (!found) sample = string.Empty;
            if (cacheable) textContext.DateSamples[key] = found ? sample : null;
            return found;
        }

        private static bool CanSkipRawSimpleAutoFitMeasurement(
            ExcelCellValueType? dataType, string raw,
            int targetIndex,
            uint styleIndex,
            AutoFitTextContext textContext,
            Dictionary<(int TargetIndex, uint StyleIndex), int> simpleTextMaxLengths) {
            if (dataType != null && dataType != ExcelCellValueType.Number) {
                return false;
            }

            if (string.IsNullOrWhiteSpace(raw)) {
                return false;
            }

            uint numberFormatId = GetCellNumberFormatId(styleIndex, textContext);
            if (numberFormatId != 0U) {
                string? formatCode = GetNumberFormatCode(numberFormatId, textContext);
                if (!string.IsNullOrWhiteSpace(formatCode)
                    && !string.Equals(formatCode, "General", StringComparison.OrdinalIgnoreCase)) {
                    return false;
                }
            }

            for (int i = 0; i < raw.Length; i++) {
                if (!IsSimpleAutoFitCharacter(raw[i])) {
                    return false;
                }
            }

            var simpleKey = (targetIndex, styleIndex);
            return simpleTextMaxLengths.TryGetValue(simpleKey, out int maxLength) && raw.Length <= maxLength;
        }

        private static bool CanUseSimpleAutoFitLengthShortcut(ExcelCellValueType? dataType, string text) {
            if (dataType == ExcelCellValueType.SharedString || dataType == ExcelCellValueType.InlineString) {
                return false;
            }

            for (int i = 0; i < text.Length; i++) {
                char current = text[i];
                if (current == '\n' || current == '\r' || !IsSimpleAutoFitCharacter(current)) {
                    return false;
                }
            }

            return true;
        }


        private static bool TryMeasureSimpleAutoFitTextWidth(
            string text,
            uint styleIndex,
            ExcelTextMeasurer.Style styleInfo,
            ExcelTextMeasurer textMeasurer,
            Dictionary<uint, Dictionary<char, float>> charWidthCache,
            out float measured) {
            measured = 0;
            if (string.IsNullOrEmpty(text)) {
                return false;
            }

            for (int i = 0; i < text.Length; i++) {
                if (!IsSimpleAutoFitCharacter(text[i])) {
                    return false;
                }
            }

            if (!charWidthCache.TryGetValue(styleIndex, out var perCharWidths)) {
                perCharWidths = new Dictionary<char, float>();
                charWidthCache[styleIndex] = perCharWidths;
            }

            float total = 0;
            for (int i = 0; i < text.Length; i++) {
                char current = text[i];
                if (!perCharWidths.TryGetValue(current, out float width)) {
                    width = textMeasurer.MeasureWidthOrDefault(current.ToString(), styleInfo, styleInfo.MaximumDigitWidth);
                    perCharWidths[current] = width;
                }

                total += width;
            }

            // Single-glyph summation can undercount string-level layout slightly on some fonts,
            // so bias upward by roughly one digit width to stay safely on the generous side.
            measured = total + styleInfo.MaximumDigitWidth;
            return true;
        }

        private readonly struct AutoFitMeasurement {
            internal AutoFitMeasurement(int targetIndex, uint styleIndex, string text, IReadOnlyList<AutoFitTextRun>? richTextRuns) {
                _targetIndex = targetIndex;
                _styleIndex = styleIndex;
                _text = text;
                _richTextRuns = richTextRuns;
            }

            private readonly int _targetIndex;
            private readonly uint _styleIndex;
            private readonly string _text;
            private readonly IReadOnlyList<AutoFitTextRun>? _richTextRuns;

            internal int TargetIndex => _targetIndex;
            internal uint StyleIndex => _styleIndex;
            internal string Text => _text;
            internal IReadOnlyList<AutoFitTextRun>? RichTextRuns => _richTextRuns;
        }

        private readonly struct AutoFitMeasurementKey : IEquatable<AutoFitMeasurementKey> {
            internal AutoFitMeasurementKey(int targetIndex, uint styleIndex, string text, IReadOnlyList<AutoFitTextRun>? richTextRuns) {
                _targetIndex = targetIndex;
                _styleIndex = styleIndex;
                _text = text;
                _richTextSignature = CreateRichTextSignature(richTextRuns);
            }

            private readonly int _targetIndex;
            private readonly uint _styleIndex;
            private readonly string _text;
            private readonly string? _richTextSignature;

            public bool Equals(AutoFitMeasurementKey other)
                => _targetIndex == other._targetIndex
                && _styleIndex == other._styleIndex
                && string.Equals(_text, other._text, StringComparison.Ordinal)
                && string.Equals(_richTextSignature, other._richTextSignature, StringComparison.Ordinal);

            public override bool Equals(object? obj)
                => obj is AutoFitMeasurementKey other && Equals(other);

            public override int GetHashCode() {
                unchecked {
                    int hash = _targetIndex;
                    hash = (hash * 397) ^ (int)_styleIndex;
                    hash = (hash * 397) ^ StringComparer.Ordinal.GetHashCode(_text);
                    hash = (hash * 397) ^ (_richTextSignature == null ? 0 : StringComparer.Ordinal.GetHashCode(_richTextSignature));
                    return hash;
                }
            }

            private static string? CreateRichTextSignature(IReadOnlyList<AutoFitTextRun>? runs) {
                if (runs == null || runs.Count == 0) {
                    return null;
                }

                var builder = new StringBuilder();
                for (int i = 0; i < runs.Count; i++) {
                    if (i > 0) {
                        builder.Append('|');
                    }

                    builder.Append(runs[i].Signature);
                }

                return builder.ToString();
            }
        }

        private sealed class AutoFitMeasurementPlan {
            internal AutoFitMeasurementPlan(IReadOnlyList<int> columns, List<AutoFitMeasurement> measurements) {
                Columns = columns;
                Measurements = measurements;
            }

            internal IReadOnlyList<int> Columns { get; }
            internal List<AutoFitMeasurement> Measurements { get; }
        }

        private sealed class AutoFitParallelState {
            internal AutoFitParallelState(int columnCount, AutoFitWidthMeasurer measurer) {
                Widths = new double[columnCount];
                Measurer = measurer;
            }

            internal double[] Widths { get; }
            internal AutoFitWidthMeasurer Measurer { get; }
        }
    }
}
