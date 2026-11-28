using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const int FilterNamespace = OfficeXmlNamespaces.SpreadsheetML;

        /// <summary>Returns the AutoFilter on the range, keeping its criteria when it already exists.</summary>
        internal ExcelAutoFilter EnsureAutoFilter(string range) {
            if (string.IsNullOrWhiteSpace(range)) throw new ArgumentNullException(nameof(range));
            if (_excelDocument.TryApplyDirectWorksheetAutoFilterMetadata(this, range)) return new ExcelAutoFilter(this, range);
            bool exists = Locking.ExecuteRead(_excelDocument.EnsureLock(), () => TryFindAutoFilter(range, out _, out _));
            return exists ? new ExcelAutoFilter(this, range) : AddAutoFilterCore(range);
        }

        private bool TryFindAutoFilter(string range, out OfficeXmlNode filter, out ExcelPartRef tablePart) {
            filter = WorksheetGridRoot.Child(FilterNamespace, "autoFilter");
            if (filter.Exists && AutoFilterRangesMatch(filter.Attribute("ref"), range)) {
                tablePart = default;
                return true;
            }

            foreach (ExcelPartRef part in ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Table)) {
                OfficeXmlNode table = part.Root;
                OfficeXmlNode candidate = table.Child(FilterNamespace, "autoFilter");
                if (candidate.Exists && (AutoFilterRangesMatch(table.Attribute("ref"), range)
                    || AutoFilterRangesMatch(candidate.Attribute("ref"), range))) {
                    filter = candidate;
                    tablePart = part;
                    return true;
                }
            }

            filter = default;
            tablePart = default;
            return false;
        }

        /// <summary>Creates a filter for the worksheet range or the table that occupies it.</summary>
        internal ExcelAutoFilter AddAutoFilterCore(string range, Dictionary<uint, IEnumerable<string>>? filterCriteria = null) {
            if (string.IsNullOrEmpty(range)) throw new ArgumentNullException(nameof(range));
            if (filterCriteria == null && _excelDocument.TryApplyDirectWorksheetAutoFilterMetadata(this, range)) {
                return new ExcelAutoFilter(this, range);
            }
            if (filterCriteria != null) MaterializeDeferredAutoFilterWorkbook();

            using var preserveDirectDataSet = _excelDocument.PreserveDirectDataSetSaveCandidateDuringDirtyMarks();
            if (filterCriteria == null) WriteLockWorksheetPreparationOnly(Apply);
            else WriteLock(() => { Apply(); });
            return new ExcelAutoFilter(this, range);

            bool Apply() {
                OfficeXmlNode worksheet = WorksheetGridRoot;
                OfficeXmlNode worksheetFilter = worksheet.Child(FilterNamespace, "autoFilter");
                foreach (ExcelPartRef part in ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Table)) {
                    OfficeXmlNode table = part.Root;
                    if (table.Attribute("ref") != range) continue;
                    OfficeXmlNode existing = table.Child(FilterNamespace, "autoFilter");
                    if (filterCriteria == null && worksheetFilter.IsNone && IsEmptyFilterForRange(existing, range)) {
                        _excelDocument.TryEnableDirectTableAutoFilterMetadata(this, range);
                        return false;
                    }
                    if (worksheetFilter.Attribute("ref") == range) worksheetFilter.Remove();
                    existing.Remove();
                    OfficeXmlNode filter = NewAutoFilter(table, range);
                    WriteInitialFilterCriteria(filter, filterCriteria);
                    InsertTableFilter(table, filter, prependWhenNoColumns: true);
                    DeferPartSave(part);
                    if (filterCriteria == null) _excelDocument.TryEnableDirectTableAutoFilterMetadata(this, range);
                    return true;
                }
                if (filterCriteria == null && IsEmptyFilterForRange(worksheetFilter, range)) return false;
                worksheetFilter.Remove();
                OfficeXmlNode newFilter = NewAutoFilter(worksheet, range);
                WriteInitialFilterCriteria(newFilter, filterCriteria);
                InsertWorksheetFilter(worksheet, newFilter);
                return true;
            }
        }

        private static bool IsEmptyFilterForRange(OfficeXmlNode filter, string range) =>
            filter.Attribute("ref") == range && filter.FirstChild.IsNone;

        private static void WriteInitialFilterCriteria(OfficeXmlNode filter, Dictionary<uint, IEnumerable<string>>? criteria) {
            if (criteria == null) return;
            foreach (var criterion in criteria) {
                OfficeXmlNode column = AppendFilterColumn(filter, criterion.Key);
                OfficeXmlNode values = column.Append(column.CreateElement(FilterNamespace, "filters"));
                foreach (string literal in criterion.Value) {
                    OfficeXmlNode value = values.Append(values.CreateElement(FilterNamespace, "filter"));
                    value.SetAttribute("val", literal ?? string.Empty);
                }
            }
        }

        private void MaterializeDeferredAutoFilterWorkbook() {
            if (!_excelDocument.IsMaterializingDeferredDataSetImport) _excelDocument.MaterializeDeferredDataSetImport();
        }

        /// <summary>Removes the worksheet or table AutoFilter that covers the range.</summary>
        internal bool RemoveAutoFilter(string range) {
            MaterializeDeferredAutoFilterWorkbook();
            bool removed = false;
            WriteLock(() => {
                if (!TryFindAutoFilter(range, out OfficeXmlNode filter, out ExcelPartRef tablePart)) return;
                filter.Remove();
                if (tablePart.Exists) DeferPartSave(tablePart);
                removed = true;
            });
            return removed;
        }

        /// <summary>Removes the criteria of one zero-based AutoFilter column offset.</summary>
        internal bool ClearAutoFilterColumn(string range, uint columnOffset) {
            MaterializeDeferredAutoFilterWorkbook();
            bool removed = false;
            WriteLock(() => {
                if (!TryFindAutoFilter(range, out OfficeXmlNode filter, out ExcelPartRef tablePart)) return;
                OfficeXmlNode column = FindFilterColumn(filter, columnOffset);
                if (column.IsNone) return;
                column.Remove();
                if (tablePart.Exists) DeferPartSave(tablePart);
                removed = true;
            });
            return removed;
        }

        /// <summary>Resolves a header in the first row of the AutoFilter range to its zero-based column offset.</summary>
        internal uint ResolveAutoFilterColumnOffset(string range, string header) {
            if (string.IsNullOrWhiteSpace(header)) throw new ArgumentNullException(nameof(header));
            var (r1, c1, _, c2) = ExcelA1.ParseRange(range);
            string wanted = ExcelHeaderNameHelper.NormalizeHeader(header, true);
            for (int column = c1; column <= c2; column++) {
                if (TryGetCellText(r1, column, out string text)
                    && string.Equals(ExcelHeaderNameHelper.NormalizeHeader(text, true), wanted, StringComparison.OrdinalIgnoreCase)) {
                    return (uint)(column - c1);
                }
            }

            throw new ArgumentException($"Header '{header}' was not found in the first row of AutoFilter range {range}.", nameof(header));
        }

        internal void ApplyAutoFilterValueCriteria(string range, uint columnId, IEnumerable<string> values) {
            MaterializeDeferredAutoFilterWorkbook();
            if (string.IsNullOrWhiteSpace(range)) throw new ArgumentNullException(nameof(range));
            ArgumentNullException.ThrowIfNull(values);
            range = ValidateAutoFilterColumnOffset(range, columnId);
            List<string> filterValues = BuildDistinctFilterValues(values);

            WriteLock(() => {
                OfficeXmlNode filter = GetOrReplaceAutoFilter(range, out ExcelPartRef tablePart);
                OfficeXmlNode existing = FindFilterColumn(filter, columnId);
                if (existing.Exists && FilterColumnMatchesValues(existing, filterValues)) return;
                existing.Remove();

                OfficeXmlNode column = AppendFilterColumn(filter, columnId);
                OfficeXmlNode valuesNode = column.Append(column.CreateElement(FilterNamespace, "filters"));
                foreach (string value in filterValues) {
                    if (value.Length == 0) valuesNode.SetBooleanAttribute("blank", true);
                    else valuesNode.Append(valuesNode.CreateElement(FilterNamespace, "filter")).SetAttribute("val", value);
                }
                if (tablePart.Exists) DeferPartSave(tablePart);
            });
        }

        private static List<string> BuildDistinctFilterValues(IEnumerable<string> values) {
            var result = new List<string>();
            HashSet<string>? seen = null;
            foreach (var value in values) {
                if (value == null) continue;
                seen ??= new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                if (seen.Add(value)) {
                    result.Add(value);
                }
            }

            return result;
        }

        private static bool FilterColumnMatchesValues(OfficeXmlNode column, IReadOnlyList<string> values) {
            OfficeXmlNode filters = column.Child(FilterNamespace, "filters");
            if (filters.IsNone || column.Child(FilterNamespace, "customFilters").Exists) return false;
            if (ReadLayoutBoolean(filters, "blank") != values.Contains(string.Empty)) return false;

            int index = 0;
            foreach (OfficeXmlNode filter in filters.Children(FilterNamespace, "filter")) {
                while (index < values.Count && values[index].Length == 0) index++;
                if (index >= values.Count || !string.Equals(filter.Attribute("val"), values[index], StringComparison.Ordinal)) return false;
                index++;
            }

            while (index < values.Count && values[index].Length == 0) index++;
            return index == values.Count;
        }

        internal void ApplyAutoFilterCustomCriteria(
            string range,
            uint columnId,
            bool matchAll,
            IReadOnlyList<(FilterOperatorValues Operator, string Value)> conditions) {
            MaterializeDeferredAutoFilterWorkbook();
            if (string.IsNullOrWhiteSpace(range)) throw new ArgumentNullException(nameof(range));
            if (conditions == null || conditions.Count == 0) throw new ArgumentException("At least one condition is required.", nameof(conditions));
            ReplaceAutoFilterCriteria(range, columnId, column => {
                OfficeXmlNode conditionsNode = column.Append(column.CreateElement(FilterNamespace, "customFilters"));
                conditionsNode.SetBooleanAttribute("and", matchAll);
                foreach ((FilterOperatorValues filterOperator, string value) in conditions) {
                    OfficeXmlNode condition = conditionsNode.Append(conditionsNode.CreateElement(FilterNamespace, "customFilter"));
                    condition.SetAttribute("operator", ((IEnumValue)filterOperator).Value);
                    condition.SetAttribute("val", value);
                }
            });
        }

        internal void ApplyAutoFilterBlankCriteria(string range, uint columnId) {
            MaterializeDeferredAutoFilterWorkbook();
            if (string.IsNullOrWhiteSpace(range)) throw new ArgumentNullException(nameof(range));
            ReplaceAutoFilterCriteria(range, columnId, column =>
                column.Append(column.CreateElement(FilterNamespace, "filters")).SetBooleanAttribute("blank", true));
        }

        internal void ApplyAutoFilterTop10Criteria(string range, uint columnId, ushort value, bool isTop, bool isPercent) {
            MaterializeDeferredAutoFilterWorkbook();
            if (string.IsNullOrWhiteSpace(range)) throw new ArgumentNullException(nameof(range));
            ushort maximumValue = isPercent ? (ushort)100 : (ushort)500;
            if (value < 1 || value > maximumValue) {
                throw new ArgumentOutOfRangeException(nameof(value), $"Top10 AutoFilter values must be between 1 and {maximumValue}.");
            }
            ReplaceAutoFilterCriteria(range, columnId, column => {
                OfficeXmlNode criterion = column.Append(column.CreateElement(FilterNamespace, "top10"));
                criterion.SetBooleanAttribute("top", isTop);
                criterion.SetBooleanAttribute("percent", isPercent);
                criterion.SetDoubleAttribute("val", value);
            });
        }

        private void ReplaceAutoFilterCriteria(string range, uint columnId, Action<OfficeXmlNode> write) {
            range = ValidateAutoFilterColumnOffset(range, columnId);
            WriteLock(() => {
                OfficeXmlNode filter = GetOrReplaceAutoFilter(range, out ExcelPartRef tablePart);
                FindFilterColumn(filter, columnId).Remove();
                write(AppendFilterColumn(filter, columnId));
                if (tablePart.Exists) DeferPartSave(tablePart);
            });
        }

        private static OfficeXmlNode FindFilterColumn(OfficeXmlNode filter, uint columnId) {
            foreach (OfficeXmlNode column in filter.Children(FilterNamespace, "filterColumn")) {
                if (ReadLayoutUInt32(column, "colId") == columnId) return column;
            }
            return default;
        }

        private static OfficeXmlNode AppendFilterColumn(OfficeXmlNode filter, uint columnId) {
            OfficeXmlNode column = filter.CreateElement(FilterNamespace, "filterColumn");
            column.SetUInt32Attribute("colId", columnId);
            foreach (OfficeXmlNode child in filter.Children()) {
                if (child.Is(FilterNamespace, "sortState") || child.Is(FilterNamespace, "extLst")
                    || child.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) {
                    return filter.InsertBefore(column, child);
                }
            }
            return filter.Append(column);
        }

        private OfficeXmlNode GetOrReplaceAutoFilter(string range, out ExcelPartRef tablePart) {
            tablePart = default;
            string? filterRange = null;
            OfficeXmlNode table = default;
            foreach (ExcelPartRef part in ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Table)) {
                OfficeXmlNode candidate = part.Root;
                if (!TryGetTableAutoFilterRange(candidate, out string candidateFilterRange)
                    || !(AutoFilterRangesMatch(candidate.Attribute("ref"), range) || AutoFilterRangesMatch(candidateFilterRange, range))) continue;
                if (tablePart.Exists) throw new InvalidDataException("Multiple table AutoFilters own the requested range.");
                tablePart = part;
                table = candidate;
                filterRange = candidateFilterRange;
            }

            OfficeXmlNode worksheet = WorksheetGridRoot;
            OfficeXmlNode worksheetFilter = worksheet.Child(FilterNamespace, "autoFilter");
            if (table.Exists) {
                if (AutoFilterRangesOverlap(worksheetFilter.Attribute("ref"), table.Attribute("ref"))) worksheetFilter.Remove();
                OfficeXmlNode filter = table.Child(FilterNamespace, "autoFilter");
                if (filter.IsNone) {
                    filter = NewAutoFilter(table, filterRange!);
                    InsertTableFilter(table, filter, prependWhenNoColumns: false);
                } else {
                    filter.SetAttribute("ref", filterRange);
                }
                return filter;
            }
            if (AutoFilterRangesMatch(worksheetFilter.Attribute("ref"), range)) return worksheetFilter;
            worksheetFilter.Remove();
            OfficeXmlNode created = NewAutoFilter(worksheet, range);
            InsertWorksheetFilter(worksheet, created);
            return created;
        }

        private static OfficeXmlNode NewAutoFilter(OfficeXmlNode owner, string range) {
            OfficeXmlNode filter = owner.CreateElement(FilterNamespace, "autoFilter");
            filter.SetAttribute("ref", range);
            return filter;
        }

        private static void InsertTableFilter(OfficeXmlNode table, OfficeXmlNode filter, bool prependWhenNoColumns) {
            OfficeXmlNode columns = table.Child(FilterNamespace, "tableColumns");
            OfficeXmlNode boundary = columns.Exists ? columns : prependWhenNoColumns ? table.FirstChild : table.LastChild;
            table.InsertBefore(filter, columns.Exists || prependWhenNoColumns || boundary.Is(FilterNamespace, "extLst") ? boundary : default);
        }

        private static void InsertWorksheetFilter(OfficeXmlNode worksheet, OfficeXmlNode filter) {
            OfficeXmlNode sheetData = worksheet.Child(FilterNamespace, "sheetData");
            if (sheetData.Exists) {
                OfficeXmlNode formatting = worksheet.Child(FilterNamespace, "conditionalFormatting");
                worksheet.InsertBefore(filter, formatting.Exists ? formatting : sheetData.NextSibling);
            } else {
                OfficeXmlNode last = worksheet.LastChild;
                worksheet.InsertBefore(filter, last.Is(FilterNamespace, "extLst") ? last : default);
            }
        }

        private static bool AutoFilterRangesMatch(string? existingRange, string requestedRange) {
            if (!ExcelReference.TryParse(existingRange, out ExcelReference? existing)
                || !ExcelReference.TryParse(requestedRange, out ExcelReference? requested)
                || existing!.IsQualified
                || requested!.IsQualified) {
                return false;
            }
            existing.GetBounds(out int existingR1, out int existingC1, out int existingR2, out int existingC2);
            requested.GetBounds(out int requestedR1, out int requestedC1, out int requestedR2, out int requestedC2);
            return existingR1 == requestedR1
                && existingC1 == requestedC1
                && existingR2 == requestedR2
                && existingC2 == requestedC2;
        }

        private static bool AutoFilterRangesOverlap(string? firstRange, string? secondRange) {
            if (!ExcelReference.TryParse(firstRange, out ExcelReference? first)
                || !ExcelReference.TryParse(secondRange, out ExcelReference? second)
                || first!.IsQualified
                || second!.IsQualified) {
                return false;
            }
            first.GetBounds(out int firstR1, out int firstC1, out int firstR2, out int firstC2);
            second.GetBounds(out int secondR1, out int secondC1, out int secondR2, out int secondC2);
            return firstR1 <= secondR2
                && firstR2 >= secondR1
                && firstC1 <= secondC2
                && firstC2 >= secondC1;
        }

        private static bool TryGetTableAutoFilterRange(OfficeXmlNode table, out string range) {
            range = string.Empty;
            if (ReadLayoutUInt32(table, "headerRowCount") == 0U
                || !ExcelA1.TryParseRange(table.Attribute("ref") ?? string.Empty, out int r1, out int c1, out int r2, out int c2)) {
                return false;
            }
            int totalsRows = ReadLayoutBoolean(table, "totalsRowShown")
                ? Math.Max(1, checked((int)(ReadLayoutUInt32(table, "totalsRowCount") ?? 1U)))
                : 0;
            int filterLastRow = r2 - totalsRows;
            if (filterLastRow < r1) return false;
            range = ExcelA1.CellReference(r1, c1) + ":" + ExcelA1.CellReference(filterLastRow, c2);
            return true;
        }

        private static string ValidateAutoFilterColumnOffset(string range, uint columnId) {
            ExcelReference reference = ExcelReference.Parse(range);
            if (reference.Kind != ExcelReferenceKind.Cell && reference.Kind != ExcelReferenceKind.Range) {
                throw new ArgumentException("AutoFilter ranges require a cell or rectangular range reference.", nameof(range));
            }
            if (reference.IsQualified) {
                throw new ArgumentException("Worksheet AutoFilter ranges must be local, unqualified references.", nameof(range));
            }
            reference.GetBounds(out int firstRow, out int firstColumn, out int lastRow, out int lastColumn);
            uint width = checked((uint)(lastColumn - firstColumn + 1));
            if (columnId >= width) throw new ArgumentOutOfRangeException(nameof(columnId), "AutoFilter column offset must be inside the filter range.");
            string firstCell = ExcelA1.CellReference(firstRow, firstColumn);
            return reference.Kind == ExcelReferenceKind.Cell
                ? firstCell
                : firstCell + ":" + ExcelA1.CellReference(lastRow, lastColumn);
        }

    }
}
