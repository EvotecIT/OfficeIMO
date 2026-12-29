using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Collections.Concurrent;
using System.Globalization;
using System.Xml;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private double CalculateColumnWidth(int columnIndex) {
            return CalculateColumnWidths([columnIndex], CancellationToken.None)[0];
        }

        private const double MaxExcelColumnWidth = 255.0;

        /// <summary>
        /// Returns the stored width, padding included, of a column that keeps the worksheet's default width.
        /// </summary>
        /// <remarks>
        /// Excel reads a <c>col</c> element without <c>width</c> as a zero-width, hidden column, and the XLSB and XLS
        /// writers carry that width into their column records. A column created only to carry a style, an outline
        /// level or visibility therefore states the default width explicitly, without <c>customWidth</c>.
        /// </remarks>
        internal double GetDefaultStoredColumnWidth() {
            OfficeXmlNode format = WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "sheetFormatPr");
            if (ReadLayoutDouble(format, "defaultColWidth") is double configured && configured > 0D) {
                return configured;
            }

            // The width needs no cells, so typed cells stay in their buffer.
            double digit = ExcelPartRef.GetMaximumDigitWidth(ExcelPartRef.WorksheetForMetadata(this));
            double baseWidth = ReadLayoutUInt32(format, "baseColWidth") is uint stored && stored > 0U ? stored : 8D;
            double rounded = Math.Ceiling((baseWidth * digit + 5D) / 8D) * 8D;
            int pixels = Math.Max(1, (int)Math.Min(int.MaxValue, rounded));
            // XLSB and XLS store at most 255 characters; a large base width must not produce a width they cannot write.
            return Math.Min(OfficeIMO.Excel.Utilities.ExcelColumnGeometry.ToStoredWidth(pixels, digit), MaxExcelColumnWidth);
        }

        /// <summary>
        /// Applies a change to the worksheet default width and moves the columns this library created with the
        /// previous default, such as those created for visibility or outline levels, to the new default. A column
        /// whose width was changed since the library set it, or that is custom or best fit, keeps its width.
        /// </summary>
        private void ChangeDefaultColumnWidth(Action change) {
            change();
            OfficeXmlNode columns = WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "cols");
            if (columns.IsNone) return;

            double current = GetDefaultStoredColumnWidth();
            foreach (OfficeXmlNode column in columns.Children(OfficeXmlNamespaces.SpreadsheetML, "col")) {
                if (TryGetAssignedDefaultWidth(column, out ExcelDocument.AssignedColumnWidth? assigned) && assigned!.Width != current) {
                    column.SetDoubleAttribute("width", current);
                    assigned.Width = current;
                }
            }
        }

        /// <summary>Creates a single-column definition that keeps the worksheet's default width.</summary>
        private OfficeXmlNode CreateDefaultWidthColumn(OfficeXmlNode columns, uint columnIndex) {
            double width = GetDefaultStoredColumnWidth();
            OfficeXmlNode column = NewColumn(columns, columnIndex, columnIndex);
            column.SetDoubleAttribute("width", width);
            _excelDocument.AssignDefaultColumnWidth(column, width);
            return column;
        }

        private bool TryGetAssignedDefaultWidth(OfficeXmlNode column, out ExcelDocument.AssignedColumnWidth? assigned) =>
            _excelDocument.TryGetDefaultColumnWidth(column, out assigned)
            && !ReadLayoutBoolean(column, "customWidth") && column.Attribute("bestFit") == null
            && ReadLayoutDouble(column, "width") == assigned!.Width;

        private bool HasOnlyDefaultWidth(OfficeXmlNode column) =>
            column.Attribute("customWidth") == null && column.Attribute("bestFit") == null
            && (column.Attribute("width") == null || TryGetAssignedDefaultWidth(column, out _));

        private static double NormalizeColumnWidth(double width) {
            if (double.IsNaN(width) || double.IsInfinity(width)) {
                return 0;
            }

            if (width <= 0) {
                return 0;
            }

            return Math.Min(width, MaxExcelColumnWidth);
        }

        private OfficeXmlNode GetWorksheetColumns(bool insertAtStart = true) {
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            OfficeXmlNode columns = worksheet.Child(OfficeXmlNamespaces.SpreadsheetML, "cols");
            if (columns.Exists) return columns;

            OfficeXmlNode first = insertAtStart
                ? worksheet.FirstChild
                : worksheet.Child(OfficeXmlNamespaces.SpreadsheetML, "sheetData");
            if (first.IsNone) first = worksheet.Child(OfficeXmlNamespaces.SpreadsheetML, "extLst");
            return worksheet.InsertBefore(worksheet.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "cols"), first);
        }

        private void SetColumnWidthCore(int columnIndex, double width) {
            OfficeXmlNode columns = GetWorksheetColumns();
            SetColumnWidthCore(columns, columnIndex, width);
            FinishColumnWidths(columns);
        }

        private OfficeXmlNode SetColumnWidthsCore(IReadOnlyList<int> columnIndexes, double[] widths, bool bestFit = true) =>
            SetColumnWidthsCore(GetWorksheetColumns(), columnIndexes, widths, bestFit);

        private static OfficeXmlNode SetColumnWidthsCore(OfficeXmlNode columns, IReadOnlyList<int> columnIndexes, double[] widths, bool bestFit = true) {
            if (columns.Child(OfficeXmlNamespaces.SpreadsheetML, "col").IsNone && AreColumnIndexesIncreasing(columnIndexes)) {
                OfficeXmlNode last = columns.LastChild;
                OfficeXmlNode terminalExtension = last.Is(OfficeXmlNamespaces.SpreadsheetML, "extLst") ? last : default;
                OfficeXmlNode prototype = columns.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "col");
                for (int i = 0; i < columnIndexes.Count; i++) {
                    double width = NormalizeColumnWidth(widths[i]);
                    if (width <= 0D) continue;
                    string? index = OfficeXmlViewValues.Format((uint)columnIndexes[i]);
                    OfficeXmlNode column = prototype.Clone();
                    column.SetAttribute("min", index);
                    column.SetAttribute("max", index);
                    column.SetDoubleAttribute("width", width);
                    column.SetBooleanAttribute("customWidth", true);
                    if (bestFit) column.SetBooleanAttribute("bestFit", true);
                    columns.InsertBefore(column, terminalExtension);
                }
                if (columns.Parent.Exists && columns.FirstChild.IsNone) columns.Remove();
                return columns;
            }

            // AutoFit ordinarily creates individual columns. Index them once rather than searching a growing list.
            var individualColumns = new Dictionary<uint, OfficeXmlNode>();
            bool allIndividual = true;
            foreach (OfficeXmlNode column in columns.Children(OfficeXmlNamespaces.SpreadsheetML, "col")) {
                uint? min = ReadLayoutUInt32(column, "min");
                if (min == null || ReadLayoutUInt32(column, "max") != min || individualColumns.ContainsKey(min.Value)) {
                    allIndividual = false;
                    break;
                }
                individualColumns.Add(min.Value, column);
            }

            for (int i = 0; i < columnIndexes.Count; i++) {
                if (allIndividual) {
                    uint index = (uint)columnIndexes[i];
                    individualColumns.TryGetValue(index, out OfficeXmlNode column);
                    SetColumnWidthValue(columns, index, widths[i], column, bestFit);
                } else {
                    SetColumnWidthCore(columns, columnIndexes[i], widths[i], bestFit);
                }
            }

            FinishColumnWidths(columns);
            return default;
        }

        private static bool AreColumnIndexesIncreasing(IReadOnlyList<int> indexes) {
            for (int i = 1; i < indexes.Count; i++) {
                if ((uint)indexes[i] <= (uint)indexes[i - 1]) return false;
            }
            return true;
        }

        private static void FinishColumnWidths(OfficeXmlNode columns) {
            if (columns.Child(OfficeXmlNamespaces.SpreadsheetML, "col").Exists) {
                ReorderColumns(columns);
            } else if (columns.Parent.Exists && columns.FirstChild.IsNone) {
                columns.Remove();
            }
        }

        private static OfficeXmlNode FindColumn(OfficeXmlNode columns, uint index) {
            foreach (OfficeXmlNode column in columns.Children(OfficeXmlNamespaces.SpreadsheetML, "col")) {
                if (ReadLayoutUInt32(column, "min") is uint min && min <= index
                    && ReadLayoutUInt32(column, "max") is uint max && max >= index) return column;
            }
            return default;
        }

        private static void SetColumnWidthCore(OfficeXmlNode columns, int columnIndex, double width, bool bestFit = true) {
            uint index = (uint)columnIndex;
            OfficeXmlNode column = FindColumn(columns, index);
            if (column.Exists) column = SplitColumn(columns, column, index);
            SetColumnWidthValue(columns, index, width, column, bestFit);
        }

        private static void SetColumnWidthValue(OfficeXmlNode columns, uint columnIndex, double width, OfficeXmlNode column, bool bestFit = true) {
            width = NormalizeColumnWidth(width);
            if (width > 0) {
                if (column.IsNone) column = AppendColumn(columns, NewColumn(columns, columnIndex, columnIndex));
                column.SetDoubleAttribute("width", width);
                column.SetBooleanAttribute("customWidth", true);
                column.SetBooleanAttribute("bestFit", bestFit ? true : (bool?)null);
            } else if (column.Exists) {
                column.Remove();
            }
        }

        private static OfficeXmlNode NewColumn(OfficeXmlNode columns, uint min, uint max) {
            OfficeXmlNode column = columns.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "col");
            column.SetUInt32Attribute("min", min);
            column.SetUInt32Attribute("max", max);
            return column;
        }

        private static OfficeXmlNode AppendColumn(OfficeXmlNode columns, OfficeXmlNode column) {
            OfficeXmlNode last = columns.LastChild;
            return columns.InsertBefore(column, last.Is(OfficeXmlNamespaces.SpreadsheetML, "extLst") ? last : default);
        }

        private static OfficeXmlNode SplitColumn(OfficeXmlNode columns, OfficeXmlNode column, uint index) {
            uint min = ReadLayoutUInt32(column, "min")!.Value;
            uint max = ReadLayoutUInt32(column, "max")!.Value;
            if (min == index && max == index) return column;
            column.Remove();

            if (min < index) AppendColumn(columns, CloneColumnRange(column, min, index - 1));
            OfficeXmlNode middle = AppendColumn(columns, CloneColumnRange(column, index, index));
            if (index < max) AppendColumn(columns, CloneColumnRange(column, index + 1, max));
            return middle;
        }

        private static OfficeXmlNode CloneColumnRange(OfficeXmlNode template, uint min, uint max) {
            OfficeXmlNode column = template.Clone();
            column.SetUInt32Attribute("min", min);
            column.SetUInt32Attribute("max", max);
            return column;
        }

        private static bool AreColumnsOrdered(OfficeXmlNode columns) {
            uint previousMax = 0;
            foreach (OfficeXmlNode column in columns.Children(OfficeXmlNamespaces.SpreadsheetML, "col")) {
                if (!(ReadLayoutUInt32(column, "min") > previousMax) || ReadLayoutUInt32(column, "max") is not uint max) return false;
                previousMax = max;
            }
            return true;
        }

        private static void ReorderColumns(OfficeXmlNode columns) {
            if (AreColumnsOrdered(columns)) return;
            var ordered = new List<(OfficeXmlNode Column, uint Min, uint? Max)>();
            foreach (OfficeXmlNode column in columns.Children(OfficeXmlNamespaces.SpreadsheetML, "col")) {
                ordered.Add((column, ReadLayoutUInt32(column, "min")!.Value, ReadLayoutUInt32(column, "max")));
            }
            var sorted = ordered.OrderBy(entry => entry.Min).ToArray();
            columns.RemoveChildren(OfficeXmlNamespaces.SpreadsheetML, "col");
            uint? previousMax = null;
            foreach ((OfficeXmlNode column, uint min, uint? max) in sorted) {
                if (previousMax.HasValue && min <= previousMax.Value) {
                    if (max!.Value <= previousMax.Value) continue;
                    column.SetUInt32Attribute("min", previousMax.Value + 1);
                }
                AppendColumn(columns, column);
                previousMax = max;
            }
        }

        /// <summary>
        /// Sets the width of the specified column.
        /// </summary>
        /// <param name="columnIndex">1-based column index.</param>
        /// <param name="width">The column width.</param>
        [PowerForge.Fluent.FluentMutator]
        internal void SetColumnWidth(int columnIndex, ExcelColumnWidth width) {
            double value = NormalizeColumnWidth(width.ToCharacters(this));
            if (_excelDocument.HasUnmaterializedDirectDataSetRows) {
                _excelDocument.MaterializeDeferredDataSetImport();
            }

            WriteLock(() => {
                OfficeXmlNode columns = GetWorksheetColumns();
                uint index = (uint)columnIndex;
                OfficeXmlNode column = FindColumn(columns, index);
                column = column.IsNone ? AppendColumn(columns, NewColumn(columns, index, index)) : SplitColumn(columns, column, index);
                column.SetDoubleAttribute("width", value > 0 ? value : (double?)null);
                column.SetBooleanAttribute("customWidth", value > 0);
                // The width is the caller's now, even when it equals the one this library gave.
                _excelDocument.DefaultWidthColumns.Remove(column);
                column.SetBooleanAttribute("bestFit", null);
                ReorderColumns(columns);
            });
        }

        /// <summary>
        /// Hides or shows the specified column.
        /// </summary>
        /// <param name="columnIndex">1-based column index.</param>
        /// <param name="hidden">True to hide the column; false to show it.</param>
        [PowerForge.Fluent.FluentMutator]
        internal void SetColumnHidden(int columnIndex, bool hidden) {
            _excelDocument.MaterializeDeferredDataSetImport();
            WriteLock(() => {
                OfficeXmlNode columns = GetWorksheetColumns();
                uint index = (uint)columnIndex;
                OfficeXmlNode column = FindColumn(columns, index);
                column = column.IsNone ? AppendColumn(columns, CreateDefaultWidthColumn(columns, index)) : SplitColumn(columns, column, index);
                column.SetBooleanAttribute("hidden", hidden ? true : (bool?)null);
                ReorderColumns(columns);
            });
        }
    }
}
