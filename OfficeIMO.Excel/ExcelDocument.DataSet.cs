using System.Data;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>
        /// Imports a <see cref="DataSet"/> into the workbook with one worksheet per source <see cref="DataTable"/>.
        /// </summary>
        /// <param name="dataSet">Source dataset.</param>
        /// <param name="createTables">Create an Excel table over each imported DataTable.</param>
        /// <param name="tableStyle">Excel table style to use when <paramref name="createTables"/> is true.</param>
        /// <param name="includeHeaders">Write source column names as the first row.</param>
        /// <param name="includeAutoFilter">Include table AutoFilter dropdowns when creating tables.</param>
        /// <param name="autoFit">Auto-fit imported columns after each sheet is created.</param>
        /// <param name="mode">Optional execution mode override for DataTable writes.</param>
        /// <param name="ct">Cancellation token.</param>
        /// <returns>Import results describing the created worksheets and ranges.</returns>
        public IReadOnlyList<ExcelDataSetImportResult> InsertDataSet(
            DataSet dataSet,
            bool createTables = true,
            ExcelTableStyle tableStyle = ExcelTableStyle.TableStyleMedium2,
            bool includeHeaders = true,
            bool includeAutoFilter = true,
            bool autoFit = false,
            ExcelExecutionMode? mode = null,
            CancellationToken ct = default) {
            ArgumentNullException.ThrowIfNull(dataSet);

            if (!_materializingDeferredDataSetImport) {
                MaterializeDeferredDataSetImport(ct);
            }

            if (CanDeferDirectDataSetImport(dataSet, createTables, includeHeaders, autoFit)
                && TryRegisterDeferredDirectDataSetImport(dataSet, createTables, tableStyle, includeHeaders, includeAutoFilter, autoFit, ct, out var deferredResults)) {
                return deferredResults;
            }

            var results = new List<ExcelDataSetImportResult>();
            bool canRegisterDirectSaveCandidate = CanRegisterDirectDataSetSaveCandidate(dataSet, createTables, includeHeaders, autoFit);
            int tableIndex = 1;
            foreach (DataTable table in dataSet.Tables) {
                ct.ThrowIfCancellationRequested();

                string requestedSheetName = string.IsNullOrWhiteSpace(table.TableName)
                    ? "Table" + tableIndex.ToString(System.Globalization.CultureInfo.InvariantCulture)
                    : table.TableName;
                ExcelSheet sheet = AddSheet(requestedSheetName, ExcelSheetNameValidationMode.Sanitize);
                string? requestedTableName = createTables ? requestedSheetName : null;
                string? actualTableName = null;
                string range;
                if (createTables) {
                    if (DataTableWritesCells(table, includeHeaders)) {
                        range = sheet.InsertDataTableAsTable(
                            table,
                            includeHeaders: includeHeaders,
                            tableName: requestedTableName,
                            style: tableStyle,
                            includeAutoFilter: includeAutoFilter,
                            mode: mode,
                            ct: ct);
                        actualTableName = GetImportedTableName(sheet);
                    } else {
                        range = string.Empty;
                    }
                } else {
                    sheet.InsertDataTable(table, includeHeaders: includeHeaders, mode: mode, ct: ct);
                    range = BuildImportedRange(table.Rows.Count, table.Columns.Count, includeHeaders);
                }

                if (autoFit && table.Columns.Count > 0) {
                    sheet.AutoFitColumnsFor(Enumerable.Range(1, table.Columns.Count));
                }

                results.Add(new ExcelDataSetImportResult(sheet.Name, actualTableName, range, table.Rows.Count, table.Columns.Count));
                tableIndex++;
            }

            if (canRegisterDirectSaveCandidate) {
                RegisterDirectDataSetSaveCandidate(dataSet, createTables, tableStyle, includeHeaders, includeAutoFilter, autoFit, results);
            }

            return results;
        }

        private bool CanRegisterDirectDataSetSaveCandidate(DataSet dataSet, bool createTables, bool includeHeaders, bool autoFit) {
            return dataSet.Tables.Count > 0
                && !_packagePropertiesDirty
                && !HasWorkbookContentOutsideDirectDataSetImport(allowSheets: false);
        }

        private bool CanDeferDirectDataSetImport(DataSet dataSet, bool createTables, bool includeHeaders, bool autoFit) {
            return CanRegisterDirectDataSetSaveCandidate(dataSet, createTables, includeHeaders, autoFit)
                && !_materializingDeferredDataSetImport;
        }

        private bool HasWorkbookContentOutsideDirectDataSetImport(bool allowSheets) {
            // The direct DataSet candidate records its pending rows separately from the editable package.
            // Open the workbook model before installing this candidate so the owned package writer cannot bypass it.
            OfficeXmlNode workbook = ExcelPartRef.Workbook(this).Root;
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode child in workbook.Children()) {
                if (child.Is(spreadsheet, "bookViews") && IsNeutralWorkbookViews(child)) continue;
                if (child.Is(spreadsheet, "workbookPr") && HasOnlyDateSystemWorkbookProperties(child)) continue;
                if (child.Is(spreadsheet, "sheets")) {
                    if (!allowSheets && child.Child(spreadsheet, "sheet").Exists) return true;
                    continue;
                }
                return true;
            }
            return false;
        }

        internal static bool HasOnlyDateSystemWorkbookProperties(object properties) =>
            HasOnlyDateSystemWorkbookProperties(OfficeXmlNode.FromSdk(properties));

        internal static bool HasOnlyDateSystemWorkbookProperties(OfficeXmlNode properties) =>
            properties.FirstChild.IsNone && properties.Attributes().All(attribute =>
                attribute.LocalName == "date1904" && attribute.NamespaceUri.Length == 0);

        private static string? GetImportedTableName(ExcelSheet sheet) => ExcelPartRef.Worksheet(sheet)
            .PartsOfKind(ExcelPartKind.Table)
            .Select(part => part.Root.Attribute("name") ?? part.Root.Attribute("displayName"))
            .FirstOrDefault(name => !string.IsNullOrWhiteSpace(name));

        private static bool DataTableWritesCells(DataTable table, bool includeHeaders) {
            return table.Columns.Count > 0 && (includeHeaders || table.Rows.Count > 0);
        }

        private static string BuildImportedRange(int rowCount, int columnCount, bool includeHeaders) {
            if (columnCount == 0) {
                return string.Empty;
            }

            int rows = rowCount + (includeHeaders ? 1 : 0);
            if (rows == 0) {
                return string.Empty;
            }

            return ExcelA1.CellReference(1, 1) + ":" + ExcelA1.CellReference(rows, columnCount);
        }
    }
}
