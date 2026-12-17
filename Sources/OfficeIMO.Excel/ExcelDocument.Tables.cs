using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>
        /// Returns all Excel tables defined in the workbook.
        /// </summary>
        public IReadOnlyList<ExcelTableInfo> GetTables() =>
            TryGetDeferredTables(null, out List<ExcelTableInfo> deferred) ? deferred : GetTables(default);

        /// <summary>
        /// Describes the table of a pending direct table on <paramref name="sheet"/> as loading its rows would leave it,
        /// so reading table metadata does not load the rows into the worksheet.
        /// </summary>
        internal bool TryGetDirectTabularSaveCandidateTable(ExcelSheet sheet, ExcelPartRef worksheetPart, out ExcelTableInfo? table) {
            table = null;
            var candidate = _directDataSetSaveCandidate;
            if (!ReferenceEquals(sheet.Document, this)
                || candidate == null
                || !candidate.IsValid
                || !candidate.IsDeferred
                || candidate.Model.Sheets.Count != 1) {
                return false;
            }

            var sheetModel = candidate.Model.Sheets[0];
            if (!sheetModel.HasTable
                || string.IsNullOrWhiteSpace(sheetModel.TableName)
                || string.IsNullOrWhiteSpace(sheetModel.Range)
                || !string.Equals(sheetModel.SheetName, sheet.Name, StringComparison.Ordinal)) {
                return false;
            }

            // The worksheet may already hold this table's part; any other table needs the full listing.
            foreach (ExcelPartRef tablePart in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                if (!string.Equals(tablePart.Root.Attribute("name"), sheetModel.TableName, StringComparison.OrdinalIgnoreCase)) {
                    return false;
                }
            }

            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            int sheetIndex = -1;
            int index = 0;
            OfficeXmlNode sheets = ExcelPartRef.Workbook(this).Root.Child(spreadsheet, "sheets");
            foreach (OfficeXmlNode entry in sheets.Children(spreadsheet, "sheet")) {
                if (string.Equals(entry.Attribute("name"), sheetModel.SheetName, StringComparison.OrdinalIgnoreCase)) {
                    sheetIndex = index;
                    break;
                }
                index++;
            }

            var columns = new List<ExcelTableColumnInfo>(sheetModel.Table.ColumnCount);
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < sheetModel.Table.ColumnCount; i++) {
                string name = sheetModel.Table.GetColumnName(i);
                if (string.IsNullOrWhiteSpace(name) || !names.Add(name)) {
                    return false;
                }

                columns.Add(new ExcelTableColumnInfo(i + 1, name));
            }

            table = new ExcelTableInfo(
                sheetModel.TableName!,
                sheetModel.TableName!,
                sheetModel.Range,
                sheetModel.SheetName,
                sheetIndex,
                sheetModel.TableStyle == ExcelTableStyle.None ? null : sheetModel.TableStyle.ToString(),
                sheetModel.IncludeHeaderRow,
                totalsRowShown: false,
                hasAutoFilter: sheetModel.IncludeAutoFilter && sheetModel.IncludeHeaderRow,
                sheetModel.ShowFirstColumn,
                sheetModel.ShowLastColumn,
                sheetModel.ShowRowStripes,
                sheetModel.ShowColumnStripes,
                columns);
            return true;
        }

        internal IReadOnlyList<ExcelTableInfo> GetTables(ExcelPartRef selectedWorksheet) {
            return ExecuteReadAfterMaterializing(() => {
                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                ExcelPartRef workbookPart = ExcelPartRef.WorkbookIfPresent(this);
                if (workbookPart.IsNone) return new List<ExcelTableInfo>();
                if (TryReadTableCatalog(workbookPart, selectedWorksheet) is { } cached) return cached;

                var result = new List<ExcelTableInfo>();
                OfficeXmlNode workbook = workbookPart.Root;
                if (workbook.IsNone) throw new InvalidOperationException("Workbook is missing.");
                OfficeXmlNode sheets = workbook.Child(spreadsheet, "sheets");
                if (selectedWorksheet.Exists) {
                    bool attached = false;
                    foreach ((string id, ExcelPartRef worksheet) in workbookPart.Parts) {
                        if (worksheet.Kind == ExcelPartKind.Worksheet && worksheet == selectedWorksheet) {
                            attached = true;
                            (string name, int sheetIndex) = ReadTableSheetInfo(sheets, id);
                            AppendTableInfos(worksheet, name, sheetIndex, result);
                        }
                    }
                    if (!attached) {
                        throw new InvalidOperationException(
                            "The worksheet is no longer part of the current workbook package. Obtain a current worksheet from ExcelDocument.Sheets before inspecting or exporting it.");
                    }
                    RememberTableCatalog(workbookPart, selectedWorksheet, result);
                    return result;
                }

                var sheetLookup = new Dictionary<string, (string Name, int Index)>(StringComparer.OrdinalIgnoreCase);
                int index = 0;
                foreach (OfficeXmlNode sheet in sheets.Children(spreadsheet, "sheet")) {
                    string? id = sheet.Attribute(OfficeXmlNamespaces.Relationships, "id");
                    string? name = sheet.Attribute("name");
                    if (!string.IsNullOrWhiteSpace(id) && !string.IsNullOrWhiteSpace(name)) sheetLookup[id!] = (name!, index);
                    index++;
                }

                foreach ((string id, ExcelPartRef worksheet) in workbookPart.Parts) {
                    if (worksheet.Kind != ExcelPartKind.Worksheet) continue;
                    sheetLookup.TryGetValue(id, out var sheetInfo);
                    AppendTableInfos(worksheet, sheetInfo.Name ?? string.Empty, sheetInfo.Name == null ? -1 : sheetInfo.Index, result);
                }

                RememberTableCatalog(workbookPart, selectedWorksheet, result);
                return result;
            });
        }

        private static (string Name, int Index) ReadTableSheetInfo(OfficeXmlNode sheets, string id) {
            string name = string.Empty;
            int index = -1;
            int childIndex = 0;
            foreach (OfficeXmlNode sheet in sheets.Children(OfficeXmlNamespaces.SpreadsheetML, "sheet")) {
                if (string.Equals(sheet.Attribute(OfficeXmlNamespaces.Relationships, "id"), id, StringComparison.OrdinalIgnoreCase)
                    && sheet.Attribute("name") is string sheetName && !string.IsNullOrWhiteSpace(sheetName)) {
                    name = sheetName;
                    index = childIndex;
                }
                childIndex++;
            }
            return (name, index);
        }

        private static void AppendTableInfos(ExcelPartRef worksheet, string sheetName, int sheetIndex, List<ExcelTableInfo> result) {
            foreach (ExcelPartRef tablePart in worksheet.PartsOfKind(ExcelPartKind.Table)) {
                OfficeXmlNode table = tablePart.Root;
                if (table.Exists) result.Add(ReadTableInfo(table, sheetName, sheetIndex));
            }
        }

        internal static ExcelTableInfo ReadTableInfo(OfficeXmlNode table, string sheetName, int sheetIndex) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            List<OfficeXmlAttribute> attributes = table.Attributes();
            string? displayName = Attribute("displayName");
            string name = Attribute("name") ?? displayName ?? string.Empty;
            string range = Attribute("ref") ?? string.Empty;
            bool hasHeaderRow = (TableCount("headerRowCount") ?? 1U) > 0U;
            bool hasTotals = (TableCount("totalsRowCount") ?? 0U) > 0U;
            var columns = new List<ExcelTableColumnInfo>();
            foreach (OfficeXmlNode column in table.Child(spreadsheet, "tableColumns").Children(spreadsheet, "tableColumn")) {
                attributes.Clear();
                column.CollectAttributes(attributes);
                string? totals = Attribute("totalsRowFunction");
                columns.Add(new ExcelTableColumnInfo(columns.Count + 1, Utilities.ExcelSanitizer.DecodeXString(Attribute("name") ?? string.Empty),
                    string.IsNullOrWhiteSpace(totals) ? null : totals, column.ChildText(spreadsheet, "calculatedColumnFormula")));
            }

            attributes.Clear();
            table.Child(spreadsheet, "tableStyleInfo").CollectAttributes(attributes);
            return new ExcelTableInfo(name, displayName ?? name, range, sheetName, sheetIndex, Attribute("name"),
                hasHeaderRow, hasTotals, table.Child(spreadsheet, "autoFilter").Exists,
                StyleFlag("showFirstColumn"), StyleFlag("showLastColumn"), StyleFlag("showRowStripes"), StyleFlag("showColumnStripes"), columns);

            uint? TableCount(string attribute) => Attribute(attribute) is string value ? System.Xml.XmlConvert.ToUInt32(value) : null;
            bool StyleFlag(string attribute) => Attribute(attribute) is string value && System.Xml.XmlConvert.ToBoolean(value);
            string? Attribute(string localName) {
                foreach (OfficeXmlAttribute attribute in attributes) {
                    if (attribute.NamespaceUri.Length == 0 && attribute.LocalName == localName) return attribute.Value;
                }
                return null;
            }
        }
    }
}
