using System.Data;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Reports;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal ExcelDashboardResult AddDashboardCore(DataTable data, ExcelDashboardOptions? options) {
            ArgumentNullException.ThrowIfNull(data);
            var opts = options ?? new ExcelDashboardOptions();
            if (data.Columns.Count == 0) throw new ArgumentException("Dashboard data must contain at least one column.", nameof(data));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(opts.TableRow, nameof(ExcelDashboardOptions.TableRow));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(opts.TableColumn, nameof(ExcelDashboardOptions.TableColumn));
            ValidateDashboardLayout(opts, data);

            WriteDashboardHeader(opts);

            string? tableName = string.IsNullOrWhiteSpace(opts.TableName)
                ? (string.IsNullOrWhiteSpace(data.TableName) ? null : data.TableName)
                : opts.TableName;
            string tableRange = InsertDataTableAsTable(
                data,
                startRow: opts.TableRow,
                startColumn: opts.TableColumn,
                includeHeaderRow: true,
                tableName: tableName,
                style: opts.TableStyle,
                includeAutoFilter: opts.IncludeAutoFilter);
            string? actualTableName = ResolveTableNameByRange(tableRange) ?? tableName;

            if (opts.AutoFit) {
                AutoFitColumnsFor(Enumerable.Range(opts.TableColumn, data.Columns.Count));
            }

            ExcelChart? chart = null;
            if (opts.IncludeChart) {
                int chartRow = opts.ChartRow ?? opts.TableRow;
                int chartColumn = opts.ChartColumn ?? opts.TableColumn + data.Columns.Count + 2;
                chart = this.AddDashboardChart(new ExcelDashboardChartOptions {
                    Preset = opts.ChartPreset,
                    Range = tableRange,
                    Row = chartRow,
                    Column = chartColumn,
                    Title = string.IsNullOrWhiteSpace(opts.ChartTitle) ? opts.Title : opts.ChartTitle,
                    HasHeaders = true
                });
            }

            return new ExcelDashboardResult(tableRange, actualTableName, chart);
        }

        private string? ResolveTableNameByRange(string tableRange) {
            if (string.IsNullOrWhiteSpace(tableRange)) {
                return null;
            }

            foreach (ExcelPartRef part in WorksheetMetadataPart.PartsOfKind(ExcelPartKind.Table)) {
                OfficeXmlNode table = part.Root;
                if (!table.Is(OfficeXmlNamespaces.SpreadsheetML, "table")) continue;
                if (string.Equals(table.Attribute("ref"), tableRange, StringComparison.OrdinalIgnoreCase)) {
                    return table.Attribute("name") ?? table.Attribute("displayName");
                }
            }

            return null;
        }

        private void WriteDashboardHeader(ExcelDashboardOptions options) {
            if (!string.IsNullOrWhiteSpace(options.Title)) {
                CellValue(1, 1, options.Title!);
                CellBold(1, 1, true);
            }

            if (!string.IsNullOrWhiteSpace(options.Subtitle)) {
                CellValue(2, 1, options.Subtitle!);
            }
        }

        private static void ValidateDashboardLayout(ExcelDashboardOptions options, DataTable data) {
            int headerLastRow = 0;
            if (!string.IsNullOrWhiteSpace(options.Title)) {
                headerLastRow = 1;
            }

            if (!string.IsNullOrWhiteSpace(options.Subtitle)) {
                headerLastRow = 2;
            }

            if (headerLastRow > 0 && options.TableRow <= headerLastRow) {
                throw new ArgumentException("Dashboard table row overlaps the configured title or subtitle rows.", nameof(options));
            }

            long tableLastRow = (long)options.TableRow + data.Rows.Count;
            long tableLastColumn = (long)options.TableColumn + data.Columns.Count - 1L;
            if (tableLastRow > ExcelA1.MaxRows || tableLastColumn > ExcelA1.MaxColumns) {
                throw new ArgumentException("Dashboard table exceeds Excel worksheet bounds.", nameof(options));
            }

            if (options.IncludeChart) {
                int chartRow = options.ChartRow ?? options.TableRow;
                int chartColumn = options.ChartColumn ?? options.TableColumn + data.Columns.Count + 2;
                if (chartRow <= 0 || chartRow > ExcelA1.MaxRows || chartColumn <= 0 || chartColumn > ExcelA1.MaxColumns) {
                    throw new ArgumentOutOfRangeException(nameof(options), "Dashboard chart anchor exceeds Excel worksheet bounds.");
                }
            }
        }
    }
}
