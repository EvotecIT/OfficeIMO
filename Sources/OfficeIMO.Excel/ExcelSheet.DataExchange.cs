#pragma warning disable RS0026 // The required range argument keeps the two ToDataTable overloads unambiguous.
using System.Data;
using System.Globalization;
using System.Text;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Reads the worksheet used range as a <see cref="DataTable"/>.
        /// </summary>
        public DataTable ToDataTable(bool headersInFirstRow = true, ExcelReaderOptions? options = null, ExcelExecutionMode? mode = null, CancellationToken cancellationToken = default) {
            ExcelReaderOptions effectiveOptions = options ?? new ExcelReaderOptions();
            using var linkedCancellation = CancellationTokenSource.CreateLinkedTokenSource(
                cancellationToken,
                effectiveOptions.CancellationToken);
            CancellationToken token = linkedCancellation.Token;
            using var reader = _excelDocument.CreateTabularReader(this, effectiveOptions.WithCancellationToken(token));
            var sheetReader = reader.GetSheet(Name);
            if (sheetReader.TryReadUsedRangeAsDataTable(headersInFirstRow, token) is { } table) return table;
            string a1Range = sheetReader.GetUsedRangeA1(token);
            return sheetReader.ReadRangeAsDataTable(a1Range, headersInFirstRow, mode, token);
        }

        /// <summary>
        /// Reads an A1 range as a <see cref="DataTable"/>.
        /// </summary>
        public DataTable ToDataTable(string a1Range, bool headersInFirstRow = true, ExcelReaderOptions? options = null, ExcelExecutionMode? mode = null, CancellationToken cancellationToken = default) {
            if (string.IsNullOrWhiteSpace(a1Range)) throw new ArgumentNullException(nameof(a1Range));
            ExcelReaderOptions effectiveOptions = options ?? new ExcelReaderOptions();
            using var linkedCancellation = CancellationTokenSource.CreateLinkedTokenSource(
                cancellationToken,
                effectiveOptions.CancellationToken);
            CancellationToken token = linkedCancellation.Token;
            using var reader = _excelDocument.CreateTabularReader(this, effectiveOptions.WithCancellationToken(token));
            return reader.GetSheet(Name).ReadRangeAsDataTable(a1Range, headersInFirstRow, mode, token);
        }

        /// <summary>
        /// Reads an Excel table as a <see cref="DataTable"/>.
        /// </summary>
        public DataTable TableToDataTable(string tableName, bool? headersInFirstRow = null, ExcelReaderOptions? options = null, ExcelExecutionMode? mode = null, CancellationToken cancellationToken = default) {
            if (string.IsNullOrWhiteSpace(tableName)) throw new ArgumentNullException(nameof(tableName));
            ExcelReaderOptions effectiveOptions = options ?? new ExcelReaderOptions();
            using var linkedCancellation = CancellationTokenSource.CreateLinkedTokenSource(
                cancellationToken,
                effectiveOptions.CancellationToken);
            CancellationToken token = linkedCancellation.Token;
            using var reader = _excelDocument.CreateTabularReader(null, effectiveOptions.WithCancellationToken(token));
            return reader.ReadTableAsDataTable(tableName, headersInFirstRow, mode, token);
        }
    }
}
