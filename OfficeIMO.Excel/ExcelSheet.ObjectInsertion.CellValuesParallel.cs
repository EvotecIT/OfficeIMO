using System.Collections.Concurrent;
using System.Data;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Reflection;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private class CellUpdate {
            public int Row { get; }
            public int Column { get; }
            public string Text { get; }
            public ExcelCellValueType DataType { get; }
            public bool IsSharedString { get; }

            public CellUpdate(int row, int column, string text, ExcelCellValueType dataType, bool isSharedString) {
                Row = row;
                Column = column;
                Text = text;
                DataType = dataType;
                IsSharedString = isSharedString;
            }
        }

        private CellUpdate PrepareCellUpdate(int row, int column, object value) {
            var dateTimeOffsetStrategy = _excelDocument.EffectiveDateTimeOffsetWriteStrategy;
            var (cellValue, dataType) = CoerceValueHelper.Coerce(
                value,
                static s => s,
                dateTimeOffsetStrategy,
                _excelDocument.DateSystem);

            bool isSharedString = dataType == ExcelCellValueType.SharedString;
            return new CellUpdate(row, column, cellValue, dataType, isSharedString);
        }

        private void ApplyCellUpdate(CellUpdate update) {
            ExcelGridCell cell = GetCell(update.Row, update.Column);
            if (update.IsSharedString) {
                int sharedStringIndex = _excelDocument.GetSharedStringIndex(update.Text);
                cell.ValueText = SharedStringIndexText.Get(sharedStringIndex);
                cell.ValueType = ExcelCellValueType.SharedString;
            } else {
                cell.ValueText = update.DataType == ExcelCellValueType.String ? Utilities.ExcelSanitizer.EncodeXString(update.Text) : update.Text;
                cell.ValueType = update.DataType;
            }
        }

        private void ValidateWorksheetXml()
            => WorksheetIntegrityValidator.Validate(this, EffectiveExecution);
    }
}
