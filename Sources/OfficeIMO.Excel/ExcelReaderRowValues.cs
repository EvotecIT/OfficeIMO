using System.Data;
using OfficeIMO.Data;

namespace OfficeIMO.Excel;

/// <summary>
/// Writes a data reader's rows with its typed getters, so numbers, dates and booleans aren't boxed. Readers that give each
/// value its own type, as SQLite does, are asked for it. Readers that already hold boxed values are read with
/// <see cref="IDataRecord.GetValue"/>.
/// </summary>
internal sealed class ExcelReaderRowValues {
    // TypeCode.Object marks a column that is read boxed.
    private readonly TypeCode[] _columns;
    private readonly bool _typedByValue;

    internal ExcelReaderRowValues(IDataReader reader, int columnCount) {
        _columns = new TypeCode[columnCount];
        Type[] types = ExcelSheet.BuildReaderFieldTypes(reader);
        bool boxed = reader is DataTableReader || Array.IndexOf(types, typeof(object)) >= 0;
        _typedByValue = !boxed && DataReaderValueTypes.VaryByRow(reader);
        for (int column = 0; column < _columns.Length; column++) {
            _columns[column] = boxed || types[column].IsEnum ? TypeCode.Object : Type.GetTypeCode(types[column]);
        }
    }

    internal void WriteRow(ExcelDocument.ExcelTabularRowWriter writer, IDataRecord row) {
        for (int column = 0; column < _columns.Length; column++) {
            TypeCode type = _columns[column];
            if (_typedByValue && type is not (TypeCode.Int64 or TypeCode.Double)) {
                // Text and binary aren't boxed, and each question about a cell is a call into the database.
                object value = row.GetValue(column);
                if (value is DBNull) writer.WriteBlank(); else writer.Write(value);
                continue;
            }

            if (row.IsDBNull(column)) {
                writer.WriteBlank();
                continue;
            }

            try {
                // A getter for another type would change the value, so 5.25 would be read as 5.
                switch (_typedByValue ? Type.GetTypeCode(row.GetFieldType(column)) : type) {
                    case TypeCode.Boolean: writer.Write(row.GetBoolean(column)); continue;
                    case TypeCode.Int32: writer.Write(row.GetInt32(column)); continue;
                    case TypeCode.Int64: writer.Write(row.GetInt64(column)); continue;
                    case TypeCode.Double: writer.Write(row.GetDouble(column)); continue;
                    case TypeCode.Decimal: writer.Write(row.GetDecimal(column)); continue;
                    case TypeCode.DateTime: writer.Write(row.GetDateTime(column)); continue;
                }
            } catch (Exception exception) when (exception is InvalidCastException or NotSupportedException or NotImplementedException) {
                // The getter refused the value before a cell was started; the column is read boxed from here on.
                _columns[column] = TypeCode.Object;
            }

            writer.Write(row.GetValue(column));
        }
    }
}
