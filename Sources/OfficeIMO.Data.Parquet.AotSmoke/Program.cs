using OfficeIMO.Data;
using OfficeIMO.Data.Parquet;

using var file = new MemoryStream();
ParquetFile.Write(file, new[] { 1, 2, 3 },
    new[] { ParquetField.Primitive("id", ParquetType.Int32, false) }, id => new object?[] { id });
using var reader = ParquetFile.Open(file);
var rows = reader.RowsAs<Row>(mapper => mapper.FromColumn<int>("id", (row, value) => { row.Id = value; return row; }));
return rows.Select(row => row.Id).SequenceEqual(new[] { 1, 2, 3 }) ? 0 : 1;

internal sealed class Row {
    public int Id { get; set; }
}
