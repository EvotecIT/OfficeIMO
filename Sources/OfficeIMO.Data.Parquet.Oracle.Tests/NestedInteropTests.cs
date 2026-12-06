using OfficeIMO.Data.Parquet;
using Parquet;
using Parquet.Data;
using Parquet.Schema;

namespace OfficeIMO.Tests;

public sealed class NestedInteropTests {
    [Fact]
    public async Task ExchangesNullEmptyAndNullableListItems() {
        int[] definitions = { 0, 1, 3, 2, 3 };
        int[] repetitions = { 0, 0, 0, 1, 1 };
        int[] values = { 12, 4 };
        var element = new DataField<int>("element", true);
        var schema = new ParquetSchema(new ListField("items", element, "list"));
        using var input = new MemoryStream();
        using (var writer = await ParquetWriter.CreateAsync(schema, input)) {
            using var group = writer.CreateRowGroup();
            await group.WriteColumnAsync(new DataColumn(element, values, definitions, repetitions));
        }

        using (var reader = ParquetDocument.Open(input)) {
            Assert.True(reader.Read());
            Assert.True(reader.IsDBNull(0));
            Assert.True(reader.Read());
            Assert.Empty(reader.GetFieldValue<IReadOnlyList<object?>>(0));
            Assert.True(reader.Read());
            Assert.Equal(new object?[] { 12, null, 4 }, reader.GetFieldValue<IReadOnlyList<object?>>(0));
            Assert.False(reader.Read());
        }

        using var output = new MemoryStream();
        var rows = new int?[]?[] { null, Array.Empty<int?>(), new int?[] { 12, null, 4 } };
        ParquetDocument.Write(output, rows, new[] {
            ParquetField.List("items", ParquetField.Primitive("element", ParquetType.Int32))
        }, row => new object?[] { row });
        output.Position = 0;
        using var oracle = await global::Parquet.ParquetReader.CreateAsync(output);
        using var readGroup = oracle.OpenRowGroupReader(0);
        var actual = await readGroup.ReadColumnAsync(Assert.Single(oracle.Schema.GetDataFields()));
        Assert.Equal(definitions, actual.DefinitionLevels);
        Assert.Equal(repetitions, actual.RepetitionLevels);
        Assert.Equal(values, Assert.IsType<int[]>(actual.DefinedData));
    }
}
