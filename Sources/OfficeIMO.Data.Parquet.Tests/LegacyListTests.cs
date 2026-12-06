using OfficeIMO.Data.Parquet;

namespace OfficeIMO.Tests;

public sealed class LegacyListTests {
    [Fact]
    public void PreservesLegacyListElementStructWithOneRepeatedChild() {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "Synthetic", "legacy-list.parquet");
        using var reader = ParquetDocument.Open(path);
        Assert.True(reader.Read());
        Assert.True(reader.IsDBNull(0));
        Assert.True(reader.Read());
        Assert.Empty(reader.GetFieldValue<IReadOnlyList<object?>>(0));
        Assert.True(reader.Read());
        var entries = reader.GetFieldValue<IReadOnlyList<object?>>(0);
        Assert.Equal(2, entries.Count);
        var first = Assert.IsAssignableFrom<IReadOnlyDictionary<string, object?>>(entries[0]);
        Assert.Equal(new object[] { 1, 2 }, Assert.IsAssignableFrom<IReadOnlyList<object?>>(first["items"]));
        var last = Assert.IsAssignableFrom<IReadOnlyDictionary<string, object?>>(entries[1]);
        Assert.Empty(Assert.IsAssignableFrom<IReadOnlyList<object?>>(last["items"]));
        Assert.False(reader.Read());
    }
}
