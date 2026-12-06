using OfficeIMO.Access;

namespace OfficeIMO.Access.Tests;

public sealed class AccessDesktopOracleTests {
    [Theory]
    [InlineData("Batches.accdb", AccessFormatProfile.Ace12)]
    [InlineData("Batches.mdb", AccessFormatProfile.Jet4)]
    public void ReadsAccessCreatedRowsAndSavedQueryWithoutExecutingIt(string file, AccessFormatProfile profile) {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "DesktopOracle", file);
        using var document = AccessDocument.Load(path);
        Assert.Equal(profile, document.Profile);
        Assert.Empty(document.Macros);
        Assert.Empty(document.VbaProject.Modules);

        // Independent, read-only DAO observations are alongside the databases.
        Assert.Equal("SELECT BatchId, Item, Units, UnitPrice FROM Batches ORDER BY BatchId;",
            string.Join(" ", document.Queries["StockByBatch"].Sql.Replace("[Batches]", "Batches").Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)));
        using (var rows = document.Tables["Batches"].OpenDataReader()) {
            Assert.True(rows.Read());
            Assert.Equal(1, rows.GetInt32(rows.GetOrdinal("BatchId")));
            Assert.Equal("Birch", rows.GetString(rows.GetOrdinal("Item")));
            Assert.Equal(17, rows.GetInt32(rows.GetOrdinal("Units")));
            Assert.Equal(12.3456m, rows.GetDecimal(rows.GetOrdinal("UnitPrice")));

            Assert.True(rows.Read());
            Assert.Equal(2, rows.GetInt32(rows.GetOrdinal("BatchId")));
            Assert.Equal("Maple", rows.GetString(rows.GetOrdinal("Item")));
            Assert.True(rows.IsDBNull(rows.GetOrdinal("Units")));
            Assert.Equal(-2.5m, rows.GetDecimal(rows.GetOrdinal("UnitPrice")));
            Assert.False(rows.Read());
        }

        // Same-profile save is supported. A generation conversion is a separate capability.
        using var copy = new MemoryStream();
        document.Save(copy);
        Assert.Equal(File.ReadAllBytes(path), copy.ToArray());
    }
}
