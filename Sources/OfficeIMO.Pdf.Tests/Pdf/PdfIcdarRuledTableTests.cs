using System.Text.Json;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfIcdarRuledTableTests {
    [Theory]
    [InlineData("us-015")]
    [InlineData("us-016")]
    public void RuledTablesKeepEveryRowInItsOriginalColumns(string name) {
        string fixture = Path.Combine(AppContext.BaseDirectory, "Pdf", "Fixtures", "Interoperability", "IcdarRuledTables", name);
        using var pdf = PdfDocument.Load(fixture + ".pdf");
        var read = pdf.Read(new PdfLoadOptions { IncludeImages = false, IncludeFormWidgets = false });
        var expected = JsonSerializer.Deserialize<Dictionary<int, string[][]>>(File.ReadAllText(fixture + ".rows.json"))!;

        Assert.Equal(expected.Keys.OrderBy(page => page), read.Pages.Select((page, index) => (page, number: index + 1))
            .Where(item => item.page.Tables.Count > 0).Select(item => item.number));
        foreach (var entry in expected) {
            var actual = Assert.Single(read.Pages[entry.Key - 1].Tables);
            Assert.Equal(entry.Value.Length, actual.Rows.Count);
            for (int row = 0; row < entry.Value.Length; row++) {
                Assert.Equal(entry.Value[row], actual.Rows[row]);
            }
        }
    }
}
