using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordLegacyDesktopOracleTests {
    [Fact]
    public void ReadsAndConvertsFieldPictureAndTableFromAWordCreatedDoc() {
        string source = Path.Combine(AppContext.BaseDirectory, "Documents", "DesktopLegacyOracle", "Workshop.doc");
        using (var imported = WordDocument.Load(source)) {
            AssertWorkshop(imported);
        }

        string destination = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");
        try {
            WordDocument.Convert(source, destination, new WordDocumentConversionOptions {
                LossPolicy = OfficeConversionLossPolicy.Allow
            });
            using var converted = WordDocument.Load(destination);
            AssertWorkshop(converted);
        } finally {
            File.Delete(destination);
        }
    }

    private static void AssertWorkshop(WordDocument document) {
        // Observations from a read-only reopen in desktop Word.
        Assert.Contains(document.Paragraphs, paragraph => paragraph.Text == "Workshop inventory");
        WordTable table = Assert.Single(document.Tables);
        Assert.Equal(new[] { "Material", "Quantity", "Birch", "17" },
            table.Rows.SelectMany(row => row.Cells)
                .Select(cell => string.Concat(cell.Paragraphs.Select(paragraph => paragraph.Text))));
        Assert.Single(document.Images);
        var footer = document.Sections[document.Sections.Count - 1].PageSetup.GetFooter(OfficeHeaderFooterKind.Default);
        Assert.NotNull(footer);
        Assert.Equal(WordFieldType.Page, Assert.Single(footer.Fields).FieldType);
    }
}
