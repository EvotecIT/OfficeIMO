using System.Globalization;
using OfficeIMO.Pdf;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfExternalDocumentCompatibilityTests {
    [Theory]
    // Each part is one glyph, listed as painted from left to right.
    [InlineData("ם|ל|ו|ע| |,|ם|ו|ל|ש", "שלום, עולם")]
    [InlineData("2|0|0|4| |ת|נ|ש|ב", "בשנת 2004")]
    [InlineData("م|لا|س", "سلام")]
    [InlineData(" |ם|ו|ל|ש", "שלום")]
    public void RightToLeftRunsPaintedFromTheLeftReadInLogicalOrder(string painted, string expected) {
        string[] glyphs = painted.Split('|');
        byte[] bytes = BuildMappedPdf(glyphs, Show(72, 720, 1, glyphs.Length));

        Assert.Equal(expected, PdfReadDocument.Open(bytes).ExtractText().Trim());
        using var loaded = PdfDocument.Load(bytes);
        Assert.Equal(expected, loaded.Read().Text.Trim());
    }

    [Fact]
    public void TaggedRightToLeftListItemsKeepAllTheirWords() {
        string[] glyphs = "ם|ל|ו|ע|ם|ו|ל|ש".Split('|');
        // The second word is painted first, and to the left of the first word.
        string content = "/LBody << /MCID 0 >> BDC\n" + Show(300, 720, 1, 4) + Show(360, 720, 5, 4) + "EMC\n";
        byte[] bytes = BuildMappedPdf(glyphs, content,
            "/MarkInfo << /Marked true >> /StructTreeRoot 8 0 R", "/StructParents 0",
            "8 0 obj\n<< /Type /StructTreeRoot /K 9 0 R /ParentTree << /Nums [0 [11 0 R]] >> >>\nendobj",
            "9 0 obj\n<< /Type /StructElem /S /L /P 8 0 R /K [10 0 R] >>\nendobj",
            "10 0 obj\n<< /Type /StructElem /S /LI /P 9 0 R /K [11 0 R] >>\nendobj",
            "11 0 obj\n<< /Type /StructElem /S /LBody /P 10 0 R /Pg 3 0 R /K 0 >>\nendobj");

        using var loaded = PdfDocument.Load(bytes);
        PdfLogicalListItem item = Assert.Single(loaded.Read().Pages[0].ListItems);

        Assert.Equal("שלום עולם", item.Text);
    }

    [Fact]
    public void RunsWithOneUnmappedCharacterKeepTheRest() {
        byte[] bytes = BuildMappedPdf(new[] { "p", "r", "i", null, "e" }, Show(72, 720, 1, 5));

        using var loaded = PdfDocument.Load(bytes);
        PdfDocumentReadResult result = loaded.Read();

        Assert.Equal("pri\uFFFDe", result.Text.Trim());
    }

    [Fact]
    public void NumberColumnsSetCloserThanCellGapsFormOneTable() {
        // Every row draws its values with one operator, separated by spaces no wider than those between words.
        string[] glyphs = "N|o|r|t|h|S|u|E|a|s|W|e| |1|2|3|4|5".Split('|');
        string Row(double y, string label, string values) => ShowText(glyphs, 72, y, label) + ShowText(glyphs, 160, y, values);
        byte[] bytes = BuildMappedPdf(glyphs,
            Row(700, "North", "123 224 315 412") + Row(686, "South", "143 254 325 442") +
            Row(672, "East", "133 234 335 422") + Row(658, "West", "153 214 345 452"));

        using var loaded = PdfDocument.Load(bytes);
        PdfLogicalTable table = Assert.Single(loaded.Read().Pages[0].Tables);

        Assert.Equal(new[] {
            "North|123|224|315|412", "South|143|254|325|442", "East|133|234|335|422", "West|153|214|345|452"
        }, table.Rows.Select(static row => string.Join("|", row)));
    }

    private static string Show(double x, double y, int firstGlyph, int count) =>
        ShowGlyphs(x, y, Enumerable.Range(firstGlyph, count));

    private static string ShowText(string[] glyphs, double x, double y, string text) =>
        ShowGlyphs(x, y, text.Select(character => Array.IndexOf(glyphs, character.ToString()) + 1));

    private static string ShowGlyphs(double x, double y, IEnumerable<int> glyphs) =>
        string.Format(CultureInfo.InvariantCulture, "BT /F13 1 Tf 10 0 0 10 {0} {1} Tm <{2}> Tj ET\n", x, y,
            string.Concat(glyphs.Select(static glyph => glyph.ToString("X4", CultureInfo.InvariantCulture))));

    /// <summary>A page with one font whose glyphs 1, 2, … carry the given text; a null entry has no mapping.</summary>
    private static byte[] BuildMappedPdf(IReadOnlyList<string?> glyphs, string content, string catalog = "", string page = "",
        params string[] extraObjects) {
        var cmap = new StringBuilder("/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n");
        cmap.Append(glyphs.Count(static glyph => glyph is not null)).Append(" beginbfchar\n");
        for (int index = 0; index < glyphs.Count; index++) {
            if (glyphs[index] is not string text) continue;
            cmap.Append('<').Append((index + 1).ToString("X4", CultureInfo.InvariantCulture)).Append("> <")
                .Append(string.Concat(text.Select(static unit => ((int)unit).ToString("X4", CultureInfo.InvariantCulture)))).Append(">\n");
        }
        cmap.Append("endbfchar\nendcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n");
        var objects = new List<string> {
            $"1 0 obj\n<< /Type /Catalog /Pages 2 0 R {catalog} >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 612 792] /Resources << /Font << /F13 4 0 R >> >> >>\nendobj",
            $"3 0 obj\n<< /Type /Page /Parent 2 0 R /Contents 5 0 R {page} >>\nendobj",
            "4 0 obj\n<< /Type /Font /Subtype /Type0 /BaseFont /External /Encoding /Identity-H /DescendantFonts [7 0 R] /ToUnicode 6 0 R >>\nendobj",
            BuildStreamObject(5, Encoding.ASCII.GetBytes(content)),
            BuildStreamObject(6, Encoding.ASCII.GetBytes(cmap.ToString())),
            "7 0 obj\n<< /Type /Font /Subtype /CIDFontType2 /BaseFont /External /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /DW 600 >>\nendobj"
        };
        objects.AddRange(extraObjects);
        return BuildPdf(objects.ToArray(), rootObjectNumber: 1);
    }
}
