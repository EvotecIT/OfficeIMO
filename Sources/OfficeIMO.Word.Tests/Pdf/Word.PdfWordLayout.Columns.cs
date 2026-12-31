using OfficeIMO.Pdf;
using UglyToad.PdfPig.Content;
using UglyToad.PdfPig.Core;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using PdfWord = UglyToad.PdfPig.Content.Word;

namespace OfficeIMO.Tests;

// Sections with columns that end balanced, and text boxes that stand between the words of a body paragraph.
public sealed partial class WordPdfWordLayoutTests {
    private static string ColumnSection(string content, string columns) {
        static string Mark(string type, string inner) => $"<w:sectPr><w:type w:val=\"{type}\"/><w:pgSz w:w=\"11906\" w:h=\"16838\"/>" +
            $"<w:pgMar w:top=\"720\" w:right=\"720\" w:bottom=\"720\" w:left=\"720\" w:header=\"300\" w:footer=\"300\" w:gutter=\"0\"/>{inner}</w:sectPr>";
        static string End(string text, string mark) => Exact(text, 20D).Replace("</w:pPr>", mark + "</w:pPr>");
        return content + End("LAST", Mark("nextPage", columns)) + End("AFTER", Mark("continuous", "<w:cols/>"));
    }

    private static string UnequalColumns(double first, double second) =>
        $"<w:cols w:num=\"2\" w:equalWidth=\"0\"><w:col w:w=\"{Twips(first)}\" w:space=\"400\"/><w:col w:w=\"{Twips(second)}\"/></w:cols>";

    private static int LineCount(IEnumerable<PdfWord> words) => words.Select(word => Math.Round(word.Letters[0].StartBaseLine.Y)).Distinct().Count();

    // Each column wraps the text to its own width, and the section ends as high on the page as it can.
    [Theory]
    [InlineData(120D, 380D)]
    [InlineData(380D, 120D)]
    public void SaveAsPdf_ColumnsOfUnequalWidthEndBalanced(double first, double second) {
        string[] text = Enumerable.Range(1, 200).Select(word => "w" + word).ToArray();
        using PdfPigDocument pdf = Render(ColumnSection(Exact(string.Join(" ", text), 20D), UnequalColumns(first, second)));
        Page page = pdf.GetPage(1);
        PdfWord[] words = page.GetWords().Where(word => word.Text != "AFTER").ToArray();
        double gap = 36D + first + 10D;
        PdfWord[] left = words.Where(word => word.BoundingBox.Left < gap).ToArray(), right = words.Where(word => word.BoundingBox.Left > gap).ToArray();
        string[] Read(IEnumerable<PdfWord> column) => column.OrderByDescending(word => Math.Round(word.Letters[0].StartBaseLine.Y)).ThenBy(word => word.BoundingBox.Left).Select(word => word.Text).ToArray();
        Assert.Equal(text.Append("LAST"), Read(left).Concat(Read(right)));
        // How far apart the columns end depends on the font, but with one line less the text would not fit.
        double[] widths = left.Concat(right).OrderBy(word => Array.IndexOf(text, word.Text) is >= 0 and int index ? index : text.Length)
            .Select(word => word.Letters.Last().EndBaseLine.X - word.Letters[0].StartBaseLine.X).ToArray();
        PdfWord[] line = left.Where(word => word.Text is "w1" or "w2").OrderBy(word => word.BoundingBox.Left).ToArray();
        double space = line[1].Letters[0].StartBaseLine.X - line[0].Letters.Last().EndBaseLine.X;
        int height = Math.Max(LineCount(left), LineCount(right));
        Assert.True(Fits(height));
        Assert.False(Fits(height - 1));

        // The last word is a paragraph of its own.
        bool Fits(int lines) {
            int next = 0;
            for (int row = 0; row < lines * 2; row++) {
                double width = row < lines ? first : second, used = -space;
                if (next == text.Length) return true;
                while (next < text.Length && used + space + widths[next] <= width + 0.02D) used += space + widths[next++];
            }
            return false;
        }
        Assert.Equal(20D, words.Min(word => word.Letters[0].StartBaseLine.Y) - Baseline(page, "AFTER"), 0.6D);
    }

    // A picture over the second column takes three of its lines, and none of the first column, also when no text may stand beside it.
    [Theory]
    [InlineData("<wp:wrapSquare wrapText=\"bothSides\"/>")]
    [InlineData("<wp:wrapTopAndBottom/>")]
    public void SaveAsPdf_BalancedColumnsCountAPictureOverTheSecondColumn(string wrap) {
        string picture = AnchoredShape("rect", 251D, 60D)
            .Replace($"<wp:positionH relativeFrom=\"page\"><wp:posOffset>{Emus(100D)}", $"<wp:positionH relativeFrom=\"column\"><wp:posOffset>{Emus(272D)}")
            .Replace($"<wp:positionV relativeFrom=\"page\"><wp:posOffset>{Emus(150D)}", "<wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>0")
            .Replace("<wp:wrapNone/>", wrap);
        string lines = Exact("L1", 20D, content: "<w:r>" + picture + "</w:r>") + string.Concat(Enumerable.Range(2, 18).Select(line => Exact("L" + line, 20D)));
        using PdfPigDocument pdf = Render(ColumnSection(lines, "<w:cols w:num=\"2\" w:space=\"400\"/>"));
        Page page = pdf.GetPage(1);
        PdfWord[] left = page.GetWords().Where(word => word.BoundingBox.Left < 200D && word.Text != "AFTER").ToArray();
        // 20 lines and the three of the picture need 12 lines in the first column.
        Assert.Equal(Enumerable.Range(1, 12).Select(line => "L" + line), left.Select(word => word.Text));
        Assert.Equal(20D * 11D, Baseline(page, "L1") - Baseline(page, "L12"), 0.6D);
        Assert.Equal(20D * 3D, Baseline(page, "L1") - Baseline(page, "L13"), 0.6D);
        Assert.Equal(20D * 12D, Baseline(page, "L1") - Baseline(page, "AFTER"), 0.6D);
    }

    // A column goes on in the next one only below the picture that its own text stands beside.
    [Fact]
    public void SaveAsPdf_BalancedColumnReachesTheEndOfItsPicture() {
        string picture = AnchoredShape("rect", 60D, 100D)
            .Replace($"<wp:positionH relativeFrom=\"page\"><wp:posOffset>{Emus(100D)}", "<wp:positionH relativeFrom=\"column\"><wp:posOffset>0")
            .Replace($"<wp:positionV relativeFrom=\"page\"><wp:posOffset>{Emus(150D)}", "<wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>0")
            .Replace("<wp:wrapNone/>", "<wp:wrapSquare wrapText=\"bothSides\"/>");
        string lines = Exact("L1", 20D, content: "<w:r>" + picture + "</w:r>") + string.Concat(Enumerable.Range(2, 5).Select(line => Exact("L" + line, 20D)));
        using PdfPigDocument pdf = Render(ColumnSection(lines, "<w:cols w:num=\"2\" w:space=\"400\"/>"));
        Page page = pdf.GetPage(1);
        Assert.Equal(new[] { "L1", "L2", "L3", "L4", "L5" }, page.GetWords().Where(word => word.BoundingBox.Left < 200D && word.Text != "AFTER").Select(word => word.Text));
        Assert.True(Baseline(page, "AFTER") < Baseline(page, "L5"));
    }

    // A text box between words stands on their line, keeps its own paragraphs and is read once. The line is as high as the box.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_TextBoxBetweenWordsStandsOnTheirLine(bool columns) {
        string box = LineBox(80D, 60D, Exact("ONE", 20D) + Exact("TWO", 20D), "<a:solidFill><a:srgbClr val=\"00FF00\"/></a:solidFill>");
        string paragraph = "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr><w:r><w:t xml:space=\"preserve\">BEFORE </w:t></w:r><w:r>" + box +
            "</w:r><w:r><w:t xml:space=\"preserve\"> BEHIND</w:t></w:r></w:p>";
        using PdfPigDocument pdf = Render(Exact("TOP", 20D) + (columns ? ColumnSection(paragraph, "<w:cols w:num=\"2\" w:space=\"400\"/>") : paragraph));
        Page page = pdf.GetPage(1);
        PdfRectangle fill = Assert.Single(Painted(pdf, 1, 0D, 1D, 0D));
        Assert.Equal((80D, 60D), (Math.Round(fill.Width), Math.Round(fill.Height)));
        Assert.Equal(fill.Bottom, Baseline(page, "BEFORE"), 0.6D);
        Assert.Equal(fill.Bottom, Baseline(page, "BEHIND"), 0.6D);
        PdfWord before = page.GetWords().Single(word => word.Text == "BEFORE"), behind = page.GetWords().Single(word => word.Text == "BEHIND");
        Assert.True(before.BoundingBox.Right < fill.Left && fill.Right < behind.BoundingBox.Left);
        Assert.Single(page.GetWords(), word => word.Text == "ONE");
        Assert.Equal(20D, Baseline(page, "ONE") - Baseline(page, "TWO"), 0.6D);
        Assert.True(fill.Top < Baseline(page, "TOP"));
    }

    // Every tagged row has a cell for each column, or the merged cell of a row above it, also where a tall row goes on over the page.
    [Fact]
    public void SaveAsPdf_RowThatGoesOnBesideAMergedCellKeepsOneTaggedCellPerColumn() {
        string rows = string.Concat(Enumerable.Range(1, 4).Select(row => Row(
            Cell(100D, row == 1 ? Lines("M", 30) : "<w:p/>", row == 1 ? MergeStart : "<w:vMerge/>") +
            Cell(100D, row == 2 ? Lines("T", 20) : Exact("R" + row, 20D)) + Cell(100D, Exact("S" + row, 20D)))));
        byte[] bytes = RenderTagged(Exact("TOP", 500D) + Table(300D, rows));
        IReadOnlyList<PdfStructureElementInfo> elements = PdfInspector.Inspect(bytes).TaggedContent!.StructureElements;
        int[] tables = elements.Where(element => element.StructureType == "Table").Select(element => element.ObjectNumber).ToArray();
        Assert.Equal(2, tables.Length);
        foreach (int table in tables) {
            int[] cells = elements.Where(element => element.StructureType == "TR" && element.ParentObjectNumber == table)
                .Select(row => elements.Count(element => element.ParentObjectNumber == row.ObjectNumber)).ToArray();
            Assert.Equal(Enumerable.Repeat(2, cells.Length - 1).Prepend(3), cells);
        }
    }
}
