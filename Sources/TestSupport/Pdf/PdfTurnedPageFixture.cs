using System.Text;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

internal static class PdfTurnedPageFixture {
    // Page rotation, and the turn of the content on the page. The first page is an ordinary one for comparison.
    public static TheoryData<int, string> Pages => new() {
        { 0, "" },
        { 90, "" },
        { 270, "" },
        { 0, "0 1 -1 0 612 0 cm" },
        { 90, "0 1 -1 0 612 0 cm" },
        { 0, "0 -1 1 0 0 612 cm" },
        { 270, "0 -1 1 0 0 612 cm" },
        { 180, "-1 0 0 -1 612 612 cm" }
    };

    /// <summary>
    /// A page with a ruled table, a coloured header row and one red cell above six lines of upright text. With Hebrew
    /// letters the page has the same geometry and reads from right to left.
    /// </summary>
    internal static byte[] Create(int rotation, string turn, bool hebrew = false, string? lastLine = null) {
        var content = new StringBuilder(turn).Append('\n');
        content.Append("1 0.8 0 rg 50 540 100 20 re f 0 0.8 1 rg 150 540 100 20 re f 0.8 1 0 rg 250 540 100 20 re f 0 g\n");
        for (int row = 0; row <= 4; row++) content.Append($"50 {560 - row * 20} m 350 {560 - row * 20} l ");
        for (int column = 0; column <= 3; column++) content.Append($"{50 + column * 100} 480 m {50 + column * 100} 560 l ");
        content.Append("S BT /F1 11 Tf\n");
        string[][] rows = { new[] { "Region", "State", "Total" }, new[] { "North", "open", "12" }, new[] { "South", "open", "12" }, new[] { "East", "open", "12" } };
        for (int row = 0; row < rows.Length; row++) {
            for (int column = 0; column < 3; column++) {
                content.Append(row == 2 && column == 1 ? "1 0 0 rg " : "0 g ")
                    .Append($"1 0 0 1 {60 + column * 100} {546 - row * 20} Tm ({rows[row][column]}) Tj\n");
            }
        }
        for (int line = 0; line < 6; line++) content.Append($"1 0 0 1 50 {400 - line * 14} Tm (Sales grew in most regions during year {line + 1} of the plan) Tj\n");
        if (lastLine != null) content.Append($"1 0 0 1 100 300 Tm ({lastLine}) Tj\n");
        content.Append("ET");
        string body = content.ToString();
        // The letters A to Z stand for the Hebrew letters from alef on, digits and spaces for themselves.
        const string unicode = "/CIDInit /ProcSet findresource begin 12 dict begin begincmap /CMapName /Hebrew def /CMapType 2 def\n" +
            "1 begincodespacerange <00> <FF> endcodespacerange\n" +
            "3 beginbfrange <20> <39> <0020> <41> <5A> <05D0> <61> <7A> <05D0> endbfrange\nendcmap end end";
        return Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.4",
            "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", $"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 612] /Rotate {rotation} /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", $"<< /Length {body.Length} >>", "stream", body, "endstream", "endobj",
            "5 0 obj", "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica" + (hebrew ? " /ToUnicode 6 0 R >>" : " >>"), "endobj",
            "6 0 obj", $"<< /Length {unicode.Length} >>", "stream", unicode, "endstream", "endobj",
            "trailer", "<< /Root 1 0 R /Size 7 >>", "%%EOF"
        }));
    }
}
