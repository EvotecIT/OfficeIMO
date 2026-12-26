using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>Draws small pages at one pixel per point and reads the colour where the specification decides it.</summary>
public sealed class PdfPageDrawingStateTests {
    private static readonly OfficeColor White = OfficeColor.White;
    private static readonly OfficeColor Red = OfficeColor.FromRgb(255, 0, 0);
    private static readonly OfficeColor Green = OfficeColor.FromRgb(0, 255, 0);
    private static readonly OfficeColor Blue = OfficeColor.FromRgb(0, 0, 255);

    private const string HalfRedHalfBlue =
        "<< /PatternType 2 /Matrix [100 0 0 100 50 50] /Shading << /ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 0 1 0] /Extend [true true] " +
        "/Function << /FunctionType 3 /Domain [0 1] /Bounds [0.5] /Encode [0 1 0 1] /Functions [" +
        "<< /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [1 0 0] /N 1 >> << /FunctionType 2 /Domain [0 1] /C0 [0 0 1] /C1 [0 0 1] /N 1 >>] >> >> >>";

    [Fact]
    public void ShadingPattern_IsPlacedInPageSpaceWhateverTheCurrentMatrix() {
        // The pattern matrix maps to the page, not to the scaled space of the path (ISO 32000-1, 8.7.2).
        OfficeRasterImage page = Draw("q 2 0 0 2 0 0 cm /Pattern cs /P scn 10 10 80 80 re f Q",
            "/Pattern << /P " + HalfRedHalfBlue + " >>");
        Assert.Equal(Red, At(page, 90, 100));
        Assert.Equal(Blue, At(page, 110, 100));
        Assert.Equal(White, At(page, 190, 100));
    }

    [Fact]
    public void SuccessiveClips_KeepTheirWholeIntersection() {
        // A concave and a convex clip in one graphics state (8.5.4).
        OfficeRasterImage page = Draw(
            "20 20 m 180 20 l 180 180 l 100 60 l 20 180 l h W n 30 0 140 200 re W n 100 0 m 200 100 l 100 200 l 0 100 l h W n 1 0 0 rg 0 0 200 200 re f");
        Assert.Equal(Red, At(page, 100, 40));
        Assert.Equal(Red, At(page, 50, 100));
        Assert.Equal(Red, At(page, 150, 100));
        Assert.Equal(White, At(page, 100, 100));
        Assert.Equal(White, At(page, 25, 90));
    }

    [Fact]
    public void ZeroLengthSegment_PaintsADotOnlyWithRoundCaps() {
        OfficeRasterImage page = Draw("20 w 1 J 1 0 0 RG 50 100 m 50 100 l S 0 J 100 100 m 100 100 l S 2 J 150 100 m 150 100 l S");
        Assert.Equal(Red, At(page, 50, 100));
        Assert.Equal(Red, At(page, 57, 100));
        Assert.Equal(White, At(page, 59, 109));
        Assert.Equal(White, At(page, 100, 100));
        Assert.Equal(White, At(page, 150, 100));
    }

    [Theory]
    [InlineData("[5 10] 2", true)]
    [InlineData("[5 10] 8", false)]
    [InlineData("[5] 7", false)]
    [InlineData("[5] 12", true)]
    public void DashedZeroLengthSegment_ShowsItsDotOnlyInsideADash(string dash, bool painted) {
        OfficeRasterImage page = Draw("20 w 1 J 1 0 0 RG " + dash + " d 100 100 m 100 100 l S");
        Assert.Equal(painted ? Red : White, At(page, 100, 100));
    }

    [Fact]
    public void StrokeWidth_FollowsEachAxisOfTheMatrix() {
        OfficeRasterImage page = Draw("4 0 0 1 0 0 cm 10 w 1 0 0 RG 15 50 20 100 re S");
        // The left edge is 40 points wide and the bottom edge 10.
        Assert.Equal(Red, At(page, 45, 100));
        Assert.Equal(Red, At(page, 75, 100));
        Assert.Equal(White, At(page, 100, 100));
        Assert.Equal(Red, At(page, 100, 53));
        Assert.Equal(White, At(page, 100, 58));
    }

    [Fact]
    public void ColorSpaceOperator_SelectsTheInitialColor() {
        OfficeRasterImage page = Draw("1 0 0 rg /DeviceCMYK cs 20 20 60 60 re f 1 0 0 rg /DeviceGray cs 120 20 60 60 re f");
        // Process black: 0 0 0 1 in DeviceCMYK, which the default conversion shows as a very dark gray.
        Assert.InRange(At(page, 50, 50).R, 0, 48);
        Assert.Equal(OfficeColor.Black, At(page, 150, 50), Near);
    }

    [Fact]
    public void TranslucentFillAndStroke_AreOneObject() {
        // The stroke replaces the fill under it instead of blending with it (11.7.4.4).
        OfficeRasterImage page = Draw("/G gs 1 0 0 rg 0 0 1 RG 40 w 60 60 80 80 re B", "/ExtGState << /G << /ca 0.5 /CA 0.5 >> >>");
        Assert.Equal(OfficeColor.FromRgb(127, 127, 255), At(page, 70, 100), Near);
        Assert.Equal(OfficeColor.FromRgb(127, 127, 255), At(page, 50, 100), Near);
        Assert.Equal(OfficeColor.FromRgb(255, 127, 127), At(page, 100, 100), Near);
    }

    [Fact]
    public void TranslucentFillAndStroke_KeepALongMiterJoin() {
        // The join is about 20 line widths long, which a miter limit of 50 allows (8.4.3.5).
        OfficeRasterImage page = Draw("/G gs 1 0 0 rg 0 0 1 RG 10 w 50 M 98 20 m 100 60 l 102 20 l B", "/ExtGState << /G << /ca 0.5 /CA 0.5 >> >>");
        Assert.Equal(OfficeColor.FromRgb(127, 127, 255), At(page, 100, 125), Near);
    }

    [Fact]
    public void FormStroke_InheritsTheMiterLimit() {
        OfficeRasterImage page = Draw("50 M /F Do", "/XObject << /F 5 0 R >>",
            Stream(5, "/Type /XObject /Subtype /Form /BBox [0 0 200 200]", "10 w 1 0 0 RG 98 20 m 100 60 l 102 20 l S"));
        Assert.Equal(Red, At(page, 100, 125), Near);
    }

    [Fact]
    public void RepeatedClose_AddsNoDotToTheCorner() {
        // The bevel join cuts the corner at 50 50, where a round dot would reach past it.
        OfficeRasterImage page = Draw("40 w 1 J 2 j 1 0 0 RG 50 50 m 150 50 l 150 150 l h h S");
        Assert.Equal(Red, At(page, 100, 50));
        Assert.Equal(White, At(page, 34, 44));
    }

    [Fact]
    public void WideStrokeOfTinyText_IsNotDropped() {
        // The text matrix shrinks the glyphs but not the line width (9.3.6).
        OfficeRasterImage page = Draw("40 w 1 0 0 RG BT /F1 12 Tf 1 Tr 0.0001 0 0 0.0001 100 100 Tm (O) Tj ET",
            "/Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >>");
        Assert.NotEqual(White, At(page, 95, 100));
    }

    [Fact]
    public void FinerSoftMask_LeavesTheImageSamplesInPlace() {
        // Three samples under five opaque mask samples: the pixel centers fall on red, red, green, blue and blue.
        OfficeRasterImage page = Draw("q 200 0 0 200 0 0 cm /I Do Q", "/XObject << /I 5 0 R >>",
            Stream(5, "/Type /XObject /Subtype /Image /Width 3 /Height 1 /BitsPerComponent 8 /ColorSpace /DeviceRGB /SMask 6 0 R /Filter /ASCIIHexDecode",
                "FF000000FF000000FF>"),
            Stream(6, "/Type /XObject /Subtype /Image /Width 5 /Height 1 /BitsPerComponent 8 /ColorSpace /DeviceGray /Filter /ASCIIHexDecode",
                "FFFFFFFFFF>"));
        Assert.Equal(new[] { Red, Red, Green, Blue, Blue }, new[] { 20, 60, 100, 140, 180 }.Select(x => At(page, x, 100)));
    }

    [Fact]
    public void ImageMask_PaintsWhereTheDecodedSampleIsZero() {
        // 8.9.6.2: with the default Decode array a 0 sample paints and a 1 leaves the page alone.
        OfficeRasterImage page = Draw(
            "1 0 0 rg q 80 0 0 80 10 60 cm /M Do Q q 80 0 0 80 110 60 cm /N Do Q",
            "/XObject << /M 5 0 R /N 6 0 R >>",
            Stream(5, "/Type /XObject /Subtype /Image /ImageMask true /Width 2 /Height 1 /BitsPerComponent 1 /Filter /ASCIIHexDecode", "40>"),
            Stream(6, "/Type /XObject /Subtype /Image /ImageMask true /Width 2 /Height 1 /BitsPerComponent 1 /Decode [1 0] /Filter /ASCIIHexDecode", "40>"));
        Assert.Equal(Red, At(page, 30, 100));
        Assert.Equal(White, At(page, 70, 100));
        Assert.Equal(White, At(page, 130, 100));
        Assert.Equal(Red, At(page, 170, 100));
    }

    [Fact]
    public void TextFilledWithATilingPattern_ShowsTheTiles() {
        OfficeRasterImage page = Draw(
            "/Pattern cs /P scn BT /F1 260 Tf 20 10 Td (I) Tj ET",
            "/Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >> >> /Pattern << /P 5 0 R >>",
            Stream(5, "/PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 200 20] /XStep 200 /YStep 20 /Resources << >>",
                "1 0 0 rg 0 0 200 10 re f 0 0 1 rg 0 10 200 10 re f"));
        int column = Enumerable.Range(0, 200).First(x => At(page, x, 105) == Red);
        Assert.Equal(Red, At(page, column + 10, 105));
        Assert.Equal(Blue, At(page, column + 10, 115));
        Assert.Equal(White, At(page, 190, 105));
    }

    [Fact]
    public void TilingPatternInsideATilingPattern_IsDrawn() {
        OfficeRasterImage page = Draw("/Pattern cs /P scn 0 0 200 200 re f", "/Pattern << /P 5 0 R >>",
            Stream(5, "/PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 100 100] /XStep 100 /YStep 100 /Resources << /Pattern << /Q 6 0 R >> >>",
                "/Pattern cs /Q scn 0 0 50 100 re f"),
            Stream(6, "/PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 20 20] /XStep 20 /YStep 20 /Resources << >>",
                "0 1 0 rg 0 0 20 20 re f"));
        Assert.Equal(Green, At(page, 25, 55));
        Assert.Equal(White, At(page, 75, 55));
        Assert.Equal(Green, At(page, 125, 155));
    }

    [Fact]
    public void BlendMode_BlendsWithThePageContentAndNotWithThePaper() {
        // The page is an isolated group (11.4.7), so Difference finds no backdrop until something was painted.
        OfficeRasterImage page = Draw("0 1 0 rg 100 0 100 200 re f /G gs 1 0 0 rg 0 50 200 100 re f", "/ExtGState << /G << /BM /Difference >> >>");
        Assert.Equal(Red, At(page, 50, 100));
        Assert.Equal(OfficeColor.FromRgb(255, 255, 0), At(page, 150, 100));
    }

    [Fact]
    public void FormOpacity_AppliesToTheStrokesInsideAGroup() {
        // A transparency group is painted with the nonstroking alpha of its use (11.6.6).
        OfficeRasterImage page = Draw("/G gs /X Do", "/ExtGState << /G << /ca 0.5 /CA 1 >> >> /XObject << /X 5 0 R >>",
            Stream(5, "/Type /XObject /Subtype /Form /BBox [0 0 200 200] /Group << /S /Transparency >> /Resources << >>",
                "1 0 0 RG 40 w 0 100 m 200 100 l S"));
        Assert.Equal(OfficeColor.FromRgb(255, 127, 127), At(page, 100, 100), Near);
    }

    [Fact]
    public void DashesFinerThanAPixel_ShowAsAnEvenTint() {
        OfficeRasterImage page = Draw("1 0 0 RG 100 w [0.001 0.001] 0 d 0 100 m 200 100 l S");
        Assert.Equal(OfficeColor.FromRgb(255, 127, 127), At(page, 100, 100), Near);
        Assert.Equal(White, At(page, 100, 170));
    }

    [Fact]
    public void Type3FontWithoutResources_UsesThoseOfThePage() {
        // Table 112: a font without a Resources entry looks its names up on the page.
        OfficeRasterImage page = Draw("BT /T 100 Tf 50 50 Td (a) Tj ET",
            "/Font << /T 5 0 R >> /XObject << /X 7 0 R >>",
            "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 1 1] /FontMatrix [1 0 0 1 0 0] /FirstChar 97 /LastChar 97 /Widths [1] " +
            "/Encoding << /Type /Encoding /Differences [97 /box] >> /CharProcs << /box 6 0 R >> >>\nendobj",
            Stream(6, "", "1 0 d0 /X Do"),
            Stream(7, "/Type /XObject /Subtype /Form /BBox [0 0 1 1] /Resources << >>", "1 0 0 rg 0 0 1 1 re f"));
        Assert.Equal(Red, At(page, 100, 100));
        Assert.Equal(White, At(page, 30, 100));
    }

    [Fact]
    public void StitchingFunction_WithManyPartsKeepsEachPart() {
        const int parts = 1200;
        string bounds = string.Join(" ", Enumerable.Range(1, parts - 1).Select(index => (index / (double)parts).ToString("0.######", System.Globalization.CultureInfo.InvariantCulture)));
        string functions = string.Join(" ", Enumerable.Range(0, parts).Select(index => index < parts / 2 ? "6 0 R" : "7 0 R"));
        OfficeRasterImage page = Draw("/S sh",
            "/Shading << /S << /ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 0 200 0] /Function 5 0 R >> >>",
            "5 0 obj\n<< /FunctionType 3 /Domain [0 1] /Bounds [" + bounds + "] /Encode [" + string.Concat(Enumerable.Repeat("0 1 ", parts)) + "] /Functions [" + functions + "] >>\nendobj",
            "6 0 obj\n<< /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [1 0 0] /N 1 >>\nendobj",
            "7 0 obj\n<< /FunctionType 2 /Domain [0 1] /C0 [0 0 1] /C1 [0 0 1] /N 1 >>\nendobj");
        Assert.Equal(Red, At(page, 40, 100));
        Assert.Equal(Blue, At(page, 160, 100));
    }

    private static readonly IEqualityComparer<OfficeColor> Near = new NearColor();

    private sealed class NearColor : IEqualityComparer<OfficeColor> {
        public bool Equals(OfficeColor x, OfficeColor y) =>
            Math.Abs(x.R - y.R) <= 2 && Math.Abs(x.G - y.G) <= 2 && Math.Abs(x.B - y.B) <= 2;

        public int GetHashCode(OfficeColor color) => 0;
    }

    /// <summary>Reads the pixel at a position given in PDF coordinates, with the origin at the bottom left.</summary>
    private static OfficeColor At(OfficeRasterImage page, int x, int y) => page.GetPixel(x, page.Height - 1 - y);

    private static string Stream(int number, string entries, string content) =>
        number + " 0 obj\n<< " + entries + " /Length " + content.Length + " >>\nstream\n" + content + "\nendstream\nendobj";

    private static OfficeRasterImage Draw(string content, string resources = "", params string[] objects) {
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << " + resources + " >> /Contents 4 0 R >>\nendobj",
            Stream(4, "", content)
        }.Concat(objects)) + "\ntrailer\n<< /Root 1 0 R >>\n%%EOF\n";
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(Encoding.ASCII.GetBytes(pdf));
        return OfficeDrawingRasterRenderer.Render(drawing, background: White);
    }
}
