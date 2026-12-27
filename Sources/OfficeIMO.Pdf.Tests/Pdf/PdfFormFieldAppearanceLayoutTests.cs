using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>How a field's text is drawn when the file has no drawing of it, for display, filling and appended updates alike.</summary>
public class PdfFormFieldAppearanceLayoutTests {
    // The digits 0 to 2 and the bullet have glyphs, each with a width of its own; the other codes have none.
    private static readonly string Font = "<< /Type /Font /Subtype /Type1 /BaseFont /Custom /FirstChar 48 /LastChar 128 /Widths [400 400 400" +
        string.Concat(Enumerable.Repeat(" 0", 77)) + " 700] /FontDescriptor << /Type /FontDescriptor /FontName /Custom /Flags 32 >> /Encoding << /Type /Encoding /Differences [128 /bullet] >> >>";

    private static readonly string[] AllPaths = { "display", "fill", "append" };

    public static TheoryData<string> Paths => new(AllPaths);

    [Theory]
    [MemberData(nameof(Paths))]
    public void TextTakesItsCodesAndWidthsFromTheFontOfTheForm(string path) {
        string content = Draw(path, "\u202201", "/Q 2 /DA (/Form 10 Tf 0 g)");

        // 15 points of text end three points before the right edge of a 100 point field.
        Assert.Contains("/Form 10 Tf", content, StringComparison.Ordinal);
        Assert.Contains("<803031> Tj", content, StringComparison.Ordinal);
        Assert.Equal(82D, TextStart(content), 2);
    }

    [Theory]
    [MemberData(nameof(Paths))]
    public void TextTheFontCannotWriteAndNamesOfStandardFontsUseAStandardFont(string path) {
        // A field's own font list adds to the form's.
        Assert.Contains("/Form 10 Tf", Draw(path, "0", "/DR << /Font << /Other << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >> /DA (/Form 10 Tf 0 g)"), StringComparison.Ordinal);
        // The form's font has no glyph for a letter.
        Assert.Contains("/Helv 10 Tf", Draw(path, "A", "/DA (/Form 10 Tf 0 g)"), StringComparison.Ordinal);
        // No resource lists this font, so its name decides the widths: five glyphs of 600 units.
        string content = Draw(path, "iiiii", "/Q 2 /DA (/CourierNew 10 Tf 0 g)");
        Assert.Contains("/CourierNew 10 Tf", content, StringComparison.Ordinal);
        Assert.Equal(67D, TextStart(content), 2);
    }

    [Theory]
    [InlineData("0", 100, 40, "", 29.6)]                // fills the height
    [InlineData("0000000000", 46, 40, "", 10)]          // shrinks to the width
    [InlineData("000", 60, 40, "/Ff 16777216 /MaxLen 10", 15)] // shrinks to a comb cell
    [InlineData("0\n0", 100, 40, "/Ff 4096", 12)]        // wrapped text starts at 12 points
    [InlineData("00000\n00000\n00000", 100, 34, "/Ff 4096", 9)]
    public void AutomaticSizeFitsTheField(string value, double width, double height, string entries, double expected) {
        foreach (string path in AllPaths) {
            string content = Draw(path, value, "/DA (/Form 0 Tf 0 g) " + entries, width, height);
            Assert.Equal(expected, double.Parse(Regex.Match(content, @"/Form ([\d.]+) Tf").Groups[1].Value, CultureInfo.InvariantCulture), 2);
        }
    }

    [Theory]
    [MemberData(nameof(Paths))]
    public void ALineBreakInAFieldWithOneLineDoesNotStopIt(string path) {
        // Neither font has a space to show for the line break.
        const string composite = "/DR << /Font << /Named << /Type /Font /Subtype /Type0 /BaseFont /Composite /Encoding /Identity-H /ToUnicode 8 0 R " +
            "/DescendantFonts [<< /Type /Font /Subtype /CIDFontType2 /BaseFont /Composite /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /DW 500 >>] >> >> >> /DA (/Named 10 Tf 0 g)";
        foreach ((string entries, string code) in new[] { ("/DA (/Form 10 Tf 0 g)", "30"), (composite, "0002") }) {
            Assert.Contains("<" + code + code + "> Tj", Draw(path, "0\n0", entries), StringComparison.Ordinal);
            Assert.DoesNotMatch("<[^>]+> Tj", Draw(path, "\n", entries));
        }
    }

    [Theory]
    [InlineData("0\n0", "/Form", "/Form", "3030")]       // the field's font without the space comes before one that has it
    [InlineData("0 0", "/Spaced", "/Spaced", "000100020001")]
    [InlineData("0 0", "/Ligature", "/Spaced", "000100020001")]                                // a composite font that cannot write the text leaves it to the others
    [InlineData("A", "/Ligature", "/Helv", "41")]
    [InlineData("f", "/Ligature", "/Helv", "66", "/FT /Ch /Opt [(f) (i)]")]          // rows are not joined to the "fi" the font has
    [InlineData("f", "/Joined", "/Helv", "66", "/FT /Ch /Opt [(f) (i)]")]            // nor does a code for both rows write one of them
    [InlineData("fi", "/Ligature", "/Helv", "66", "/Ff 16777216 /MaxLen 4")]         // a comb field draws each character in its own cell
    [InlineData("fi", "/Ligature", "/Ligature", "0001")]
    [InlineData("fi", "/Ligature", "/Ligature", "0001", "/Ff 4096")]
    [InlineData("fifi", "/Ligature", "/Helv", "66", "/Ff 4096", 9)]                    // the box has room for one letter a line
    public void DisplayAndFillingChooseTheSameTextAndFont(string value, string font, string expectedFont, string codes, string entries = "", double width = 100D) {
        string Composite(string name, int map) => name + " << /Type /Font /Subtype /Type0 /BaseFont /Composite /Encoding /Identity-H /ToUnicode " + map +
            " 0 R /DescendantFonts [<< /Type /Font /Subtype /CIDFontType2 /BaseFont /Composite /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /DW 500 >>] >>";
        entries += " /DR << /Font << " + Composite("/Ligature", 11) + Composite(" /Spaced", 12) + Composite(" /Joined", 13) + " >> >> /DA (" + font + " 10 Tf 0 g)";
        string shown = Draw("display", value, entries, width, 40D);
        Assert.Contains(expectedFont + " 10 Tf", shown, StringComparison.Ordinal);
        Assert.Contains("<" + codes + "> Tj", shown, StringComparison.Ordinal);
        Assert.Equal(shown, Draw("fill", value, entries, width, 40D));
        Assert.Equal(shown, Draw("append", value, entries, width, 40D));
    }

    [Theory]
    [InlineData("/Missing")]
    [InlineData("/CourierNew")]
    public void SavedFieldsShareAnIndirectStandardFont(string font) {
        const string second = "<< /Type /Annot /Subtype /Widget /P 3 0 R /FT /Tx /T (Second) /Rect [10 50 110 70] /DA (";
        byte[] source = Build(string.Empty, "/DA (" + font + " 10 Tf 0 g)", 100D, 20D, second + font + " 10 Tf 0 g) >>");
        var values = new Dictionary<string, string> { ["Name"] = "A", ["Second"] = "B" };
        foreach (byte[] saved in new[] {
            PdfFormFiller.FillFields(source, values),
            PdfIncrementalUpdater.UpdateFormFields(source, values, new PdfIncrementalFormFieldUpdateOptions { GenerateAppearanceStreams = true })
        }) {
            Dictionary<int, PdfIndirectObject> objects = Read(saved);
            int[] fonts = objects.Values.Select(static item => item.Value).OfType<PdfDictionary>()
                .Where(static item => item.Get<PdfName>("Subtype")?.Name == "Widget")
                .Select(widget => (PdfStream)objects[((PdfReference)((PdfDictionary)widget.Items["AP"]).Items["N"]).ObjectNumber].Value)
                .Select(static drawn => Assert.Single(((PdfDictionary)((PdfDictionary)drawn.Dictionary.Items["Resources"]).Items["Font"]).Items).Value)
                .Select(static item => Assert.IsType<PdfReference>(item).ObjectNumber).ToArray();
            Assert.Equal(2, fonts.Length);
            Assert.Equal(fonts[0], fonts[1]);
        }
    }

    [Fact]
    public void AFieldInheritsFromFarParentsAndStopsAtACycle() {
        Dictionary<int, PdfIndirectObject> objects = Read(Build("0", "/DA (/Form 10 Tf 0 g)", 100D, 20D));
        PdfDictionary widget = Widget(objects), parent = widget;
        for (int level = 0; level < 40; level++) {
            var next = new PdfDictionary();
            parent.Items["Parent"] = next;
            parent = next;
        }
        parent.Items["Parent"] = widget;
        Assert.True(PdfFormFiller.IsVariableTextWidget(objects, widget));
        widget.Items.Remove("FT");
        Assert.False(PdfFormFiller.IsVariableTextWidget(objects, widget));
        parent.Items["FT"] = new PdfName("Tx");
        widget.Items.Remove("T");
        var exceeded = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfFormFiller.TryCreateTransientWidgetAppearance(objects, widget, null, out _, maximumFieldDepth: 39));
        Assert.Equal(nameof(PdfReadLimits.MaxFormFieldDepth), exceeded.LimitName);
        Assert.Equal(40L, exceeded.Actual);
        Assert.True(PdfFormFiller.IsVariableTextWidget(objects, widget));
        Assert.True(PdfFormFiller.TryCreateTransientWidgetAppearance(objects, widget, (PdfDictionary)objects[5].Value, out PdfStream shown, maximumFieldDepth: 40));
        Assert.Contains("<30> Tj", PdfEncoding.Latin1GetString(shown.Data), StringComparison.Ordinal);
    }

    [Fact]
    public void WrappedTextKeepsTheLineThatPartlyFits() {
        // Baselines at 22.5, 10.5, -1.5 and -13.5 points: the box still shows most of the third line and none of the fourth.
        foreach (string path in AllPaths) {
            Assert.Equal(3, Regex.Matches(Draw(path, "0\n0\n0\n0", "/Ff 4096 /DA (/Form 10 Tf 0 g)", 100D, 34D), " Tj").Count);
        }
    }

    [Theory]
    [InlineData(0, 3)]
    [InlineData(1, 43)]
    [InlineData(2, 93)]
    public void CombCellsFollowTheAlignmentOfTheField(int alignment, double expected) {
        // One 4 point glyph in cells of 10 points: the first, fifth or last cell.
        string entries = "/Ff 16777216 /MaxLen 10 /DA (/Form 10 Tf 0 g) /Q " + alignment;
        foreach (string path in AllPaths) {
            Assert.Equal(expected, TextStart(Draw(path, "0", entries)), 2);
        }
    }

    [Theory]
    [MemberData(nameof(Paths))]
    public void AFieldHasOnlyTheBackgroundAndBorderItDeclares(string path) {
        Assert.DoesNotMatch(@"\bre\b", Draw(path, "0", "/DA (/Form 10 Tf 0 g)"));
        string content = Draw(path, "0", "/DA (/Form 10 Tf 0 g) /MK << /BG [0.5] /BC [0 1 1 0] >>");
        Assert.Matches(@"0\.50?\d? 0\.50?\d? 0\.50?\d? rg 0 0 100 20 re f", content);
        Assert.Contains("1 0 0 RG", content, StringComparison.Ordinal);
    }

    [Fact]
    public void AListIsDrawnAsRowsAlsoWhenItIsFlattened() {
        const string entries = "/FT /Ch /Opt [(0) (1) (2)] /DA (/Form 0 Tf 0 g)";
        // Without a scroll position a selection further down is brought into view.
        Assert.Contains("<32> Tj", Draw("display", "2", entries), StringComparison.Ordinal);
        // Nor is a selection cut off at the bottom of the box left there: 12 point rows fill 16 points once.
        Assert.DoesNotContain("<30> Tj", Draw("display", "1", "/FT /Ch /Opt [(0) (1) (2)] /DA (/Form 12 Tf 0 g)"), StringComparison.Ordinal);
        const string scrolled = entries + " /TI 1";
        string expected = Draw("display", "1", scrolled, 100D, 40D);
        // Filling scrolls to the selection. An automatic size is 12 points for a row, and the scroll position leaves the first option out.
        Assert.Equal(new[] { "31", "32" }, Regex.Matches(expected, @"/Form 12 Tf [^<]*<(\w+)> Tj").Cast<Match>().Select(static row => row.Groups[1].Value));
        Assert.Equal(expected, Draw("fill", "1", scrolled, 100D, 40D));
        Assert.Equal(expected, Draw("append", "1", scrolled, 100D, 40D));

        Dictionary<int, PdfIndirectObject> flattened = Read(PdfFormFiller.FlattenFields(Build("1", scrolled, 100D, 40D)));
        Assert.Contains(flattened.Values.Select(static item => item.Value).OfType<PdfStream>(),
            stream => PdfEncoding.Latin1GetString(OfficeIMO.Pdf.Filters.StreamDecoder.Decode(stream, flattened)) == expected);
    }

    [Theory]
    [MemberData(nameof(Paths))]
    public void ACompositeFontTheFieldNamesIsUsedBeforeOthers(string path) {
        // Both fonts can write the text; only their names and codes differ.
        static string Composite(string code) => "<< /Type /Font /Subtype /Type0 /BaseFont /Composite /Encoding /Identity-H /ToUnicode " + (code == "0001" ? "7" : "8") + " 0 R " +
            "/DescendantFonts [<< /Type /Font /Subtype /CIDFontType2 /BaseFont /Composite /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /DW 500 >>] >>";
        string content = Draw(path, "0", "/DR << /Font << /Helv " + Composite("0001") + " /Named " + Composite("0002") + " >> >> /DA (/Named 10 Tf 0 g)");
        Assert.Contains("/Named 10 Tf", content, StringComparison.Ordinal);
        Assert.Contains("<0002> Tj", content, StringComparison.Ordinal);
    }

    [Theory]
    [MemberData(nameof(Paths))]
    public void ACodeThatStandsForALongTextDoesNotStopTheField(string path) {
        string content = Draw(path, "0", "/DR << /Font << /Mapped << /Type /Font /Subtype /Type1 /BaseFont /Helvetica /ToUnicode 9 0 R >> >> >> /DA (/Mapped 10 Tf 0 g)");
        Assert.Contains("/Mapped 10 Tf", content, StringComparison.Ordinal);
        Assert.Contains("<30> Tj", content, StringComparison.Ordinal);
    }

    [Fact]
    public void ClearingABoxAddsTheOffDrawingTheFileLacks() {
        byte[] source = Build(string.Empty, "/FT /Btn /MK << /BC [0] >> /AS /Yes /AP << /N << /Yes 10 0 R >> >>", 20D, 20D);
        Dictionary<int, PdfIndirectObject> objects = Read(PdfIncrementalUpdater.UpdateFormFields(source, new Dictionary<string, string> { ["Name"] = "Off" },
            new PdfIncrementalFormFieldUpdateOptions { GenerateAppearanceStreams = true }));
        var states = (PdfDictionary)((PdfDictionary)Widget(objects).Items["AP"]).Items["N"];
        Assert.Equal(10, ((PdfReference)states.Items["Yes"]).ObjectNumber);
        Assert.Contains("RG", PdfEncoding.Latin1GetString(((PdfStream)objects[((PdfReference)states.Items["Off"]).ObjectNumber].Value).Data), StringComparison.Ordinal);
    }

    private static double TextStart(string content) =>
        double.Parse(Regex.Match(content, @"(-?[\d.]+) [\d.]+ Td").Groups[1].Value, CultureInfo.InvariantCulture);

    private static string Draw(string path, string value, string entries, double width = 100D, double height = 20D) {
        if (path == "display") {
            Dictionary<int, PdfIndirectObject> shown = Read(Build(value, entries, width, height));
            Assert.True(PdfFormFiller.TryCreateTransientWidgetAppearance(shown, Widget(shown),
                (PdfDictionary)shown[5].Value, out PdfStream drawn));
            return PdfEncoding.Latin1GetString(drawn.Data);
        }

        byte[] source = Build(string.Empty, entries, width, height);
        var values = new Dictionary<string, string> { ["Name"] = value };
        Dictionary<int, PdfIndirectObject> objects = Read(path == "fill"
            ? PdfFormFiller.FillFields(source, values)
            : PdfIncrementalUpdater.UpdateFormFields(source, values, new PdfIncrementalFormFieldUpdateOptions { GenerateAppearanceStreams = true }));
        var appearance = (PdfDictionary)Widget(objects).Items["AP"];
        var stream = (PdfStream)objects[((PdfReference)appearance.Items["N"]).ObjectNumber].Value;
        return PdfEncoding.Latin1GetString(OfficeIMO.Pdf.Filters.StreamDecoder.Decode(stream, objects));
    }

    private static Dictionary<int, PdfIndirectObject> Read(byte[] pdf) => PdfSyntax.ParseObjects(pdf).Map;

    private static PdfDictionary Widget(Dictionary<int, PdfIndirectObject> objects) => objects.Values.Select(static item => item.Value)
        .OfType<PdfDictionary>().Last(static item => item.Get<PdfName>("Subtype")?.Name == "Widget");

    private static string MapStream(params string[] mappings) {
        string digits = new('F', mappings[0].IndexOf('>') - 1);
        string map = "1 begincodespacerange <" + digits.Replace('F', '0') + "> <" + digits + "> endcodespacerange " + mappings.Length + " beginbfchar " + string.Join(" ", mappings) + " endbfchar";
        return "<< /Length " + map.Length + " >>\nstream\n" + map + "\nendstream";
    }

    private static byte[] Build(string value, string entries, double width, double height, string? second = null) {
        string hex = string.Concat(Encoding.BigEndianUnicode.GetBytes(value).Select(static item => item.ToString("X2", CultureInfo.InvariantCulture)));
        string[] objects = {
            "<< /Type /Catalog /Pages 2 0 R /AcroForm 5 0 R >>",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] /Resources << >> /Annots [4 0 R" + (second == null ? string.Empty : " 14 0 R") + "] >>",
            FormattableString.Invariant($"<< /Type /Annot /Subtype /Widget /P 3 0 R {(entries.Contains("/FT ") ? string.Empty : "/FT /Tx")} /T (Name) /V <FEFF{hex}> /Rect [10 10 {10 + width} {10 + height}] {entries} >>"),
            (second == null ? "<< /Fields [4 0 R]" : "<< /Fields [4 0 R 14 0 R]") + " /DR << /Font << /Form 6 0 R >> >> >>",
            Font,
            MapStream("<0001> <0030>"),
            MapStream("<0002> <0030>"),
            MapStream("<30> <0030>", "<31> <" + string.Concat(Enumerable.Repeat("0041", 40)) + ">"),
            "<< /Type /XObject /Subtype /Form /BBox [0 0 20 20] /Length 0 >>\nstream\n\nendstream",
            MapStream("<0001> <00660069>"),
            MapStream("<0001> <0030>", "<0002> <0020>"),
            MapStream("<0001> <0066000A0069>"),
            second ?? "null"
        };
        var pdf = new StringBuilder("%PDF-1.7\n");
        var offsets = new int[objects.Length];
        for (int index = 0; index < objects.Length; index++) {
            offsets[index] = pdf.Length;
            pdf.Append(index + 1).Append(" 0 obj\n").Append(objects[index]).Append("\nendobj\n");
        }
        int xref = pdf.Length;
        pdf.Append("xref\n0 ").Append(objects.Length + 1).Append("\n0000000000 65535 f \n");
        foreach (int offset in offsets) pdf.Append(offset.ToString("D10", CultureInfo.InvariantCulture)).Append(" 00000 n \n");
        pdf.Append("trailer\n<< /Size ").Append(objects.Length + 1).Append(" /Root 1 0 R >>\nstartxref\n").Append(xref).Append("\n%%EOF\n");
        return Encoding.ASCII.GetBytes(pdf.ToString());
    }
}
