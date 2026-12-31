using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using System.Text;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    private const string TypesetFraction =
        "<m:oMath><m:f><m:num><m:r><m:t>p</m:t></m:r></m:num><m:den><m:r><m:t>q</m:t></m:r></m:den></m:f></m:oMath>";

    [Fact]
    public void SaveAsPdf_SetsAFractionInTheLineAndKeepsItsReadableText() {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:r><w:t xml:space=\"preserve\">Before </w:t></w:r>" + TypesetFraction +
            "<w:r><w:t xml:space=\"preserve\"> after</w:t></w:r></w:p>");
        var options = new WordPdfExportOptions {
            PdfOptions = new PdfCreateOptions { TaggedStructureMode = PdfTaggedStructureMode.CatalogMarkers, CompressContentStreams = false }
        };
        byte[] bytes;
        OfficeConversionReport report;
        using (PdfDocument export = document.ToPdf(options, out report))
            bytes = export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        // Hosts without a mathematical font keep the reported linear text.
        if (report.Diagnostics.Any(item => item.Code == "native-equation-linear-text" && item.Message.Contains("no math font"))) return;
        Assert.DoesNotContain(report.Diagnostics, item => item.Code == "native-equation-linear-text");

        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var letters = pdf.GetPage(1).Letters;
        UglyToad.PdfPig.Content.Letter Find(string value) => letters.Single(letter => letter.Value.Normalize(NormalizationForm.FormKC) == value);
        double textBaseline = Find("B").StartBaseLine.Y;
        Assert.True(Find("p").StartBaseLine.Y > textBaseline + 1D, "The numerator stands above the text baseline.");
        Assert.True(Find("q").StartBaseLine.Y < textBaseline - 1D, "The denominator stands below the text baseline.");
        Assert.InRange(Find("p").Location.X, letters.First(letter => letter.Value == "e").Location.X, Find("a").Location.X);
        Assert.Contains("(p)/(q)", PdfDocument.Load(new MemoryStream(bytes)).ExtractText());
        string raw = Encoding.ASCII.GetString(bytes);
        Assert.Contains("/S /Formula", raw);
    }

    [Fact]
    public void SaveAsPdf_DrawsEachPartOfAnEquationInItsOwnColor() {
        const string word = "<w:rPr><w:color w:val=\"";
        string Run(string text, string? color) => "<m:r>" + (color == null ? "" : word + color + "\"/></w:rPr>") + "<m:t>" + text + "</m:t></m:r>";
        string equation = "<m:oMath>" + Run("a+", "FF0000") + "<m:f><m:fPr><m:ctrlPr>" + word + "0000FF\"/></w:rPr></m:ctrlPr></m:fPr><m:num>" + Run("b", null) +
            "</m:num><m:den>" + Run("c", "00FF00") + "</m:den></m:f></m:oMath>";
        Dictionary<string, (double, double, double)>? colors = Colors("<w:p><w:r><w:t>Z</w:t></w:r>" + equation + "</w:p>", out string strokes);
        if (colors == null) return;
        Assert.Equal((1D, 0D, 0D), colors["a"]);
        Assert.Equal((1D, 0D, 0D), colors["+"]);
        Assert.Equal(colors["Z"], colors["b"]);
        Assert.Equal((0D, 1D, 0D), colors["c"]);
        Assert.Contains("0 0 1 RG", strokes, StringComparison.Ordinal);

        // A tracked equation is drawn in the color of its reviewer.
        Dictionary<string, (double, double, double)> revised = Colors("<w:p><w:ins w:id=\"1\" w:author=\"Anna\">" + equation + "</w:ins></w:p>", out _, WordPdfMarkupView.Inline)!;
        Assert.Single(revised.Values.Distinct());
    }

    [Theory]
    [InlineData("<m:phant><m:phantPr/><m:e>{0}</m:e></m:phant>")]
    [InlineData("<m:func><m:fName/><m:e>{0}</m:e></m:func>")]
    [InlineData("<m:nary><m:naryPr><m:chr m:val=\"\"/></m:naryPr><m:sub/><m:sup/><m:e>{0}</m:e></m:nary>")]
    [InlineData("<m:borderBox><m:borderBoxPr><m:hideTop/><m:hideBot/><m:hideLeft/><m:hideRight/></m:borderBoxPr><m:e>{0}</m:e></m:borderBox>")]
    public void SaveAsPdf_KeepsTheColorOfContentInAStructureThatDrawsNothing(string structure) {
        string equation = structure.Replace("{0}", "<m:r><w:rPr><w:color w:val=\"FF0000\"/></w:rPr><m:t>x</m:t></m:r>");
        if (Colors("<w:p><m:oMath>" + equation + "</m:oMath></w:p>", out _) is not { } colors) return;
        Assert.Equal((1D, 0D, 0D), colors["x"]);
    }

    [Fact]
    public void FrameThatIsCrossedOutHasTheResolvedColorOfItsStructure() {
        // The value beside a theme color is what older applications show.
        const string color = "<w:rPr><w:color w:val=\"0000FF\" w:themeColor=\"accent1\"/></w:rPr>";
        using WordDocument document = LoadReviewMarkupDocument("<w:p><m:oMath><m:borderBox><m:borderBoxPr><m:strikeBLTR/><m:ctrlPr>" + color + "</m:ctrlPr></m:borderBoxPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:borderBox></m:oMath></w:p>");

        OfficeMathExpression strike = Assert.Single(Assert.Single(document.Equations).ToLayoutPieces(_ => OfficeColor.Red)).Expression;
        Assert.Equal(OfficeMathKind.Box, strike.Children[0].Kind);
        Assert.Equal(OfficeColor.Red, strike.Color);
        Assert.Equal(OfficeColor.Red, strike.Children[0].Color ?? strike.Color);
    }

    [Theory]
    [InlineData("{0}")]
    [InlineData("<w:p><w:r><w:t>S</w:t></w:r></w:p>{0}")]
    [InlineData("<w:tbl><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr>{0}</w:tc></w:tr></w:tbl><w:p/>")]
    public void SaveAsPdf_SmashedContentKeepsItsWholeInk(string body) {
        const string fraction = "<m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:f><m:num><m:r><m:t>b</m:t></m:r></m:num><m:den><m:r><m:t>c</m:t></m:r></m:den></m:f></m:den></m:f>";
        int? Ink(string content) {
            using WordDocument document = LoadReviewMarkupDocument(body.Replace("{0}", "<w:p><m:oMath><m:r><m:t>x</m:t></m:r>" + content + "</m:oMath><w:r><w:t>after</w:t></w:r></w:p>"));
            using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }, out OfficeConversionReport report);
            if (report.Diagnostics.Any(item => item.Code == "native-equation-linear-text" && item.Message.Contains("no math font"))) return null;
            byte[] pdf = export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
            Assert.Contains("after", PdfReadDocument.Open(pdf).ExtractText());
            OfficeRasterImage page = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf), scale: 3D);
            // The darkness of a thin line stays the same wherever it falls between the pixels.
            int ink = 0;
            for (int y = 0; y < page.Height; y++) for (int x = 0; x < page.Width; x++) if (page.GetPixel(x, y) is { A: > 0 } pixel) ink += (255 - pixel.R) * pixel.A / 255;
            return ink;
        }

        if (Ink(fraction) is not { } expected) return;
        Assert.InRange(Ink("<m:phant><m:phantPr><m:zeroAsc/><m:zeroDesc/></m:phantPr><m:e>" + fraction + "</m:e></m:phant>")!.Value, (int)(expected * 0.96D), (int)(expected * 1.04D));
    }

    [Fact]
    public void SaveAsPdf_SmashedContentDoesNotMakeItsLineTaller() {
        const string x = "<m:r><m:t>x</m:t></m:r>";
        const string tall = "<m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:f><m:num><m:r><m:t>b</m:t></m:r></m:num><m:den><m:r><m:t>c</m:t></m:r></m:den></m:f></m:den></m:f>";
        double? LineHeight(string content, params string[] shown) {
            using WordDocument document = LoadReviewMarkupDocument("<w:p><w:r><w:t>S</w:t></w:r></w:p><w:p><m:oMath>" + x + content + "</m:oMath></w:p><w:p><w:r><w:t>E</w:t></w:r></w:p>");
            using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }, out OfficeConversionReport report);
            if (report.Diagnostics.Any(item => item.Code == "native-equation-linear-text" && item.Message.Contains("no math font"))) return null;
            using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
            var letters = pdf.GetPage(1).Letters.ToDictionary(letter => letter.Value.Normalize(NormalizationForm.FormKC));
            Assert.All(shown, text => Assert.Contains(text, letters.Keys));
            return letters["S"].StartBaseLine.Y - letters["E"].StartBaseLine.Y;
        }

        if (LineHeight(string.Empty) is not { } plain) return;
        Assert.Equal(plain, LineHeight("<m:phant><m:phantPr><m:zeroAsc/><m:zeroDesc/></m:phantPr><m:e>" + tall + "</m:e></m:phant>", "a", "b", "c")!.Value, 2);
        Assert.True(LineHeight(tall) > plain + 3D);
    }

    private static Dictionary<string, (double, double, double)>? Colors(string body, out string content, WordPdfMarkupView? markup = null) {
        content = string.Empty;
        using WordDocument document = LoadReviewMarkupDocument(body);
        var options = new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = new PdfCreateOptions { CompressContentStreams = false } };
        if (markup is { } view) options.Markup = view;
        using PdfDocument export = document.ToPdf(options, out OfficeConversionReport report);
        if (report.Diagnostics.Any(item => item.Code == "native-equation-linear-text" && item.Message.Contains("no math font"))) return null;
        byte[] bytes = export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        content = Encoding.ASCII.GetString(bytes);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        return pdf.GetPage(1).Letters.Where(letter => letter.Value.Trim().Length > 0).GroupBy(letter => letter.Value.Normalize(NormalizationForm.FormKC)).ToDictionary(group => group.Key, group => {
            var (red, green, blue) = group.First().Color.ToRGBValues();
            return ((double)red, (double)green, (double)blue);
        });
    }

    [Fact]
    public void SaveAsPdf_KeepsAnEquationBesideAnEmptyRun() {
        using WordDocument document = LoadReviewMarkupDocument("<w:p><w:r><w:t></w:t></w:r><m:oMathPara>" + TypesetFraction + "</m:oMathPara></w:p>");
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions(), out _);

        byte[] bytes = export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        Assert.Contains("(p)/(q)", PdfDocument.Load(new MemoryStream(bytes)).ExtractText());
    }

    [Fact]
    public void SaveAsPdf_ReportsEquationsLeftAsTextWhenNoMathFontMayBeUsed() {
        using WordDocument document = LoadReviewMarkupDocument("<w:p>" + TypesetFraction + "</w:p>");
        var pdfOptions = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { PdfOptions = pdfOptions }, out OfficeConversionReport report);
        OfficeDiagnostic diagnostic = Assert.Single(report.Diagnostics, item => item.Code == "native-equation-linear-text");
        Assert.Equal(OfficeConversionLossKind.Approximation, diagnostic.LossKind);
        Assert.Contains("(p)/(q)", export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }) is { } bytes
            ? PdfDocument.Load(new MemoryStream(bytes)).ExtractText() : string.Empty);
    }

    [Fact]
    public void SaveAsPdf_BreaksALongEquationAtItsOperators() {
        // About twice the 468 points a line holds.
        string equation = "<m:oMath><m:r><m:t>y=" + string.Join("+", Enumerable.Repeat("abcdefgh", 16)) + "</m:t></m:r></m:oMath>";
        List<(double Left, double Baseline, string Text)>? display = EquationLines("<w:p><m:oMathPara><m:oMathParaPr><m:jc m:val=\"left\"/></m:oMathParaPr>" + equation + "</m:oMathPara></w:p>");
        if (display == null) return;
        // A display equation continues with the operator, indented by an inch; one in a line of text leaves the operator behind.
        Assert.True(display.Count > 1);
        Assert.InRange(display[0].Left, 71D, 74D);
        Assert.All(display.Skip(1), line => Assert.InRange(line.Left, 143D, 147D));
        Assert.All(display.Skip(1), line => Assert.StartsWith("+", line.Text, StringComparison.Ordinal));

        List<(double Left, double Baseline, string Text)> inline = EquationLines("<w:p><w:r><w:t xml:space=\"preserve\">Text </w:t></w:r>" + equation + "</w:p>")!;
        Assert.True(inline.Count > 1);
        Assert.All(inline.Take(inline.Count - 1), line => Assert.EndsWith("+", line.Text, StringComparison.Ordinal));
        Assert.All(inline, line => Assert.InRange(line.Left, 71D, 74D));
    }

    // Word breaks a bracket with one content at the operators in it, and an operator outside the brackets comes first.
    [Fact]
    public void SaveAsPdf_BreaksAnEquationInsideABracketThatIsWiderThanTheLine() {
        string Sum(int count) => "<m:r><m:t>" + string.Join("+", Enumerable.Repeat("abcdefgh", count)) + "</m:t></m:r>";
        string Bracket(string content) => "<m:d><m:e>" + content + "</m:e></m:d>";
        string Display(string content) => "<w:p><m:oMathPara><m:oMathParaPr><m:jc m:val=\"left\"/></m:oMathParaPr><m:oMath>" + content + "</m:oMath></m:oMathPara></w:p>";
        List<(double Left, double Baseline, string Text)>? wide = EquationLines(Display("<m:r><m:t>y=</m:t></m:r>" + Bracket(Sum(16))));
        if (wide == null) return;
        Assert.True(wide.Count > 1);
        Assert.StartsWith("y=(abcdefgh+", wide[0].Text, StringComparison.Ordinal);
        Assert.All(wide.Skip(1), line => Assert.StartsWith("+", line.Text, StringComparison.Ordinal));
        Assert.EndsWith(")", wide[wide.Count - 1].Text, StringComparison.Ordinal);

        List<(double Left, double Baseline, string Text)> outside = EquationLines(Display(Bracket(Sum(5)) + "<m:r><m:t>+</m:t></m:r>" + Bracket(Sum(5))))!;
        Assert.Equal(2, outside.Count);
        Assert.StartsWith("+(", outside[1].Text, StringComparison.Ordinal);

        // A line break of the document before the brackets stays, also when the bracket at the line start is split twice.
        string broken = "<m:r><m:t>y=</m:t></m:r><m:r><w:br/></m:r>" + Bracket(Bracket(Sum(16)));
        foreach (string paragraph in new[] { "<w:p><w:r><w:t xml:space=\"preserve\">Text </w:t></w:r><m:oMath>" + broken + "</m:oMath></w:p>", Display(broken) }) {
            List<(double Left, double Baseline, string Text)> lines = EquationLines(paragraph)!;
            Assert.EndsWith("y=", lines[0].Text, StringComparison.Ordinal);
            Assert.StartsWith("((abcdefgh", lines[1].Text, StringComparison.Ordinal);
        }
    }

    // Word lets these run off the page. The PDF keeps every argument on it, at full size.
    [Fact]
    public void SaveAsPdf_KeepsTheArgumentsOfAWideFunctionOnThePage() {
        string arguments = string.Concat(Enumerable.Range(1, 60).Select(index => "<m:e><m:r><m:t>w" + index + "</m:t></m:r></m:e>"));
        string body = "<w:p><m:oMathPara><m:oMath><m:d><m:dPr><m:sepChr m:val=\",\"/></m:dPr>" + arguments + "</m:d></m:oMath></m:oMathPara></w:p>";
        List<(double Left, double Baseline, string Text)>? lines = EquationLines(body);
        if (lines == null) return;
        Assert.Equal("(" + string.Join(",", Enumerable.Range(1, 60).Select(index => "w" + index)) + ")", string.Concat(lines.Select(line => line.Text)));
        Assert.True(lines[0].Baseline - lines[1].Baseline > 11D);
        using PdfPigDocument pdf = OpenEquations(body)!;
        Assert.All(pdf.GetPage(1).Letters, letter => Assert.InRange(letter.EndBaseLine.X, 72D, 540.5D));
    }

    // A piece may be split again. The text for copying neither loses nor repeats a character, also where linear text adds
    // parentheses that no part of the equation shows, as around the square bracket of this function.
    [Fact]
    public void EquationTextSurvivesSplittingBracketsTwice() {
        string Bracket(string content) => "<m:d><m:e>" + content + "</m:e></m:d>";
        const string sum = "<m:r><m:t>a+b</m:t></m:r>", list = "<m:d><m:dPr><m:sepChr m:val=\",\"/></m:dPr><m:e>" + sum + "</m:e><m:e>" + sum + "</m:e></m:d>";
        string power = "<m:sSup><m:e>" + Bracket(sum + "<m:r><m:t>+</m:t></m:r>" + list) + "</m:e><m:sup><m:r><m:t>n+1</m:t></m:r></m:sup></m:sSup>";
        using WordDocument document = LoadReviewMarkupDocument("<w:p><m:oMath><m:func><m:fName><m:r><m:t>f</m:t></m:r></m:fName><m:e>" + Bracket(power + "<m:r><m:t>+</m:t></m:r>" + list).Replace("<m:d><m:e><m:sSup>", "<m:d><m:dPr><m:begChr m:val=\"[\"/><m:endChr m:val=\"]\"/></m:dPr><m:e><m:sSup>") + "</m:e></m:func></m:oMath></w:p>");
        WordEquation equation = Assert.Single(document.Equations);
        Assert.StartsWith("f([", equation.Text, StringComparison.Ordinal);
        IReadOnlyList<WordEquationLayoutPiece> pieces = equation.ToLayoutPieces();
        for (int round = 0; round < 4; round++) {
            Assert.Equal(equation.Text, string.Concat(pieces.Select(piece => piece.Text)));
            pieces = pieces.SelectMany(piece => piece.GetParts() is { Count: > 0 } parts ? parts : new[] { piece }).ToArray();
        }
        Assert.True(pieces.Count > 6);
    }

    // The stops of a paragraph are no tabs in its text.
    [Fact]
    public void SaveAsPdf_KeepsTheTextBeforeATabInPlaceBesideAnEquation() {
        List<(double Left, double Baseline, string Text)>? lines = EquationLines("<w:p><w:pPr><w:tabs><w:tab w:val=\"center\" w:pos=\"4500\"/></w:tabs></w:pPr>" +
            "<w:r><w:t>Left</w:t></w:r><w:r><w:tab/></w:r>" + TypesetFraction + "</w:p>");
        if (lines == null) return;
        Assert.InRange(lines.Min(line => line.Left), 71D, 74D);
    }

    [Fact]
    public void SaveAsPdf_BreaksALongEquationInATableCellAtTheCellWidth() {
        string paragraph = "<w:p><m:oMathPara><m:oMathParaPr><m:jc m:val=\"left\"/></m:oMathParaPr><m:oMath><m:r><m:t>y=" +
            string.Join("+", Enumerable.Repeat("abcdefgh", 4)) + "</m:t></m:r></m:oMath></m:oMathPara></w:p>";
        List<(double Left, double Baseline, string Text)>? cell = EquationLines("<w:tbl><w:tblPr><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid>" +
            "<w:gridCol w:w=\"4000\"/><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>" + paragraph +
            "</w:tc><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl><w:p/>");
        if (cell == null) return;
        // The equation fits a line of the page but not the 200 points of its cell.
        Assert.Single(EquationLines(paragraph)!);
        Assert.True(cell.Count > 1);
        Assert.All(cell.Skip(1), line => Assert.StartsWith("+", line.Text, StringComparison.Ordinal));
        // Full-size lines stand at least a line of 11-point text apart; a shrunk equation stays on one.
        Assert.True(cell[0].Baseline - cell[1].Baseline > 11D);

        // A fixed table that is wider than its grid stretches the cell, so the equation stays whole.
        Assert.Single(EquationLines("<w:tbl><w:tblPr><w:tblW w:w=\"9000\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>" +
            "<w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>" + paragraph + "</w:tc></w:tr></w:tbl><w:p/>")!);
    }

    [Fact]
    public void SaveAsPdf_BreaksAtAManualBreakOnlyWhenTheEquationIsTooLong() {
        const string manual = "<m:r><m:rPr><m:brk/></m:rPr><m:t>+</m:t></m:r>";
        string Equation(string rest) => "<w:p><m:oMathPara><m:oMath><m:r><m:t>y=a</m:t></m:r>" + manual + "<m:r><m:t>" + rest + "</m:t></m:r></m:oMath></m:oMathPara></w:p>";
        List<(double Left, double Baseline, string Text)>? fits = EquationLines(Equation("b"));
        if (fits == null) return;
        Assert.Single(fits);
        List<(double Left, double Baseline, string Text)> wraps = EquationLines(Equation(string.Join("+", Enumerable.Repeat("abcdefgh", 10))))!;
        Assert.Equal("y=a", wraps[0].Text);
        Assert.StartsWith("+abcdefgh", wraps[1].Text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_AlignsByAnAmpersandOnlyInAnEquationArray() {
        List<(double Left, double Baseline, string Text)>? literal = EquationLines("<w:p><m:oMathPara><m:oMath><m:r><m:t>a&amp;b</m:t></m:r></m:oMath></m:oMathPara></w:p>");
        if (literal == null) return;
        Assert.Equal("a&b", Assert.Single(literal).Text);
        List<(double Left, double Baseline, string Text)> array = EquationLines("<w:p><m:oMathPara><m:oMath><m:eqArr><m:e><m:r><m:t>abc&amp;=d</m:t></m:r></m:e>" +
            "<m:e><m:r><m:t>e&amp;=f</m:t></m:r></m:e></m:eqArr></m:oMath></m:oMathPara></w:p>")!;
        Assert.Equal(new[] { "abc=d", "e=f" }, array.Select(line => line.Text));
        Assert.True(array[1].Left > array[0].Left + 5D, "The shorter left side ends at the same alignment point.");
    }

    [Fact]
    public void SaveAsPdf_AlignsTheColumnsOfAnAuthoredEquationArray() {
        string array = WordMathMarkup.ToOmml(OfficeIMO.Drawing.OfficeMath.EquationArray(2, 2,
            OfficeIMO.Drawing.OfficeMath.Identifier("abcdef"), OfficeIMO.Drawing.OfficeMath.Identifier("g"),
            OfficeIMO.Drawing.OfficeMath.Identifier("h"), OfficeIMO.Drawing.OfficeMath.Identifier("ijklmn")), display: true);
        List<(double Left, double Baseline, string Text)>? lines = EquationLines("<w:p>" + array + "</w:p>");
        if (lines == null) return;
        Assert.Equal(new[] { "abcdefg", "hijklmn" }, lines.Select(line => line.Text));
        // Centred rows would start almost together; aligned ones end their first column at the same point.
        Assert.True(lines[1].Left > lines[0].Left + 20D);
    }

    [Fact]
    public void SaveAsPdf_AlignsARowThatEndsAtItsAlignmentPoint() {
        List<(double Left, double Baseline, string Text)>? Rows(string second) => EquationLines("<w:p><m:oMathPara><m:oMath><m:eqArr><m:e><m:r><m:t>b&amp;=cdefghijkl</m:t></m:r></m:e>" +
            "<m:e><m:r><m:t>" + second + "</m:t></m:r></m:e></m:eqArr></m:oMath></m:oMathPara></w:p>");
        List<(double Left, double Baseline, string Text)>? marked = Rows("a&amp;");
        if (marked == null) return;
        Assert.InRange(marked[1].Left, marked[0].Left - 3D, marked[0].Left + 3D);
        List<(double Left, double Baseline, string Text)> unmarked = Rows("a")!;
        Assert.True(unmarked[1].Left > unmarked[0].Left + 20D);
        // The empty side after the marker takes no height.
        List<(double Left, double Baseline, string Text)> full = Rows("a&amp;=c")!;
        Assert.Equal(full[0].Baseline - full[1].Baseline, marked[0].Baseline - marked[1].Baseline, 1);
    }

    [Fact]
    public void SaveAsPdf_CentresARowWithoutMarkersOverTheFirstPairOfColumns() {
        List<(double Left, double Baseline, string Text)>? lines = EquationLines("<w:p><m:oMathPara><m:oMath><m:eqArr>" +
            "<m:e><m:r><m:t>a&amp;=b&amp;cccccccccccc&amp;=dddddddddddd</m:t></m:r></m:e><m:e><m:r><m:t>x</m:t></m:r></m:e></m:eqArr></m:oMath></m:oMathPara></w:p>");
        if (lines == null) return;
        // "a=b" is about 25 points wide and the whole array well over 100.
        Assert.InRange(lines[1].Left, lines[0].Left + 2D, lines[0].Left + 20D);
    }

    [Fact]
    public void SaveAsPdf_KeepsAnEnormousIrregularMatrixAsReportedText() {
        string cells = string.Concat(Enumerable.Repeat("<m:e><m:r><m:t>1</m:t></m:r></m:e>", 200));
        string rows = string.Concat(Enumerable.Repeat("<m:mr><m:e/></m:mr>", 200));
        using WordDocument document = LoadReviewMarkupDocument("<w:p><m:oMath><m:m><m:mr>" + cells + "</m:mr>" + rows + "</m:m></m:oMath></w:p>");
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions(), out OfficeConversionReport report);
        Assert.Single(report.Diagnostics, item => item.Code == "native-equation-linear-text");
    }

    [Theory]
    [InlineData("", "")]
    [InlineData("<w:ins w:id=\"1\" w:author=\"Anna\">", "</w:ins>")]
    public void EnormousEquationArrayIsNotLaidOut(string open, string close) {
        string row = "<m:e><m:r>" + open + "<m:t>" + string.Concat(Enumerable.Repeat("&amp;", 100)) + "</m:t>" + close + "</m:r></m:e>";
        using WordDocument document = LoadReviewMarkupDocument("<w:p><m:oMath><m:eqArr>" + string.Concat(Enumerable.Repeat(row, 101)) + "</m:eqArr></m:oMath></w:p>");
        Assert.Empty(Assert.Single(document.Equations).ToLayoutPieces());
    }

    [Fact]
    public void SaveAsPdf_SpreadsAnArrayWithMaximumDistributionOverTheLine() {
        const string rows = "<m:e><m:r><m:t>x=1</m:t></m:r></m:e><m:e><m:r><m:t>y=2</m:t></m:r></m:e></m:eqArr></m:oMath><w:r><w:t>After</w:t></w:r></w:p>";
        List<(double Left, double Baseline, string Text)>? spread = EquationLines(
            "<w:p><m:oMath><m:eqArr><m:eqArrPr><m:maxDist m:val=\"1\"/></m:eqArrPr>" + rows);
        if (spread == null) return;
        // The array takes the whole line, centred, and the text after it goes to the next one.
        Assert.Equal(new[] { "x=1", "y=2", "After" }, spread.Select(line => line.Text));
        Assert.InRange(spread[0].Left, 280D, 306D);
        Assert.InRange(spread[2].Left, 71D, 74D);
        List<(double Left, double Baseline, string Text)> beside = EquationLines("<w:p><m:oMath><m:eqArr>" + rows)!;
        Assert.InRange(beside[0].Left, 71D, 74D);
    }

    [Fact]
    public void SaveAsPdf_CentresAnInlineEquationThatStandsAloneInItsParagraph() {
        const string equation = "<m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath>";
        List<(double Left, double Baseline, string Text)>? alone = EquationLines("<w:p>" + equation + "</w:p>");
        if (alone == null) return;
        Assert.InRange(Assert.Single(alone).Left, 280D, 306D);
        Assert.InRange(Assert.Single(EquationLines("<w:p>" + equation + "<w:r><w:t xml:space=\"preserve\"> </w:t></w:r></w:p>")!).Left, 71D, 74D);
    }

    // Each level that can't stretch its fence is laid out another way once, not twice for every level around it.
    [Fact]
    public void NestedListsWithoutAStretchyFenceAreLaidOutInLinearTime() {
        const int depth = 60;
        string open = string.Concat(Enumerable.Repeat("<m:d><m:dPr><m:begChr m:val=\"a\"/><m:sepChr m:val=\"|\"/><m:endChr m:val=\"b\"/></m:dPr><m:e>", depth));
        string close = string.Concat(Enumerable.Repeat("</m:e><m:e><m:r><m:t>y</m:t></m:r></m:e></m:d>", depth));
        List<(double Left, double Baseline, string Text)>? lines = EquationLines("<w:p><m:oMath>" + open + "<m:r><m:t>x</m:t></m:r>" + close + "</m:oMath></w:p>");
        if (lines != null) Assert.NotEmpty(lines);
    }

    // A list number is text beside the equation, so the paragraph keeps its place at the left.
    [Theory]
    [InlineData("<m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath>")]
    [InlineData("<m:oMathPara><m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath></m:oMathPara>")]
    public void SaveAsPdf_NumberedEquationStaysInTheLine(string equation) {
        using PdfPigDocument pdf = RenderTextFlow("<w:p xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><w:pPr><w:numPr>" +
            "<w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr>" + equation + "</w:p>", string.Format(TextFlowDefaults, string.Empty));
        var number = pdf.GetPage(1).Letters.OrderBy(letter => letter.Location.X).First();
        var first = Assert.Single(pdf.GetPage(1).Letters, letter => letter.Value.Normalize(NormalizationForm.FormKC) == "x");
        Assert.InRange(first.Location.X, number.Location.X + 5D, 115D);
        Assert.InRange(first.StartBaseLine.Y - number.StartBaseLine.Y, -1D, 1D);
    }

    [Fact]
    public void SaveAsPdf_SetsTheBarBetweenTheFenceAndItsPartsWithoutSpace() {
        List<(double Left, double Baseline, string Text)>? bar = EquationLines(FencedPair(string.Empty));
        if (bar == null) return;
        // The same bar as a relation in the formula keeps its space on both sides.
        List<(double Left, double Baseline, string Text)> relation = EquationLines(FencedPair("<m:sepChr m:val=\"\u2223\"/>"))!;
        Assert.True(Width(bar) < Width(relation) - 4D, $"{Width(bar)} against {Width(relation)}");

        static string FencedPair(string separator) => "<w:p><m:oMathPara><m:oMathParaPr><m:jc m:val=\"right\"/></m:oMathParaPr><m:oMath><m:d><m:dPr>" + separator +
            "</m:dPr><m:e><m:r><m:t>x</m:t></m:r></m:e><m:e><m:r><m:t>y</m:t></m:r></m:e></m:d></m:oMath></m:oMathPara></w:p>";
        // The equation ends at the right margin.
        static double Width(List<(double Left, double Baseline, string Text)> lines) => 540D - lines.Min(line => line.Left);
    }

    [Theory]
    [InlineData("top", "top", true)]
    [InlineData("bot", "bot", true)]
    [InlineData("top", "bot", false)]
    [InlineData("bot", "top", false)]
    public void SaveAsPdf_SetsTheBaseOfAGroupCharacterAsItsLabelWhenTheCharacterStandsOnTheLine(string position, string alignment, bool label) {
        string body = "<w:p><m:oMathPara><m:oMath><m:r><m:t>a</m:t></m:r><m:groupChr><m:groupChrPr><m:chr m:val=\"\u2192\"/><m:pos m:val=\"" + position +
            "\"/><m:vertJc m:val=\"" + alignment + "\"/></m:groupChrPr><m:e><m:r><m:t>xyz</m:t></m:r></m:e></m:groupChr></m:oMath></m:oMathPara></w:p>";
        List<(double Left, double Baseline, string Text)>? lines = EquationLines(body);
        if (lines == null) return;
        // The arrow can stand among the letters under it, depending on the font.
        double line = lines.Single(item => item.Text.Contains('a')).Baseline, text = lines.Single(item => item.Text.Contains('x')).Baseline;
        // The label hangs below an arrow above it, and stands above an arrow below it.
        if (!label) Assert.Equal(line, text, 1);
        else if (position == "top") Assert.True(text < line - 3D);
        else Assert.True(text > line + 3D);
    }

    private static List<(double Left, double Baseline, string Text)>? EquationLines(string body) {
        using PdfPigDocument? pdf = OpenEquations(body);
        if (pdf == null) return null;
        // Word raises a bracket a little above the baseline of its line, by an amount that depends on the font.
        const double SameLine = 1.5D;
        var lines = new List<List<UglyToad.PdfPig.Content.Letter>>();
        foreach (UglyToad.PdfPig.Content.Letter letter in pdf.GetPage(1).Letters.OrderByDescending(letter => letter.StartBaseLine.Y)) {
            if (lines.Count == 0 || lines[lines.Count - 1].Last().StartBaseLine.Y - letter.StartBaseLine.Y > SameLine) lines.Add(new List<UglyToad.PdfPig.Content.Letter>());
            lines[lines.Count - 1].Add(letter);
        }
        return lines.Select(line => (line.Min(letter => letter.Location.X), line[line.Count / 2].StartBaseLine.Y, string.Concat(line.OrderBy(letter => letter.Location.X)
            .Select(letter => letter.Value.Normalize(NormalizationForm.FormKC))).Trim())).ToList();
    }

    private static PdfPigDocument? OpenEquations(string body) {
        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }, out OfficeConversionReport report);
        // Hosts without a mathematical font keep the reported linear text.
        if (report.Diagnostics.Any(item => item.Code == "native-equation-linear-text" && item.Message.Contains("no math font"))) return null;
        Assert.DoesNotContain(report.Diagnostics, item => item.Code == "native-equation-linear-text");
        return PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
    }
}
