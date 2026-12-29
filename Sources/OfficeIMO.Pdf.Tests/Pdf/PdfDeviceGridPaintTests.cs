using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests.Pdf {
    // Text, rules and borders painted on the grid of a fixed-resolution device.
    public sealed class PdfDeviceGridPaintTests {
        private static readonly PdfTextPlacement Grid = new(72D / 300D, WholeAdvances: false);

        [Fact]
        public void TextThatLeavesTheGridReturnsToTheSelectedFontSize() {
            var output = new System.Text.StringBuilder();
            PdfTextShowCommand Run(int rise) => new PdfGlyphRun(new[] { new PdfGlyphInfo(33, "A", 0, 600, 600, 0, rise) },
                System.Array.Empty<PdfTextEncodingDiagnostic>(), preserveGlyphUnicode: true).ToTextShowCommand().WithPinner(new GridPinner());
            var content = new ContentStreamBuilder(output).BeginText().Font("F1", 10D).TextMatrix(40, 400);
            content.ShowText(Run(0), 10D);
            Assert.EndsWith(" Tj\n", output.ToString());
            Assert.Contains("/F1 10.08 Tf", output.ToString());
            int gridText = output.Length;
            content.ShowText(Run(100), 10D).EndText();
            Assert.Contains("/F1 10 Tf", output.ToString().Substring(gridText));
        }

        // Sections of one document can have pages of different widths, and each measures its advances against its own.
        [Fact]
        public void WholeAdvancesAreMeasuredAgainstTheWidthOfTheirOwnPage() {
            var options = new PdfCreateOptions { TextPlacement = new PdfTextPlacement(72D / 600D, WholeAdvances: true), PageWidth = OfficeLength.Points(600D) };
            PdfCreateOptions landscape = options.Clone();
            landscape.PageWidth = OfficeLength.Points(800D);

            Assert.Equal(1D + 1D / 12000D, options.TextPlacement!.AdvanceScale, 12);
            Assert.Equal(1D + 1D / 16000D, landscape.TextPlacement!.AdvanceScale, 12);
        }

        // Word's PDF export of digits in 12 point Arial. Each advances by 56 steps of 1/600 inch where the font has 55.6, and the
        // difference is taken up one step at a time; the 19th digit would pass 1024 steps and starts a new measure.
        [Fact]
        public void WholeStepAdvancesFollowTheLayoutOneStepAtATime() {
            Assert.Equal("-2 -3 -3 6 -3 -3 6 -3 6 -3 -3 6 -3 6 -3 -3 6 -3 6 -3 -3 6 -3 -3", Adjustments(content => content.ShowText(Glyphs(new string('0', 24), 556), 12D)));
        }

        // The rounded adjustments leave the pen a little behind the grid. A new run, a hyphen and the text after it start on it.
        [Theory]
        [InlineData("00000", false, "-2 -3 -3 6 -3")]
        [InlineData("00000", true, "-2 -3 -3 4 -3")]
        [InlineData("000-0", false, "-2 -3 -3 4 -4")]
        public void RunsAndHyphensStartExactlyOnTheGrid(string text, bool newRun, string expected) {
            Assert.Equal(expected, Adjustments(content => {
                content.ShowText(Glyphs(text.Substring(0, 3), 556), 12D);
                if (newRun) content.RestartGlyphGrid();
                content.ShowText(Glyphs(text.Substring(3), 556), 12D);
            }));
        }

        // Justification widens a space by whole steps: 1.3 points are 11 of them, and the text after it stays on the grid.
        [Fact]
        public void JustifiedSpaceWidensByWholeSteps() {
            Assert.Equal("-2 -109", Adjustments(content => content.ShowText(Glyphs(" ", 500), 12D).TextMatrix(72D + 6D + 1.3D, 400D).ShowText(Glyphs("0", 500), 12D)));
        }

        // Imported leaders stand at whole multiples of the dot's own advance, which kerning between two dots doesn't change. The text behind them stays clear.
        [Fact]
        public void ImportedTabLeaderIsNotKerned() {
            var options = new PdfCreateOptions { UseFontUnitTextLayout = true };
            var style = new PdfParagraphStyle();
            style.AddTabStop(OfficeLength.Points(200D), leader: PdfTabLeaderStyle.Dots);
            options.FontFamily(new PdfEmbeddedFontFamily("Dots", ManagedTextShapingTestAssets.CreateFontWithKerning('.', '.', 300)));
            byte[] bytes = PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddRuns(new[] {
                PdfTextRun.Tab(PdfTabLeaderStyle.Dots).WithFeatureSettings(OfficeTextFeatureSettings.Default.With("kern", 1)), PdfTextRun.Create(".") }),
                style: style).ToBytes();
            using var pdf = PdfPigDocument.Open(bytes);
            double[] dots = pdf.GetPage(1).Letters.Select(letter => letter.StartBaseLine.X).ToArray();
            double advance = dots[1] - dots[0];
            Assert.All(Enumerable.Range(0, dots.Length - 1), index => Assert.Equal(Math.Round(dots[index] / advance) * advance, dots[index], 1));
            Assert.InRange(dots[dots.Length - 1] - dots[dots.Length - 2], advance - .01D, 2D * advance);
        }

        // The glyph that goes backwards is not on the grid, so the text after it moves by the exact distance and not by the space's whole steps.
        [Fact]
        public void TextBehindTheGridDoesNotMoveByTheWholeStepsOfAnEarlierSpace() {
            Assert.Equal("-2 -110.33333", Adjustments(content => content.ShowText(Glyphs(" ", 500), 12D).ShowText(Glyphs("1", -100), 12D)
                .TextMatrix(72D + 4.8D + 1.3D, 400D).ShowText(Glyphs("0", 500), 12D)));
        }

        // A letter page is written one step larger than it is, in steps of 1/3000 inch.
        [Fact]
        public void WrittenPositionsStretchAcrossThePage() {
            Assert.Equal(new[] { 72.024D, 540.1D, 612.12D }, new[] { 600D, 4500D, 5100D }.Select(line => Math.Round(WholeSteps.GetX(line, 612D), 3)));
            Assert.Equal(new[] { 792D, 667.3D, 0D }, new[] { 0D, 1039D, 6599D }.Select(line => Math.Round(WholeSteps.GetY(line, 792D), 3)));
        }

        // A shrunk page is written in steps that are coarse beside its rows. A rule still finds the row its text was written on.
        [Fact]
        public void WrittenRowsOfAShrunkPageAreFoundAgain() {
            var shrunk = new PdfTextPlacement(0.12D, WholeAdvances: true, 0.024D, 792D, PageScale: 0.8D, PageTop: 122.4D);
            double[] rows = Enumerable.Range(0, 10200).Select(row => (double)row).ToArray();
            Assert.Equal(rows.Select(Written), rows.Select(row => Written(shrunk.GetWrittenGridLine(Written(row), 1224D))));

            double Written(double row) => shrunk.GetY(row, 1224D);
        }

        private static readonly PdfTextPlacement WholeSteps = new(72D / 600D, WholeAdvances: true, 72D / 3000D, 612D);

        private static PdfTextShowCommand Glyphs(string text, int advance) => new PdfGlyphRun(
            text.Select(character => new PdfGlyphInfo(character, character.ToString(), 0, advance)).ToArray(),
            System.Array.Empty<PdfTextEncodingDiagnostic>(), preserveGlyphUnicode: true).ToTextShowCommand().WithPinner(new GridPinner(WholeSteps));

        // The numbers of the only show operator that text starting at the one inch margin is written with.
        private static string Adjustments(Action<ContentStreamBuilder> write) {
            var output = new System.Text.StringBuilder();
            var content = new ContentStreamBuilder(output).BeginText().Font("F1", 12D).TextMatrix(72, 400);
            write(content);
            string show = Assert.Single(output.ToString().Split('\n'), line => line.EndsWith("TJ", StringComparison.Ordinal));
            return string.Join(" ", System.Text.RegularExpressions.Regex.Matches(show, "(?<=[\\[>] ?)-?[0-9.]+").Cast<System.Text.RegularExpressions.Match>().Select(match => match.Value));
        }

        private sealed class GridPinner(PdfTextPlacement? placement = null) : IPdfGlyphTextPinner {
            public PdfTextPlacement? TextPlacement => placement ?? Grid;

            public double GetDesignWidth1000(int glyphId, int encodedWidth) => encodedWidth;

            public bool TryResolveCode(int glyphId, string unicodeText, out int code) {
                code = glyphId;
                return true;
            }
        }

        [Fact]
        public void TableOutlineHasFullCorners() {
            var style = new PdfTableStyle { HeaderRowCount = 0, BorderColor = OfficeColor.Black, BorderWidth = OfficeLength.Points(6D), RowSeparatorWidth = OfficeLength.Points(0D) };
            byte[] bytes = PdfDocument.Create(Options(300D, 200D, 20D))
                .Table(new[] { new[] { "Cell" } }, style: style).ToBytes();
            using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
            var sides = pdf.GetPage(1).Paths.Where(path => path.IsFilled).SelectMany(path => path)
                .Select(part => part.GetBoundingRectangle()!.Value).ToArray();
            sides = sides.Where(side => Math.Min(side.Width, side.Height) < 7D).ToArray();
            Assert.Equal(4, sides.Length);
            double left = sides.Min(side => side.Left), right = sides.Max(side => side.Right);
            double bottom = sides.Min(side => side.Bottom), top = sides.Max(side => side.Top);
            foreach ((double x, double y) in new[] { (left, bottom), (left, top), (right, bottom), (right, top) }) {
                double innerX = x == left ? x + 1D : x - 1D, innerY = y == bottom ? y + 1D : y - 1D;
                Assert.Contains(sides, side => side.Left < innerX && side.Right > innerX && side.Bottom < innerY && side.Top > innerY);
            }
        }

        // A tab belongs to the run it was typed in, so its underline continues that run's and not the one of the text after it.
        [Fact]
        public void UnderlinedTabKeepsTheGeometryOfItsOwnRun() {
            var style = new PdfParagraphStyle();
            style.AddTabStop(new PdfTabStop(OfficeLength.Points(100D)));
            byte[] bytes = PdfDocument.Create(Options(340D, 300D, 20D)).Paragraph(p => p.AddRuns(new[] {
                new PdfTextRun("A\t", underline: true, fontSize: OfficeLength.Points(24D)),
                new PdfTextRun("B", fontSize: OfficeLength.Points(8D))
            }), style: style).ToBytes();
            using var pdf = PdfPigDocument.Open(bytes);
            var rules = pdf.GetPage(1).Paths.Where(path => path.IsStroked || path.IsFilled)
                .Select(path => path.GetBoundingRectangle()!.Value).Where(rule => rule.Height < 5D).ToArray();
            Assert.Equal(20D, rules.Min(rule => rule.Left), 0);
            Assert.Equal(120D, rules.Max(rule => rule.Right), 0);
            Assert.Single(rules.Select(rule => Math.Round(rule.Bottom, 2)).Distinct());
        }

        // The footer's text ends 2 points below its baseline. On a 200.2 point page the grid paints a baseline of 2.05 points at 1.96.
        [Theory]
        [InlineData(2.05D, false)]
        [InlineData(8D, true)]
        public void FooterBoundsFollowThePaintedBaselineAndUnderline(double baseline, bool underline) {
            var report = new PdfConversionReport();
            PdfCreateOptions options = Options(300D, 200.2D, 40D).ReportDiagnosticsTo(report, "OfficeIMO.Tests");
            options.PageSetup.Footer.Offset = OfficeLength.Points(40D - baseline);
            // The font asks for its underline a whole em below the baseline.
            options.EmbedStandardFont(PdfStandardFont.Helvetica, ManagedTextShapingTestAssets.CreateDeepUnderlineFont(), "Deep Underline");
            PdfTextRun run = PdfTextRun.Create("AAAA", fontSize: OfficeLength.Points(10D));
            PdfDocument.Create(options).Footer(footer => footer.Text(text => text.Run(underline ? run.Underline() : run)))
                .Paragraph(paragraph => paragraph.AddText("AAAA")).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
            Assert.Contains(report.Warnings, warning => warning.Code == "header-footer-page-bounds-clipped" && warning.Source == "Footer");
        }

        private static PdfCreateOptions Options(double width, double height, double margin) => new() {
            PageSetup = {
                Size = new OfficePageSize(OfficeLength.Points(width), OfficeLength.Points(height)),
                Margins = { Left = OfficeLength.Points(margin), Right = OfficeLength.Points(margin), Top = OfficeLength.Points(margin), Bottom = OfficeLength.Points(margin) }
            },
            TextPlacement = Grid, DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = OfficeLength.Points(10D), CompressContentStreams = false
        };
    }
}

namespace OfficeIMO.TestAssets {
    internal static partial class ManagedTextShapingTestAssets {
        internal static byte[] CreateDeepUnderlineFont() {
            var post = new byte[32];
            WriteUInt16(post, 0, 3);
            WriteUInt16(post, 8, unchecked((ushort)-1000));
            WriteUInt16(post, 10, 50);
            return CreateFontFromCmap(CreateFormat12Cmap(new[] { (int)'A' }), includeTrailingMetric: true, ascender: 800, descender: -200,
                additionalTables: new System.Collections.Generic.List<(string Tag, byte[] Data)> { ("post", post) });
        }
    }
}
