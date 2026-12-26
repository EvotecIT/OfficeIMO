using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using UglyToad.PdfPig.Content;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests.Pdf {
    // The generated body font has the printable ASCII characters and no other space, so nothing depends on installed fonts.
    public sealed class PdfUncoveredSpaceTests {
        private const double Size = 12D;

        [Theory]
        [InlineData('\u2000', 500)]
        [InlineData('\u2001', 1000)]
        [InlineData('\u2002', 500)]
        [InlineData('\u2003', 1000)]
        [InlineData('\u2004', 333)]
        [InlineData('\u2005', 250)]
        [InlineData('\u2006', 167)]
        [InlineData('\u2008', 500)] // The width of the body font's full stop.
        [InlineData('\u2009', 200)]
        [InlineData('\u200A', 100)]
        [InlineData('\u205F', 222)]
        [InlineData('\u3000', 1000)]
        public void AnUncoveredSpaceKeepsItsWidthAndPaintsNothing(char space, int width) {
            byte[] bytes = Export(BodyFont(), pdf => pdf.Content.Paragraph("A" + space + "B"));
            Letter[] letters = Read(bytes);

            Assert.Equal(new[] { "A", space.ToString(), "B" }, letters.Select(letter => letter.Value));
            Assert.Equal(width * Size / 1000D, letters[2].StartBaseLine.X - letters[0].EndBaseLine.X, 2);
            const double scale = 4D;
            OfficeRasterImage page = OfficeRasterImageDecoder.Decode(PdfPageImageRenderer.RenderPageAsPng(bytes, 1, scale));
            bool HasInk(double left, double right) =>
                Enumerable.Range((int)Math.Ceiling(left * scale) + 1, Math.Max(1, (int)((right - left) * scale) - 3))
                    .Any(x => Enumerable.Range(0, page.Height).Any(y => page.GetPixel(x, y).R < 250));
            Assert.True(HasInk(letters[0].StartBaseLine.X, letters[0].EndBaseLine.X), "The letter before the space is painted.");
            Assert.False(HasInk(letters[0].EndBaseLine.X, letters[2].StartBaseLine.X), "The space paints nothing.");
        }

        public static TheoryData<string, Action<PdfDocument>> Places => new() {
            { "paragraph", pdf => pdf.Content.Paragraph("Alpha\u3000Beta") },
            { "only spaces", pdf => { pdf.Content.Paragraph("\u3000\u3000"); pdf.Content.Paragraph("Next"); } },
            { "beside a fallback character", pdf => pdf.Content.Paragraph("Alpha\u3000\u4E2D\u3000\u3000Beta") },
            { "bold", pdf => pdf.Content.Paragraph(paragraph => paragraph.AddRuns(new[] { new PdfTextRun("Alpha\u3000Beta", bold: true, underline: true) })) },
            { "heading", pdf => pdf.H1("Alpha\u3000Beta") },
            { "list", pdf => pdf.Content.NumberedList(new[] { "Alpha\u3000Beta" }) },
            { "table", pdf => pdf.Content.Table(new[] { new[] { "Alpha\u3000Beta", "Other" } }) },
            { "header and footer", pdf => {
                pdf.Header(header => header.Text("Alpha\u3000Beta"));
                pdf.Footer(footer => footer.Text("Gamma\u3000Delta"));
                pdf.Content.Paragraph("Body");
            } }
        };

        [Theory]
        [MemberData(nameof(Places))]
        public void AnUncoveredSpaceIsLaidOutAsIfTheFontHadIt(string place, Action<PdfDocument> compose) =>
            AssertSameLayout(Export(BodyFont('\u3000'), compose), Export(BodyFont(), compose), place);

        [Fact]
        public void LinesBreakAfterAnUncoveredWideSpaceWhichHangsPastTheirEnd() {
            string text = string.Join("\u3000", Enumerable.Repeat("Alphabet", 30)) + "\u3000\u3000\u3000";
            Action<PdfDocument> compose = pdf => pdf.Content.Paragraph(text, style: new PdfParagraphStyle { TextWhitespaceMode = PdfTextWhitespaceMode.Preserve });

            byte[] actual = Export(BodyFont(), compose);

            AssertSameLayout(Export(BodyFont('\u3000'), compose), actual, "wrapped");
            Letter[][] lines = Read(actual).GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 1)).Select(line => line.ToArray()).ToArray();
            Assert.True(lines.Length > 1);
            Assert.All(lines, line => Assert.Equal("A", line[0].Value));
        }

        [Fact]
        public void AFallbackFontThatHasTheSpaceIsPreferred() {
            byte[] fallback = ManagedTextShapingTestAssets.CreateSpacedFont(700, 0x3000, 0x4E2D);

            Letter[] letters = Read(Export(BodyFont(), pdf => pdf.Content.Paragraph("A\u3000B"), fallback));

            Assert.Equal(0.7D * Size, letters[2].StartBaseLine.X - letters[0].EndBaseLine.X, 2);
        }

        [Fact]
        public void ARunOfSpacesCanBeReusedForOtherText() {
            var spaces = new PdfTextRun("\u3000\u3000");
            Export(BodyFont(), pdf => pdf.Content.Paragraph(paragraph => paragraph.AddRuns(new[] { spaces })));

            Letter[] letters = Read(Export(BodyFont(), pdf => pdf.Content.Paragraph(paragraph => paragraph.AddRuns(new[] { spaces.WithText("AB") }))));

            Assert.Equal("AB", string.Concat(letters.Select(letter => letter.Value)));
            Assert.All(letters, letter => Assert.Equal(Size / 2D, letter.Width, 2));
        }

        private static byte[] BodyFont(params int[] spaces) =>
            ManagedTextShapingTestAssets.CreateSpacedFont(1000, Enumerable.Range(32, 95).Concat(spaces).ToArray());

        private static byte[] Export(byte[] font, Action<PdfDocument> compose, byte[]? fallback = null) {
            PdfCreateOptions options = PdfCreateOptions.CreateConversionSnapshot(null);
            options.DefaultFontSize = OfficeLength.Points(Size);
            options.RegisterFontFamily(PdfStandardFont.Helvetica, new PdfEmbeddedFontFamily("Body", font));
            options.DefaultFont = options.HeaderFont = options.FooterFont = PdfStandardFont.Helvetica;
            options.RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(new[] {
                new PdfEmbeddedFontFallbackCandidate("Ideograph", fallback ?? ManagedTextShapingTestAssets.CreateSpacedFont(1000, 0x4E2D))
            }));
            var report = new PdfConversionReport();
            options.ReportDiagnosticsTo(report);
            using PdfDocument document = PdfDocument.Create(options);
            compose(document);
            // A blank space loses nothing, so even the strictest policy accepts it.
            byte[] bytes = document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Fail });
            Assert.False(report.HasLoss);
            return bytes;
        }

        private static Letter[] Read(byte[] bytes) {
            using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
            return pdf.GetPage(1).Letters.ToArray();
        }

        private static void AssertSameLayout(byte[] expected, byte[] actual, string place) {
            static string[] Positions(byte[] pdf) => Read(pdf).Select(letter => FormattableString.Invariant(
                $"{letter.Value} {letter.StartBaseLine.X:F2} {letter.StartBaseLine.Y:F2} {letter.EndBaseLine.X:F2}")).ToArray();
            string[] positions = Positions(actual);
            Assert.Equal(Positions(expected), positions);
            Assert.True(positions.Any(letter => letter.StartsWith("\u3000", StringComparison.Ordinal)), place);
            Assert.Equal(PdfReadDocument.Open(expected).ExtractText(), PdfReadDocument.Open(actual).ExtractText());
        }
    }
}

namespace OfficeIMO.TestAssets {
    internal static partial class ManagedTextShapingTestAssets {
        /// <summary>Creates half-em glyphs for the characters, with every white space blank and U+3000 of the given advance.</summary>
        internal static byte[] CreateSpacedFont(ushort wideSpaceAdvance, params int[] scalars) {
            int[] ordered = scalars.OrderBy(scalar => scalar).ToArray();
            var os2 = new byte[78];
            WriteUInt16(os2, 4, 400);
            WriteUInt16(os2, 74, 900);
            WriteUInt16(os2, 76, 300);
            return CreateFontFromCmap(CreateDistinctFormat12Cmap(ordered), glyphCount: ordered.Length + 1, os2: os2,
                glyphAdvances: new Dictionary<int, ushort> { [Array.IndexOf(ordered, 0x3000) + 1] = wideSpaceAdvance },
                blankGlyphIds: Enumerable.Range(1, ordered.Length).Where(glyph => char.IsWhiteSpace((char)ordered[glyph - 1])).ToArray());
        }
    }
}
