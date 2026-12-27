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
            } },
            { "styled header zones", pdf => {
                pdf.Header(header => header.StyledZones(zone => zone.Text("Alpha\u3000Beta"), null, zone => zone.Text("Gamma\u3000Delta")));
                pdf.Content.Paragraph("Body");
            } },
            { "watermark", pdf => {
                pdf.Watermark(PdfTestWatermarks.Text("Alpha\u3000Beta", rotationDegrees: 0D, font: PdfStandardFont.Helvetica));
                pdf.Content.Paragraph("Body");
            } },
            { "bold watermark", pdf => {
                pdf.Watermark(PdfTestWatermarks.Text("Alpha\u3000Beta", rotationDegrees: 0D));
                pdf.Content.Paragraph("Body");
            } },
            { "list marker", pdf => pdf.Content.List(new[] { new PdfListItem("Item", marker: "A\u3000B") }) },
            { "list marker in a column", pdf => pdf.Content.Columns(columns => columns.List(new[] { new PdfListItem("Item", marker: "A\u3000B") })) },
            { "row column", pdf => pdf.Content.Row(row => row.Column(PdfColumnWidth.Relative(), column => column.Heading("Alpha\u3000Beta").NumberedList(new[] { "Alpha\u3000Beta" }).Paragraph("Alpha\u3000Beta"))) },
            { "panel", pdf => pdf.Content.PanelParagraph(paragraph => paragraph.AddText("Alpha\u3000Beta")) },
            { "table caption", pdf => pdf.Content.Table(new[] { new[] { "Cell" } }, new PdfTableOptions { Style = new PdfTableStyle { Caption = "Alpha\u3000Beta" } }) },
            { "deferred table", pdf => pdf.Content.DeferredTable(() => new[] { new[] { "Alpha\u3000Beta" } }) },
            { "table of contents", pdf => pdf.Content.TableOfContents().Heading("Alpha\u3000Beta") },
            { "footnote", pdf => {
                PdfFootnoteDefinition note = pdf.Content.DefineFootnote(content => content.Paragraph("Alpha\u3000Beta").List(new[] { new PdfListItem("Item", marker: "A\u3000B") }));
                pdf.Content.Paragraph(paragraph => paragraph.AddRuns(new[] { new PdfTextRun("Body"), new PdfTextRun("1").WithFootnoteReference(note) }));
            } },
            { "canvas text", pdf => pdf.Content.Canvas(canvas => canvas.Text("Alpha\u3000Beta", X, X, Wide, X)) },
            { "canvas text box", pdf => pdf.Content.Canvas(canvas => canvas.TextBox("Alpha\u3000Beta", X, X, Wide, X)) },
            { "canvas table", pdf => pdf.Content.Canvas(canvas => canvas.Table(new[] { new[] { "Alpha\u3000Beta" } }, X, X, Wide, X)) },
            { "canvas positioned text", pdf => pdf.Content.Canvas(canvas => canvas.PositionedText(new[] { new PdfTextRun("Alpha\u3000Beta") }, PdfCanvasTextStructureRole.Paragraph, 40D, 40D, 400D, 40D, fontSize: 12D)) },
            { "drawing text", pdf => pdf.Content.Drawing(new OfficeDrawing(200D, 60D).AddText("Alpha\u3000Beta", 5D, 5D, 190D, 20D, new OfficeFontInfo("Helvetica", 12D), OfficeColor.Black)) },
            { "canvas drawing text", pdf => pdf.Content.Canvas(canvas => canvas.Drawing(new OfficeDrawing(200D, 60D).AddText("Alpha\u3000Beta", 5D, 5D, 190D, 20D, new OfficeFontInfo("Helvetica", 12D), OfficeColor.Black), X, X, Wide, OfficeLength.Points(60D))) }
        };

        private static readonly OfficeLength X = OfficeLength.Points(40D);
        private static readonly OfficeLength Wide = OfficeLength.Points(300D);

        [Theory]
        [MemberData(nameof(Places))]
        public void ANewDocumentKeepsAnUncoveredSpaceWhereverItsTextIsChecked(string place, Action<PdfDocument> compose) =>
            AssertSameLayout(ExportNew(BodyFont('\u3000', '\u4E2D'), compose), ExportNew(BodyFont('\u4E2D'), compose), place);

        private static byte[] ExportNew(byte[] font, Action<PdfDocument> compose) {
            var options = new PdfCreateOptions { EmbedDefaultFonts = true, DefaultFontSize = OfficeLength.Points(Size) };
            options.RegisterFontFamily(PdfStandardFont.Helvetica, new PdfEmbeddedFontFamily("Body", font));
            options.DefaultFont = options.HeaderFont = options.FooterFont = PdfStandardFont.Helvetica;
            using PdfDocument document = PdfDocument.Create(options);
            compose(document);
            Assert.Empty(document.AnalyzeTextEncoding());
            return document.ToBytes();
        }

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
