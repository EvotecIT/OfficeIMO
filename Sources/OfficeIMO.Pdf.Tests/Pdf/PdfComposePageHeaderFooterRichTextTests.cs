using System.Text;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf {
    public partial class PdfDocumentScopePageOptionsTests {
        [Fact]
        public void HeaderFooterRichText_RendersStylesAndStyledPageTokens() {
            var options = new PdfCreateOptions {
                CompressContentStreams = false,
                PageSetup = { Header = { StandardFont = PdfStandardFont.Helvetica }, Footer = { StandardFont = PdfStandardFont.Helvetica } }
            };
            var doc = PdfDocument.Create(options)
                .Header(header => header.Text(text => text
                    .Run(PdfTextRun.Create("Rich header ", global::OfficeIMO.OfficeColor.FromRgb(255, 0, 0), fontSize: global::OfficeIMO.OfficeLength.Points(14), backgroundColor: global::OfficeIMO.OfficeColor.FromRgb(255, 255, 0)).Bold())
                    .CurrentPage(PdfTextRun.Create(string.Empty, global::OfficeIMO.OfficeColor.FromRgb(0, 0, 255), fontSize: global::OfficeIMO.OfficeLength.Points(11)).Italic())
                    .Text("/")
                    .TotalPages(PdfTextRun.Create(string.Empty, global::OfficeIMO.OfficeColor.FromRgb(0, 128, 0), fontSize: global::OfficeIMO.OfficeLength.Points(11)).Underline())))
                .Footer(footer => footer.Text(text => text
                    .Run(PdfTextRun.Create("Rich footer ", global::OfficeIMO.OfficeColor.FromRgb(128, 0, 128), fontSize: global::OfficeIMO.OfficeLength.Points(9)).Strikethrough())
                    .CurrentPage(PdfTextRun.Superscript(string.Empty, fontSize: global::OfficeIMO.OfficeLength.Points(9)))))
                .Paragraph(p => p.AddText("Body content."));

            byte[] bytes = doc.ToBytes();
            string rawPdf = Encoding.ASCII.GetString(bytes);
            using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
            var page = pdf.GetPage(1);
            string text = Normalize(page.Text);

            Assert.Contains("Richheader1/1", text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Richfooter1", text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains(page.Letters, letter => letter.Value == "R" && letter.FontName != null && letter.FontName.Contains("Bold", StringComparison.OrdinalIgnoreCase));
            Assert.Contains(page.Letters, letter => letter.Value == "1" && letter.FontName != null && letter.FontName.Contains("Oblique", StringComparison.OrdinalIgnoreCase));
            Assert.Contains(page.Letters, letter => letter.Value == "R" && letter.PointSize > 13D);
            Assert.Contains("1 0 0 rg", rawPdf, StringComparison.Ordinal);
            Assert.Contains("0 0 1 rg", rawPdf, StringComparison.Ordinal);
            Assert.Contains("1 1 0 rg", rawPdf, StringComparison.Ordinal);
            Assert.Contains("0 0.502 0 RG", rawPdf, StringComparison.Ordinal);
            Assert.Contains("0.502 0 0.502 RG", rawPdf, StringComparison.Ordinal);
            Assert.Contains(" Ts", rawPdf, StringComparison.Ordinal);
        }

        [Fact]
        public void HeaderFooterRichText_UsesFirstEvenAndDefaultVariants() {
            byte[] bytes = PdfDocument.Create()
                .Header(header => header
                    .Text(text => text.Run(PdfTextRun.Create("Odd rich").Bold()))
                    .FirstPageText(text => text.Run(PdfTextRun.Create("First rich").Italic()))
                    .EvenPagesText(text => text.Run(PdfTextRun.Create("Even rich").Underline())))
                .Footer(footer => footer
                    .Text(text => text.Run(PdfTextRun.Create("Odd footer").Bold()))
                    .FirstPageText(text => text.Run(PdfTextRun.Create("First footer").Italic()))
                    .EvenPagesText(text => text.Run(PdfTextRun.Create("Even footer").Underline())))
                .Paragraph(p => p.AddText("Page one"))
                .PageBreak()
                .Paragraph(p => p.AddText("Page two"))
                .PageBreak()
                .Paragraph(p => p.AddText("Page three"))
                .ToBytes();

            using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
            Assert.Contains("Firstrich", Normalize(pdf.GetPage(1).Text), StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Firstfooter", Normalize(pdf.GetPage(1).Text), StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Evenrich", Normalize(pdf.GetPage(2).Text), StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Evenfooter", Normalize(pdf.GetPage(2).Text), StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Oddrich", Normalize(pdf.GetPage(3).Text), StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Oddfooter", Normalize(pdf.GetPage(3).Text), StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void HeaderFooterRichText_InheritsConfiguredFontFamily() {
            string? fontPath = PdfComplianceTestFonts.FindLocalTrueTypeFont();
            if (fontPath == null) {
                return;
            }

            const string familyName = "Rich Header Family";
            var options = new PdfCreateOptions {
                CompressContentStreams = false
            }.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(familyName, File.ReadAllBytes(fontPath)));

            byte[] bytes = PdfDocument.Create(options)
                .Header(header => header
                    .FontFamily(familyName)
                    .Text(text => text
                        .Run(new PdfTextRun("Header "))
                        .CurrentPage(new PdfTextRun(string.Empty))))
                .Footer(footer => footer
                    .FontFamily(familyName)
                    .Text(text => text
                        .Run(new PdfTextRun("Footer "))
                        .TotalPages(new PdfTextRun(string.Empty))))
                .Paragraph(paragraph => paragraph.AddText("Body"))
                .ToBytes();

            using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
            var page = pdf.GetPage(1);
            foreach (string glyph in new[] { "H", "F", "1" }) {
                Assert.Contains(
                    page.Letters,
                    letter => letter.Value == glyph &&
                              letter.FontName?.Contains("RichHeaderFamily", StringComparison.OrdinalIgnoreCase) == true);
            }
        }

        [Fact]
        public void HeaderFooterRichText_ResetsBaselineShiftAcrossLines() {
            byte[] bytes = PdfDocument.Create()
                .Header(header => header.Text(text => text
                    .Text("NormalOne\nNormalTwo")
                    .Run(PdfTextRun.Superscript("Raised\n"))
                    .Text("NormalThree")))
                .Paragraph(paragraph => paragraph.AddText("Body"))
                .ToBytes();

            using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
            var letters = pdf.GetPage(1).Letters;
            double firstBaseline = letters.First(letter => letter.Value == "N").StartBaseLine.Y;
            double secondBaseline = letters.Where(letter => letter.Value == "N").Skip(1).First().StartBaseLine.Y;
            double thirdBaseline = letters.Where(letter => letter.Value == "N").Skip(2).First().StartBaseLine.Y;

            Assert.InRange(Math.Abs((firstBaseline - secondBaseline) - (secondBaseline - thirdBaseline)), 0D, 0.05D);
        }

        // Imported Word script runs take their size and offset from the font's OS/2 metrics:
        // 0.6 em size, 0.3 em superscript offset and 0.05 em subscript offset at 10 pt.
        [Theory]
        [InlineData(OfficeTextBaseline.Superscript, 3D)]
        [InlineData(OfficeTextBaseline.Subscript, -0.5D)]
        public void StyledHeaderImportedScriptRunKeepsItsFontOffset(OfficeTextBaseline baseline, double offset) {
            byte[] font = ManagedTextShapingTestAssets.WithScriptMetrics(
                ManagedTextShapingTestAssets.CreateFontWithLineBoxMetrics(800, -500, 0, 500, Enumerable.Range(32, 95).ToArray()),
                subscriptSize: 600, subscriptOffset: 50, superscriptSize: 600, superscriptOffset: 300);
            var options = new PdfCreateOptions { UseFontUnitTextLayout = true }
                .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(ManagedTextShapingTestAssets.FamilyName, font));
            PdfTextRun script = baseline == OfficeTextBaseline.Superscript
                ? PdfTextRun.Superscript("2", fontSize: global::OfficeIMO.OfficeLength.Points(10), fontFamily: ManagedTextShapingTestAssets.FamilyName)
                : PdfTextRun.Subscript("2", fontSize: global::OfficeIMO.OfficeLength.Points(10), fontFamily: ManagedTextShapingTestAssets.FamilyName);
            byte[] bytes = PdfDocument.Create(options)
                .Header(header => header.StyledZones(
                    left => left.Run(new PdfTextRun("x").FontSize(global::OfficeIMO.OfficeLength.Points(10))
                        .FontFamily(ManagedTextShapingTestAssets.FamilyName)).Run(script),
                    null,
                    null))
                .Paragraph(paragraph => paragraph.AddText("Body"))
                .ToBytes();

            using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
            var letters = pdf.GetPage(1).Letters;
            var shifted = letters.Single(letter => letter.Value == "2");
            Assert.Equal(offset, shifted.StartBaseLine.Y - letters.Single(letter => letter.Value == "x").StartBaseLine.Y, 2);
            Assert.Equal(6D, shifted.PointSize, 2);
        }

        // A paragraph that continues into a column of another width is wrapped again from its laid-out
        // segments; an imported script run keeps its font offset through that rebuild.
        [Fact]
        public void ImportedScriptRunKeepsItsOffsetWhenItsParagraphContinuesIntoAnotherColumn() {
            byte[] font = ManagedTextShapingTestAssets.WithScriptMetrics(
                ManagedTextShapingTestAssets.CreateFontWithLineBoxMetrics(800, -500, 0, 500, Enumerable.Range(32, 95).ToArray()),
                subscriptSize: 600, subscriptOffset: 50, superscriptSize: 600, superscriptOffset: 300);
            var options = new PdfCreateOptions { UseFontUnitTextLayout = true, MaxGeneratedPages = 3 }
                .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(ManagedTextShapingTestAssets.FamilyName, font));
            var columns = new PdfMultiColumnOptions { BalanceLastPage = false, ColumnDefinitions = new[] {
                new PdfFlowColumn(PdfColumnWidth.Fixed(global::OfficeIMO.OfficeLength.Points(100)), global::OfficeIMO.OfficeLength.Points(36)),
                new PdfFlowColumn(PdfColumnWidth.Fixed(global::OfficeIMO.OfficeLength.Points(332)), global::OfficeIMO.OfficeLength.Points(0))
            } };
            PdfTextRun Run(string text, bool script = false) => (script
                ? PdfTextRun.Superscript(text, fontSize: global::OfficeIMO.OfficeLength.Points(10), fontFamily: ManagedTextShapingTestAssets.FamilyName)
                : new PdfTextRun(text).FontSize(global::OfficeIMO.OfficeLength.Points(10)).FontFamily(ManagedTextShapingTestAssets.FamilyName));
            byte[] bytes = PdfDocument.Create(options).Columns(content => content.Paragraph(paragraph => paragraph.AddRuns(new[] {
                Run(string.Join(" ", Enumerable.Repeat("aaaa", 400)) + " x"), Run("2", script: true), Run(" end")
            })), columns).ToBytes();

            using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
            var letters = pdf.GetPages().SelectMany(page => page.Letters).ToArray();
            var shifted = letters.Single(letter => letter.Value == "2");
            Assert.True(shifted.StartBaseLine.X > 72D + 136D, "The script run continues into the wider column.");
            Assert.Equal(3D, shifted.StartBaseLine.Y - letters.Single(letter => letter.Value == "x").StartBaseLine.Y, 2);
        }

        // Positioned text, such as an imported checkbox glyph, measures an imported script run at its offset.
        [Theory]
        [InlineData(OfficeTextBaseline.Superscript, 3D)]
        [InlineData(OfficeTextBaseline.Subscript, -0.5D)]
        public void PositionedImportedScriptRunMeasuresAtItsFontOffset(OfficeTextBaseline baseline, double offset) {
            byte[] font = ManagedTextShapingTestAssets.WithScriptMetrics(
                ManagedTextShapingTestAssets.CreateFontWithLineBoxMetrics(800, -500, 0, 500, Enumerable.Range(32, 95).ToArray()),
                subscriptSize: 600, subscriptOffset: 50, superscriptSize: 600, superscriptOffset: 300);
            var options = new PdfCreateOptions { UseFontUnitTextLayout = true }
                .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(ManagedTextShapingTestAssets.FamilyName, font));
            PdfTextRun script = baseline == OfficeTextBaseline.Superscript
                ? PdfTextRun.Superscript("2", fontSize: global::OfficeIMO.OfficeLength.Points(10), fontFamily: ManagedTextShapingTestAssets.FamilyName)
                : PdfTextRun.Subscript("2", fontSize: global::OfficeIMO.OfficeLength.Points(10), fontFamily: ManagedTextShapingTestAssets.FamilyName);
            PdfTextRun plain = new PdfTextRun("2").FontSize(global::OfficeIMO.OfficeLength.Points(6)).FontFamily(ManagedTextShapingTestAssets.FamilyName);

            PdfWriter.PositionedTextBoxMeasurement shifted = PdfWriter.MeasurePositionedTextBox(script, options)!;
            PdfWriter.PositionedTextBoxMeasurement level = PdfWriter.MeasurePositionedTextBox(plain, options)!;
            Assert.Equal(level.Width, shifted.Width, 3);
            Assert.Equal(level.Ascent + offset, shifted.Ascent, 3);
            Assert.Equal(level.Descent - offset, shifted.Descent, 3);
        }

        // A script run's geometry follows the run as it is now, even after an earlier render.
        [Fact]
        public void ImportedScriptRunFollowsAChangedFontSize() {
            byte[] font = ManagedTextShapingTestAssets.WithScriptMetrics(
                ManagedTextShapingTestAssets.CreateFontWithLineBoxMetrics(800, -500, 0, 500, Enumerable.Range(32, 95).ToArray()),
                subscriptSize: 600, subscriptOffset: 50, superscriptSize: 600, superscriptOffset: 300);
            var options = new PdfCreateOptions { UseFontUnitTextLayout = true }
                .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(ManagedTextShapingTestAssets.FamilyName, font));
            PdfTextRun script = PdfTextRun.Superscript("2", fontSize: global::OfficeIMO.OfficeLength.Points(10), fontFamily: ManagedTextShapingTestAssets.FamilyName);
            PdfDocument document = PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddRuns(new[] { script }));
            double Size() {
                using var pdf = PdfPigDocument.Open(new MemoryStream(document.ToBytes()));
                return pdf.GetPage(1).Letters.Single(letter => letter.Value == "2").PointSize;
            }

            Assert.Equal(6D, Size(), 2);
            script.FontSize(global::OfficeIMO.OfficeLength.Points(20));
            Assert.Equal(12D, Size(), 2);
        }

        [Fact]
        public void StyledHeaderRunHorizontalOffsetAppliesAtRunPosition() {
            static (double BeforeX, double MarkerX) Render(double markerOffset) {
                PdfTextRun marker = new PdfTextRun("Marker");
                if (markerOffset > 0D) marker = marker.WithHorizontalOffset(markerOffset);
                byte[] bytes = PdfDocument.Create()
                    .Header(header => header.StyledZones(
                        left => left.Text("Before").Run(marker).Text("After"),
                        null,
                        null))
                    .Paragraph(paragraph => paragraph.AddText("Body"))
                    .ToBytes();
                using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
                var letters = pdf.GetPage(1).Letters;
                return (
                    letters.First(letter => letter.Value == "B").StartBaseLine.X,
                    letters.First(letter => letter.Value == "M").StartBaseLine.X);
            }

            (double baselineBefore, double baselineMarker) = Render(0D);
            (double offsetBefore, double offsetMarker) = Render(36D);

            Assert.InRange(Math.Abs(offsetBefore - baselineBefore), 0D, 0.01D);
            Assert.InRange(offsetMarker - baselineMarker, 35.99D, 36.01D);
        }

        [Fact]
        public void StyledHeaderZonesAnalyzeEachSegmentsEffectiveFont() {
            const string familyName = "Styled Header Diagnostic Family";
            byte[] font = OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFont('\u0105', ' ');
            var options = new PdfCreateOptions()
                .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(familyName, font));
            PdfDocument document = PdfDocument.Create(options)
                .Header(header => header.StyledZones(
                    left => left.Run(new PdfTextRun("\u0105", fontFamily: familyName)),
                    center => center.Text("\u0105"),
                    right => right.Text("ASCII")))
                .Paragraph(paragraph => paragraph.AddText("Body"));

            PdfTextEncodingDiagnostic diagnostic = Assert.Single(
                document.AnalyzeTextEncoding(),
                item => item.CodePoint == "U+0105");

            Assert.Contains("Center", diagnostic.Location, StringComparison.Ordinal);
            Assert.DoesNotContain("Left", diagnostic.Location, StringComparison.Ordinal);
        }

        [Fact]
        public void HeaderFooterRichText_RejectsInteractiveAndInlineRuns() {
            var link = PdfTextRun.Link("Link", "https://example.com");
            var inline = PdfTextRun.Inline(new PdfInlineBox(global::OfficeIMO.OfficeLength.Points(12), global::OfficeIMO.OfficeLength.Points(8)));

            Assert.Throws<ArgumentException>(() =>
                PdfDocument.Create().Header(header => header.Text(text => text.Run(link))));
            Assert.Throws<ArgumentException>(() =>
                PdfDocument.Create().Footer(footer => footer.Text(text => text.Run(inline))));
            Assert.Throws<ArgumentException>(() =>
                PdfFooterSegment.PageNumber(PdfTextRun.Tab()));
        }
    }
}
