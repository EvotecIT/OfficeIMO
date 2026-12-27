using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf {
    public partial class RichParagraphWrappingTests {
        [Fact]
        public void WrapRichRuns_CachesWidthMeasuredWithExplicitOpenTypeFeatures() {
            string? fontPath = PdfComplianceTestFonts.FindBundledOpenTypeCffFont();
            Assert.NotNull(fontPath);

            byte[] fontData = File.ReadAllBytes(fontPath!);
            var fontProgram = PdfOpenTypeCffFontProgram.Parse(fontData, "OfficeIMO Feature Width Font");
            var provider = new ControlledAdvanceTextShapingProvider(fontProgram, featureAware: true);
            var options = new PdfCreateOptions()
                .EmbedStandardFont(PdfStandardFont.Helvetica, fontData, "OfficeIMO Feature Width Font")
                .TextShapingProvider(provider);
            OfficeTextFeatureSettings features = OfficeTextFeatureSettings.Default.With("kern", 0);
            PdfTextRun run = PdfTextRun.Create("AV").WithFeatureSettings(features);

            object result = InvokeWrapRichRunsWithOptions(new[] { run }, 200D, 12D, PdfStandardFont.Helvetica, options);
            object segment = Assert.Single(Assert.Single(ExtractLines(result)));

            Assert.Equal(24D, ExtractMeasuredWidth(segment), precision: 6);
            Assert.Contains(provider.Requests, request =>
                request.Text == "AV" &&
                request.FeatureSettings.TryGetValue("kern", out int value) &&
                value == 0);

            provider.Requests.Clear();
            PdfDocument.Create(options)
                .Paragraph(paragraph => paragraph.AddRuns(new[] {
                    PdfTextRun.Create("AV AV").WithFeatureSettings(features)
                }))
                .ToBytes();
            List<OfficeTextShapingRequest> spaceRequests = provider.Requests.FindAll(request => request.Text == " ");
            Assert.NotEmpty(spaceRequests);
            Assert.All(spaceRequests, request =>
                Assert.True(request.FeatureSettings.TryGetValue("kern", out int value) && value == 0));
        }

        [Fact]
        public void WrapRichRuns_CachesWholeChunkWidthAfterLinearLongTokenPlanning() {
            string? fontPath = PdfComplianceTestFonts.FindBundledOpenTypeCffFont();
            Assert.NotNull(fontPath);

            byte[] fontData = File.ReadAllBytes(fontPath!);
            var fontProgram = PdfOpenTypeCffFontProgram.Parse(fontData, "OfficeIMO Chunk Width Font");
            var provider = new ControlledAdvanceTextShapingProvider(fontProgram, featureAware: false);
            var options = new PdfCreateOptions()
                .EmbedStandardFont(PdfStandardFont.Helvetica, fontData, "OfficeIMO Chunk Width Font")
                .TextShapingProvider(provider);

            object result = InvokeWrapRichRunsWithOptions(
                new[] { PdfTextRun.Create("AAAA") },
                15D,
                12D,
                PdfStandardFont.Helvetica,
                options);
            List<List<object>> lines = ExtractLines(result);

            Assert.Equal(2, lines.Count);
            Assert.All(lines, line => Assert.Equal("AA", ExtractText(Assert.Single(line))));
            int pairAdvance = (fontProgram.UnitsPerEm / 3) * 2;
            double expectedWidth = pairAdvance * 12D / fontProgram.UnitsPerEm;
            Assert.All(lines, line => Assert.Equal(expectedWidth, ExtractMeasuredWidth(Assert.Single(line)), precision: 6));
            List<string> multiScalarRequests = provider.Requests
                .FindAll(request => request.Text.Length > 1)
                .ConvertAll(request => request.Text);
            Assert.Equal(new[] { "AAAA", "AA", "AA" }, multiScalarRequests);
        }

        [Fact]
        public void WrapRichRuns_KeepsALongPartThatNegativeSpacingMakesFit() {
            // The part up to the first colon is far wider than the line. The narrow characters after it take the width back.
            string part = new string('W', 256) + ":" + new string('i', 400) + ":";
            PdfTextRun run = PdfTextRun.Create(part + new string('W', 256)).WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(-6D));

            object result = InvokeWrapRichRunsWithOptions(new[] { run }, 100D, 12D, PdfStandardFont.Helvetica, new PdfCreateOptions());

            Assert.Equal(part, ExtractText(Assert.Single(ExtractLines(result)[0])));
        }

        [Fact]
        public void WrapRichRuns_KeepsALongPartThatFontTrackingMakesFit() {
            byte[] source = File.ReadAllBytes(PdfComplianceTestFonts.FindBundledTrueTypeFont()!);
            short tracking = (short)(-0.5D * PdfTrueTypeFontProgram.Parse(source, "Untracked").UnitsPerEm);
            byte[] font = OfficeIMO.TestAssets.ManagedTextShapingTestAssets.AddTrackingTable(source,
                OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateTrackingTable(new[] { 6D, 72D }, new[] { 0D }, new[] { new[] { tracking, tracking } }));
            var program = PdfTrueTypeFontProgram.Parse(font, "Tracked");
            // The part up to the first colon is far wider than the line. Enough narrow characters after it take the width back.
            string part = Enumerable.Range(1, 2000).Select(count => new string('W', 256) + ":" + new string('i', count) + ":")
                .First(text => program.MeasureTextWidth(text, 12D) < 95D);
            var options = new PdfCreateOptions().EmbedStandardFont(PdfStandardFont.Helvetica, font, "Tracked");

            object result = InvokeWrapRichRunsWithOptions(new[] { PdfTextRun.Create(part + new string('W', 256)) }, 100D, 12D, PdfStandardFont.Helvetica, options);

            Assert.Equal(part, ExtractText(Assert.Single(ExtractLines(result)[0])));
        }

        [Fact]
        public void TableShrinkMeasurement_PreservesExplicitOpenTypeFeatures() {
            string? fontPath = PdfComplianceTestFonts.FindBundledOpenTypeCffFont();
            Assert.NotNull(fontPath);

            byte[] fontData = File.ReadAllBytes(fontPath!);
            var fontProgram = PdfOpenTypeCffFontProgram.Parse(fontData, "OfficeIMO Table Feature Width Font");
            var provider = new ControlledAdvanceTextShapingProvider(fontProgram, featureAware: true);
            var options = new PdfCreateOptions()
                .EmbedStandardFont(PdfStandardFont.Helvetica, fontData, "OfficeIMO Table Feature Width Font")
                .TextShapingProvider(provider);
            OfficeTextFeatureSettings features = OfficeTextFeatureSettings.Default.With("kern", 0);

            PdfDocument.Create(options)
                .Table(new[] {
                    new[] { PdfTableCell.TextCell("Name"), PdfTableCell.TextCell("Value") },
                    new[] {
                        PdfTableCell.TextCell("Alpha"),
                        PdfTableCell.RichTextCell(new[] {
                            PdfTextRun.Create("AVAVAVAV", fontSize: global::OfficeIMO.OfficeLength.Points(24D)).WithFeatureSettings(features)
                        }).WithNoWrap()
                    }
                }, style: new PdfTableStyle {
                    FontSize = global::OfficeIMO.OfficeLength.Points(12D),
                    HeaderFontSize = global::OfficeIMO.OfficeLength.Points(12D),
                    ShrinkTextToFit = true,
                    MinimumShrinkFontSize = global::OfficeIMO.OfficeLength.Points(6D),
                    ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(54D), global::OfficeIMO.OfficeLength.Points(72D) },
                    HeaderRowCount = 1
                })
                .ToBytes();

            List<OfficeTextShapingRequest> measuredRuns = provider.Requests.FindAll(
                static request => request.Text.Contains("AV", StringComparison.Ordinal));
            Assert.NotEmpty(measuredRuns);
            Assert.All(measuredRuns, request =>
                Assert.True(request.FeatureSettings.TryGetValue("kern", out int value) && value == 0));
        }

        private sealed class ControlledAdvanceTextShapingProvider : IOfficeTextShapingProvider {
            private readonly PdfOpenTypeCffFontProgram _fontProgram;
            private readonly bool _featureAware;

            internal ControlledAdvanceTextShapingProvider(PdfOpenTypeCffFontProgram fontProgram, bool featureAware) {
                _fontProgram = fontProgram;
                _featureAware = featureAware;
            }

            internal List<OfficeTextShapingRequest> Requests { get; } = new();

            public OfficeTextShapingResult? ShapeText(OfficeTextShapingRequest request) {
                Requests.Add(request);
                var glyphs = new List<OfficeShapedGlyph>();
                int scalarCount = CountScalars(request.Text);
                bool explicitKernDisabled = request.FeatureSettings.TryGetValue("kern", out int kern) && kern == 0;
                int advance = _featureAware
                    ? (explicitKernDisabled ? request.UnitsPerEm : request.UnitsPerEm / 2)
                    : (scalarCount > 1 ? request.UnitsPerEm / 3 : request.UnitsPerEm * 3 / 5);

                for (int index = 0; index < request.Text.Length;) {
                    int sourceIndex = index;
                    int scalar = ReadScalar(request.Text, ref index);
                    if (!_fontProgram.TryGetGlyphId(scalar, out int glyphId)) {
                        return null;
                    }

                    glyphs.Add(new OfficeShapedGlyph(glyphId, char.ConvertFromUtf32(scalar), sourceIndex, advance));
                }

                return new OfficeTextShapingResult(glyphs);
            }

            private static int CountScalars(string text) {
                int count = 0;
                for (int index = 0; index < text.Length; count++) {
                    ReadScalar(text, ref index);
                }

                return count;
            }

            private static int ReadScalar(string text, ref int index) {
                char value = text[index++];
                if (char.IsHighSurrogate(value) && index < text.Length && char.IsLowSurrogate(text[index])) {
                    return char.ConvertToUtf32(value, text[index++]);
                }

                return value;
            }
        }
    }
}
