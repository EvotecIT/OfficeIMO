using System.Text;
using System.Text.Json;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf {

    public sealed class PdfPredefinedCjkTests {
        [Fact]
        public void IndependentMismatchedCollectionRecoversReadableTextInLenientExtractionAndOptedInInspection() {
            byte[] source = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Pdf", "Fixtures",
                "Interoperability", "PredefinedCjk", "mismatched-collection.pdf"));
            Assert.Equal("Public summary remains readable.", PdfReadDocument.Open(source).ExtractText().Trim());
            Assert.ThrowsAny<NotSupportedException>(() =>
                PdfReadDocument.Open(source, new PdfLoadOptions { ParsingMode = PdfParsingMode.Strict }).ExtractText());
            PdfDocument pdf = PdfDocument.Load(source);
            PdfInspectionReadResult ordinary = pdf.ReadForInspection();
            Assert.Null(Assert.Single(ordinary.PageOutcomes).Page);
            Assert.Empty(ordinary.Document.Pages);

            var options = new PdfLoadOptions { RecoverDecodableTextForInspection = true };
            PdfInspectionReadResult recovered = pdf.ReadForInspection(options);
            PdfPageReadOutcome outcome = Assert.Single(recovered.PageOutcomes);
            Assert.Equal(PdfPageReadStatus.UnmappableText, outcome.Status);
            Assert.False(outcome.Succeeded);
            Assert.False(recovered.CompletedAllSelectedPages);
            Assert.Same(Assert.Single(recovered.Document.Pages), outcome.Page);
            Assert.Equal("UniGB-UCS2-H", outcome.MappingFailure!.EncodingName);
            Assert.Equal("Public summary remains readable.", recovered.Document.Text.Trim());
            Assert.Contains("Public summary remains readable.", recovered.Document.ExtractMarkdown());
            PdfFontInspectionDiagnostic warning = Assert.Single(recovered.Document.TextDecodingDiagnostics);
            Assert.Equal(PdfFontInspectionDiagnosticCode.UnmappableText, warning.Code);
            Assert.Equal(1, warning.PageNumber);
            Assert.EndsWith("/Font/F2", warning.ResourcePath);
            Assert.Equal(nameof(PdfUnderstandingPipelineOptions.MaxRunsPerPage),
                Assert.Throws<OfficeLimitExceededException>(() => pdf.ReadForInspection(new PdfLoadOptions {
                    RecoverDecodableTextForInspection = true,
                    Pipeline = new PdfUnderstandingPipelineOptions { MaxRunsPerPage = 1 }
                })).LimitName);

            PdfDocument withRecoveryOption = PdfDocument.Load(source, options);
            Assert.Throws<PdfUnsupportedTextMappingException>(() => withRecoveryOption.Read());
            PdfRedactionPlan plan = withRecoveryOption.Redactions.Search(new PdfRedactionSearchOptions().AddLiteral("秘密"));
            Assert.False(plan.IsReviewable);
            Assert.Contains(plan.Findings, static finding => finding.Code == "redaction-search-text-mapping-unsupported");
            var entityPlan = withRecoveryOption.Redactions.Search(new PdfRedactionSearchOptions().AddEntity("Email"));
            Assert.False(entityPlan.IsReviewable);
            Assert.Null(entityPlan.Preflight.DocumentInfo);
            Assert.DoesNotContain(entityPlan.Findings, finding => finding.Message.Contains("/F2", StringComparison.Ordinal));
        }

        [Theory]
        [InlineData("japanese", "機密")]
        [InlineData("simplified-chinese", "秘密")]
        [InlineData("traditional-chinese", "秘密")]
        [InlineData("korean", "비밀")]
        public void IndependentPredefinedFontsDecodeMeasureAndRedactWithoutToUnicode(string name, string term) {
            string fixtures = Path.Combine(AppContext.BaseDirectory, "Pdf", "Fixtures", "Interoperability", "PredefinedCjk");
            byte[] original = File.ReadAllBytes(Path.Combine(fixtures, name + ".pdf"));
            using JsonDocument metadata = JsonDocument.Parse(File.ReadAllText(Path.Combine(fixtures, "source.json")));
            JsonElement expected = metadata.RootElement.GetProperty("cases").EnumerateArray().Single(
                item => item.GetProperty("file").GetString() == name + ".pdf");
            PdfReadDocument read = PdfReadDocument.Open(original);
            PdfTextSpan line = Assert.Single(read.Pages[0].GetTextSpans(), span => span.Text.Contains(term));
            Assert.Equal(expected.GetProperty("advancePoints").GetDouble(), line.Advance, 5);
            Assert.Contains(term, read.ExtractText());
            PdfDocument source = PdfDocument.Load(original);
            PdfRedactionPlan plan = source.Redactions.Search(new PdfRedactionSearchOptions {
                TextSelection = PdfRedactionTextSelection.MatchedGlyphs,
                ContentScope = PdfRedactionContentScope.TextOnly
            }.AddLiteral(term));
            Assert.True(plan.IsReviewable, string.Join("; ", plan.Findings.Select(static finding => finding.Message)));
            Assert.Single(plan.Areas);
            PdfRedactionApplyResult result = source.Redactions.Apply(plan).ThrowIfUnverified();
            string text = result.ToDocument().Read().Text;
            Assert.DoesNotContain(term, text);
            Assert.Contains("Before", text);
            Assert.Contains("after page", text);
            Assert.Contains("Public summary remains readable.", text);
        }

        [Theory]
        [InlineData("Other", "Japan1")]
        [InlineData("Adobe", "GB1")]
        public void IncompatibleCharacterCollectionsCannotSelectPredefinedMappings(string registry, string ordering) {
            Assert.Null(PdfPredefinedCMap.Find("UniJIS-UCS2-H", registry, ordering));
        }

        // An embedded Adobe-Korea1 CMap (as in the veraPDF composite-font case) selects CIDs; Korea1 CIDs 1-95 are ASCII.
        // Embedded codes are not Unicode, so a code in the surrogate range maps like any other.
        [Theory]
        [InlineData("<0000> <47FF>", "1 begincidrange\n<0000> <00ff> 0\nendcidrange", "00290046004D004D0050", "Hello")]
        [InlineData("<0000> <FFFF>", "1 begincidchar\n<D800> 41\nendcidchar", "D800", "H")]
        // A notdef range maps every code to one CID, so a full-range entry does not overflow the CID space.
        [InlineData("<0000> <FFFF>", "1 beginnotdefrange\n<0000> <FFFF> 1\nendnotdefrange\n1 begincidchar\n<D800> 41\nendcidchar", "D800", "H")]
        // A later declaration overrides an earlier one across range and single-code sections.
        [InlineData("<0000> <FFFF>", "1 begincidchar\n<D800> 1\nendcidchar\n1 begincidrange\n<D800> <D801> 41\nendcidrange", "D800", "H")]
        // Comments and strings hold no mappings, whatever they look like.
        [InlineData("<0000> % <00> <FF>\n<FFFF>", "/Note (1 begincidchar <D800> 1 endcidchar) def\n1 begincidchar % endcidchar\n<D800> % old: 1\n41\nendcidchar\n% 1 begincidchar <D800> 1 endcidchar", "D800", "H")]
        public void EmbeddedEncodingCMapDecodesThroughTheDescendantCollectionWithoutToUnicode(
            string codespace, string mappings, string code, string expected) {
            Assert.Contains(expected, PdfReadDocument.Open(BuildEmbeddedKoreaCMapPdf(codespace, mappings, code)).Pages[0].ExtractText(), StringComparison.Ordinal);
        }

        // Each code is matched against every codespace range, so an embedded CMap with more ranges than the limit is not used.
        [Theory]
        [InlineData(1024, true)]
        [InlineData(1025, false)]
        public void EmbeddedEncodingCMapCodespaceRangesAreBounded(int ranges, bool decodes) {
            var codespace = new StringBuilder();
            for (int index = 0; index < ranges - 1; index++) codespace.AppendFormat(System.Globalization.CultureInfo.InvariantCulture, "<{0:X4}> <{0:X4}>\n", index);
            codespace.Append("<D800> <D800>");

            PdfReadPage page = PdfReadDocument.Open(BuildEmbeddedKoreaCMapPdf(codespace.ToString(), "1 begincidchar\n<D800> 41\nendcidchar", "D800")).Pages[0];

            if (decodes) {
                Assert.Contains("H", page.ExtractText(), StringComparison.Ordinal);
            } else {
                Assert.Throws<PdfUnsupportedTextMappingException>(() => page.ExtractText());
            }
        }

        private static byte[] BuildEmbeddedKoreaCMapPdf(string codespace, string mappings, string code) {
            string cmap = "/CIDInit /ProcSet findresource begin 12 dict begin begincmap\n" +
                "/CMapName /Adobe-Korea1-2 def /CMapType 1 def\n1 begincodespacerange\n" + codespace + "\nendcodespacerange\n" +
                mappings + "\nendcmap CMapName currentdict /CMap defineresource pop end end";
            string content = "BT /F1 18 Tf 72 700 Td <" + code + "> Tj ET";
            byte[] pdf = BuildPdf(new[] {
                "<< /Type /Catalog /Pages 2 0 R >>",
                "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
                "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> >> /Contents 6 0 R >>",
                "<< /Type /Font /Subtype /Type0 /BaseFont /AdobeGothicStd-Bold /Encoding 7 0 R /DescendantFonts [5 0 R] >>",
                "<< /Type /Font /Subtype /CIDFontType0 /BaseFont /AdobeGothicStd-Bold /CIDSystemInfo << /Registry (Adobe) /Ordering (Korea1) /Supplement 2 >> /DW 1000 >>",
                "<< /Length " + content.Length + " >>\nstream\n" + content + "\nendstream",
                "<< /Type /CMap /CMapName /Adobe-Korea1-2 /CIDSystemInfo << /Registry (Adobe) /Ordering (Korea1) /Supplement 2 >> /Length " + cmap.Length + " >>\nstream\n" + cmap + "\nendstream"
            });
            return pdf;
        }

        [Fact]
        public void EmbeddedEncodingCMapInheritsItsPredefinedParentForWidths() {
            // The embedded CMap adds nothing to its usecmap parent, which selects CID 41 for the code.
            const string cmap = "/CIDInit /ProcSet findresource begin 12 dict begin begincmap /Adobe-Korea1-2 usecmap\n" +
                "1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\nendcmap end end";
            const string unicode = "1 beginbfchar <0029> <0041> endbfchar";
            const string content = "BT /F1 18 Tf 72 700 Td <0029> Tj ET";
            byte[] pdf = BuildPdf(new[] {
                "<< /Type /Catalog /Pages 2 0 R >>",
                "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
                "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> >> /Contents 6 0 R >>",
                "<< /Type /Font /Subtype /Type0 /BaseFont /AdobeGothicStd-Bold /Encoding 7 0 R /DescendantFonts [5 0 R] /ToUnicode 8 0 R >>",
                "<< /Type /Font /Subtype /CIDFontType0 /BaseFont /AdobeGothicStd-Bold /CIDSystemInfo << /Registry (Adobe) /Ordering (Korea1) /Supplement 2 >> /DW 1000 /W [41 [500]] >>",
                "<< /Length " + content.Length + " >>\nstream\n" + content + "\nendstream",
                "<< /Type /CMap /CMapName /Custom /Length " + cmap.Length + " >>\nstream\n" + cmap + "\nendstream",
                "<< /Length " + unicode.Length + " >>\nstream\n" + unicode + "\nendstream"
            });

            PdfTextSpan span = Assert.Single(PdfReadDocument.Open(pdf).Pages[0].GetTextSpans());

            Assert.Equal("A", span.Text);
            Assert.Equal(9D, span.Advance, 5);
        }

        [Fact]
        public void PredefinedCodesEnforceDecodedOutputBudgetAndRejectSurrogates() {
            PdfPredefinedCMap mapping = PdfPredefinedCMap.Find("UniJIS-UCS2-H", "Adobe", "Japan1")!.Value;
            Assert.Throws<OfficeLimitExceededException>(() => mapping.TryDecode(Encoding.BigEndianUnicode.GetBytes("AB"), 1, out _));
            Assert.False(mapping.TryDecode(new byte[] { 0xD8, 0x00 }, 10, out _));
            Assert.False(mapping.TryDecode(new byte[] { 0x30 }, 10, out _));
        }

        [Theory]
        [InlineData("<D800> Tj", true, true)]
        [InlineData("3 Tc [<D800> 250 <D800> 250 <D800>] TJ 0 Tc", true, true)]
        [InlineData("<30> Tj", true, false)]
        [InlineData("<004130> Tj", true, false)]
        [InlineData("[<00> 10 <41>] TJ", false, false)]
        public void InspectionRecoversAnchoredTextWhenAnInvalidCjkCodeHasNoPaintedWidth(
            string invalidShow, bool strictMappingFails, bool visualCountsUnavailable) {
            byte[] source = BuildInspectionRecoverySource(
                "BT /F1 12 Tf 1 0 0 1 20 170 Tm (Readable before) Tj /F2 12 Tf " + invalidShow + " " +
                "/F1 12 Tf (Position depends on malformed width) Tj 1 0 0 1 20 140 Tm (Readable after anchor) Tj ET " +
                "q 1 0 0 1 20 20 cm /Im0 Do Q", includeImage: true);
            PdfDocument pdf = PdfDocument.Load(source);
            if (strictMappingFails) {
                Assert.Throws<PdfUnsupportedTextMappingException>(() => pdf.Read());
                Assert.Null(Assert.Single(pdf.ReadForInspection().PageOutcomes).Page);
            }

            PdfInspectionReadResult inspection = pdf.ReadForInspection(
                new PdfLoadOptions { RecoverDecodableTextForInspection = true });

            PdfPageReadOutcome outcome = Assert.Single(inspection.PageOutcomes);
            PdfLogicalPage page = Assert.Single(inspection.Document.Pages);
            Assert.Same(page, outcome.Page);
            Assert.Equal(PdfPageReadStatus.UnmappableText, outcome.Status);
            Assert.False(inspection.CompletedAllSelectedPages);
            Assert.Contains("Readable before", inspection.Document.Text);
            Assert.DoesNotContain("Position depends on malformed width", inspection.Document.Text);
            Assert.DoesNotContain(page.TextBlocks.SelectMany(block => block.Spans), span => span.FontResource == "F2");
            PdfLogicalTextBlock reanchored = Assert.Single(page.TextBlocks, block => block.Text == "Readable after anchor");
            Assert.Equal(20D, reanchored.XStart, 5);
            Assert.EndsWith("/Font/F2", Assert.Single(inspection.Document.TextDecodingDiagnostics).ResourcePath);
            Assert.Single(page.Images);
            if (visualCountsUnavailable) Assert.False(page.HasVisualPrimitiveCounts);
        }

        [Fact]
        public void InspectionRetriesOnlyTheUnmappableKernedArrayAsIndividualOperands() {
            byte[] source = BuildInspectionRecoverySource(
                "BT /F2 12 Tf 1 0 0 1 20 170 Tm [15 <0041> 10 <FFFF> 10 <0042> 15] TJ " +
                "1 0 0 1 20 140 Tm [<0041> 10 <0042>] TJ ET",
                unicode: "2 beginbfchar <0041> <0058> <0042> <0059> endbfchar");
            PdfInspectionReadResult inspection = PdfDocument.Load(source).ReadForInspection(
                new PdfLoadOptions { RecoverDecodableTextForInspection = true });

            PdfPageReadOutcome outcome = Assert.Single(inspection.PageOutcomes);
            Assert.Equal(PdfPageReadStatus.UnmappableText, outcome.Status);
            Assert.False(inspection.CompletedAllSelectedPages);
            PdfTextSpan[] spans = Assert.Single(inspection.Document.Pages).TextBlocks.SelectMany(block => block.Spans).ToArray();
            PdfTextSpan first = Assert.Single(spans, span => span.Text == "X");
            PdfTextSpan second = Assert.Single(spans, span => span.Text == "Y");
            Assert.Equal(19.82D, first.X, 5);
            Assert.True(second.X > first.X);
            Assert.Equal(20D, Assert.Single(spans, span => span.Text == "XY").X, 5);
            Assert.Single(inspection.Document.TextDecodingDiagnostics);
        }

        [Theory]
        [InlineData("0009", "1 1 250", 4.5)]
        [InlineData("E000", "0 0 100", 1.8)]
        public void ExplicitUnicodeUsesPaintedCidWidthsIncludingNotdef(string code, string widths, double expectedAdvance) {
            byte[] source = BuildMappedTextSource("UniJIS-UCS2-H", "Japan1", code, widths, code + "> <0041");

            PdfTextSpan span = Assert.Single(PdfReadDocument.Open(source).Pages[0].GetTextSpans());

            Assert.Equal("A", span.Text);
            Assert.Equal(expectedAdvance, span.Advance, 5);
        }

        [Theory]
        [InlineData("0 65535 700", 12.6)]
        [InlineData("0 65535 700 4826 [900] 4825 4827 800 4826 [600]", 10.8)]
        [InlineData("4826 [900] 0 65535 700", 12.6)]
        [InlineData("0 65535 700 4825 4827 800", 14.4)]
        [InlineData("4825 4827 800 0 65535 700", 12.6)]
        [InlineData("4825 4827 800 4826 [600]", 10.8)]
        [InlineData("4826 [600] 4825 4827 800", 14.4)]
        public void CidWidthRangesRetainCompleteCoverageAndDeclarationPrecedence(string widths, double expectedAdvance) {
            byte[] source = BuildMappedTextSource("UniCNS-UCS2-H", "CNS1", "6A5F", widths);

            PdfTextSpan span = Assert.Single(PdfReadDocument.Open(source).Pages[0].GetTextSpans());

            Assert.Equal("機", span.Text);
            Assert.Equal(expectedAdvance, span.Advance, 5);
        }

        // Codes are the standard GBK, Big5, Shift JIS, UHC, UTF-16 and UTF-8 encodings of the expected text,
        // covering one- to four-byte codes and vertical CMaps that inherit their horizontal parent.
        [Theory]
        [InlineData("GBK-EUC-H", "GB1", "41D6D0CEC4", "A中文")]
        [InlineData("UniGB-UTF16-H", "GB1", "4E2D6587", "中文")]
        [InlineData("UniGB-UTF8-H", "GB1", "E4B8ADE69687", "中文")]
        [InlineData("B5pc-H", "CNS1", "A4A4A4E5", "中文")]
        [InlineData("UniCNS-UTF16-H", "CNS1", "4E2D6587", "中文")]
        [InlineData("90ms-RKSJ-H", "Japan1", "4193FA967BB1", "A日本ｱ")]
        [InlineData("90ms-RKSJ-V", "Japan1", "93FA967B", "日本")]
        [InlineData("UniJIS-UTF16-H", "Japan1", "65E5672CD842DFB7", "日本\U00020BB7")]
        [InlineData("KSCms-UHC-H", "Korea1", "41C7D1B1B9", "A한국")]
        [InlineData("UniKS-UTF16-H", "Korea1", "D55CAD6D", "한국")]
        [InlineData("UniAKR-UTF16-H", "KR", "D55CAD6D", "한국")]
        public void PredefinedEncodingCMapsDecodeTextWithoutToUnicode(string encoding, string ordering, string code, string expected) {
            byte[] source = BuildMappedTextSource(encoding, ordering, code, "");

            Assert.Equal(expected, PdfReadDocument.Open(source).Pages[0].ExtractText().Trim());
        }

        [Fact]
        public void MixedLengthPredefinedCodesMeasureEachCodeByItsCid() {
            // GBK-EUC-H maps the one-byte A to CID 846; the two-byte ideographs use the default width.
            byte[] source = BuildMappedTextSource("GBK-EUC-H", "GB1", "41D6D0CEC4", "846 [500]");

            PdfTextSpan span = Assert.Single(PdfReadDocument.Open(source).Pages[0].GetTextSpans());

            Assert.Equal("A中文", span.Text);
            Assert.Equal(45D, span.Advance, 5);
        }

        [Fact]
        public void IdentityFontsAlsoUseCompleteCidWidthRanges() {
            byte[] source = BuildMappedTextSource("Identity-H", "Japan1", "12DA", "0 65535 700", "12DA> <0041");

            PdfTextSpan span = Assert.Single(PdfReadDocument.Open(source).Pages[0].GetTextSpans());

            Assert.Equal("A", span.Text);
            Assert.Equal(12.6D, span.Advance, 5);
        }

        private static byte[] BuildMappedTextSource(string encoding, string ordering, string code, string widths, string? unicodePair = null) {
            string content = "BT /F1 18 Tf 72 700 Td <" + code + "> Tj ET";
            string unicode = "1 beginbfchar <" + unicodePair + "> endbfchar";
            string[] objects = {
                "<< /Type /Catalog /Pages 2 0 R >>",
                "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
                "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> >> /Contents 6 0 R >>",
                "<< /Type /Font /Subtype /Type0 /BaseFont /HeiseiMin-W3 /Encoding /" + encoding + " /DescendantFonts [5 0 R] " + (unicodePair == null ? "" : "/ToUnicode 7 0 R ") + ">>",
                "<< /Type /Font /Subtype /CIDFontType0 /BaseFont /HeiseiMin-W3 /CIDSystemInfo << /Registry (Adobe) /Ordering (" + ordering + ") /Supplement 0 >> /DW 1000 /W [" + widths + "] >>",
                "<< /Length " + content.Length + " >>\nstream\n" + content + "\nendstream",
                "<< /Length " + unicode.Length + " >>\nstream\n" + unicode + "\nendstream"
            };
            return BuildPdf(objects);
        }

        private static byte[] BuildInspectionRecoverySource(string content, string? unicode = null, bool includeImage = false) {
            int imageObject = unicode is null ? 8 : 9;
            string imageResources = includeImage ? " /XObject << /Im0 " + imageObject + " 0 R >>" : string.Empty;
            var objects = new List<string> {
                "<< /Type /Catalog /Pages 2 0 R >>",
                "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
                "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 200] /Resources << /Font << /F1 4 0 R /F2 5 0 R >>" +
                    imageResources + " >> /Contents 7 0 R >>",
                "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
                "<< /Type /Font /Subtype /Type0 /BaseFont /HeiseiMin-W3 /Encoding /UniJIS-UCS2-H /DescendantFonts [6 0 R]" +
                    (unicode is null ? "" : " /ToUnicode 8 0 R") + " >>",
                "<< /Type /Font /Subtype /CIDFontType0 /BaseFont /HeiseiMin-W3 /CIDSystemInfo << /Registry (Adobe) /Ordering (Japan1) /Supplement 0 >> /DW 1000 >>",
                "<< /Length " + content.Length + " >>\nstream\n" + content + "\nendstream"
            };
            if (unicode is not null) objects.Add("<< /Length " + unicode.Length + " >>\nstream\n" + unicode + "\nendstream");
            if (includeImage) objects.Add("<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Length 3 >>\nstream\nabc\nendstream");
            return BuildPdf(objects);
        }

        private static byte[] BuildPdf(IReadOnlyList<string> objects) {
            StringBuilder pdf = new StringBuilder("%PDF-1.7\n");
            List<int> offsets = new List<int> { 0 };
            for (int index = 0; index < objects.Count; index++) {
                offsets.Add(pdf.Length);
                pdf.Append(index + 1).Append(" 0 obj\n").Append(objects[index]).Append("\nendobj\n");
            }
            int xref = pdf.Length;
            pdf.Append("xref\n0 ").Append(objects.Count + 1).Append("\n0000000000 65535 f \n");
            foreach (int offset in offsets.Skip(1)) pdf.Append(offset.ToString("D10", System.Globalization.CultureInfo.InvariantCulture)).Append(" 00000 n \n");
            pdf.Append("trailer\n<< /Size ").Append(objects.Count + 1).Append(" /Root 1 0 R >>\nstartxref\n").Append(xref).Append("\n%%EOF\n");
            return Encoding.ASCII.GetBytes(pdf.ToString());
        }
    }
}
