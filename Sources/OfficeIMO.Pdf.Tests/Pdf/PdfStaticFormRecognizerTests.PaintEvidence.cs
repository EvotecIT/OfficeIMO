using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed partial class PdfStaticFormRecognizerTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void VisibleTextInsideFieldReportsOccupancyIncludingArtifacts(bool artifact) {
        string value = "BT /F1 12 Tf 100 85 Td (Ada) Tj ET";
        if (artifact) value = "/Artifact BMC " + value + " EMC";
        byte[] source = StaticPdf("0 0 0 RG 1 w 80 80 120 20 re S " + value,
            "/Resources << /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >> ");
        var labels = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 100D, 70D, 120D, 1D) };

        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: labels);
        Assert.Empty(report.Proposals);
        Assert.Contains(report.Diagnostics, static diagnostic => diagnostic.Code == "occupied-field");
    }

    [Fact]
    public void ArtifactTextOutsideFieldDoesNotBecomeALabel() {
        byte[] source = StaticPdf("0 0 0 RG 1 w 80 80 120 20 re S /Artifact BMC BT /F1 12 Tf 10 85 Td (Name) Tj ET EMC",
            "/Resources << /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >> ");

        Assert.Empty(PdfDocument.Load(source).Forms.RecognizeStaticLayout().Proposals);
    }

    [Theory]
    [InlineData(3)]
    [InlineData(81)]
    public void OcrTextInsideFieldReportsOccupancy(int textLength) {
        byte[] source = StaticPdf("0 0 0 RG 1 w 80 80 120 20 re S");
        var labels = new[] {
            new PdfStaticFormTextEvidence(1, "Name", 10D, 100D, 70D, 120D, 1D),
            new PdfStaticFormTextEvidence(1, new string('A', textLength), 100D, 103D, 130D, 117D, 1D)
        };

        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: labels);
        Assert.Empty(report.Proposals);
        Assert.Contains(report.Diagnostics, static diagnostic => diagnostic.Code == "occupied-field");
    }

    [Theory]
    [InlineData("0.5")]
    [InlineData("0")]
    public void ThinStrokeInsideCheckboxReportsOccupancy(string strokeWidth) {
        byte[] source = StaticPdf("0 0 0 RG 1 w 80 80 15 15 re S " + strokeWidth + " w 82 88 m 92 88 l S");
        var labels = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 100D, 70D, 120D, 1D) };

        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: labels);
        Assert.Empty(report.Proposals);
        Assert.Contains(report.Diagnostics, static diagnostic => diagnostic.Code == "occupied-field");
    }

    [Theory]
    [InlineData("20 w 80 80 120 20 re S")]
    [InlineData("20 w 80 80 15 15 re S")]
    [InlineData("40 w 80 100 m 200 100 l S")]
    public void StrokeFillingTheWritingAreaIsNotAnEmptyField(string paint) {
        byte[] source = StaticPdf("0 0 0 RG " + paint);
        var label = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 90D, 70D, 120D, 1D) };

        Assert.Empty(PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label).Proposals);
    }

    [Fact]
    public void DarkNativeLabelOnMatchingOpaqueBackdropIsNotEvidence() {
        OfficeShape backdrop = OfficeShape.Rectangle(90D, 35D);
        backdrop.FillColor = OfficeColor.Black;
        backdrop.StrokeColor = null;
        byte[] source = PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(400D), global::OfficeIMO.OfficeLength.Points(300D)) } })
            .Canvas(canvas => canvas.Shape(backdrop, global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(20D))
                .Text("Name:", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(28D), global::OfficeIMO.OfficeLength.Points(70D), global::OfficeIMO.OfficeLength.Points(20D), color: global::OfficeIMO.OfficeColor.FromRgb(0, 0, 0))
                .Shape(Box(140D, 20D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(28D))).ToBytes();

        Assert.Empty(PdfDocument.Load(source).Forms.RecognizeStaticLayout().Proposals);
    }

    [Fact]
    public void NearlyTransparentOutlineDoesNotProveAField() {
        byte[] source = StaticPdf("q /GS1 gs 0 0 0 RG 1 w 80 80 120 20 re S Q",
            "/Resources << /ExtGState << /GS1 << /CA 0.001 >> >> >>");
        var label = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 100D, 70D, 120D, 1D) };

        Assert.Empty(PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label).Proposals);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void UnsupportedTransferStateCannotProveAnOutline(bool restoreState) {
        byte[] source = StaticPdf("q /GS1 gs " + (restoreState ? "Q " : "") + "0 0 0 RG 1 w 80 80 120 20 re S",
            "/Resources << /ExtGState << /GS1 << /TR << /FunctionType 2 /Domain [0 1] /C0 [1] /C1 [1] /N 1 >> >> >> >>");
        var label = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 100D, 70D, 120D, 1D) };
        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label);
        if (restoreState) Assert.Single(report.Proposals);
        else {
            Assert.Empty(report.Proposals);
            Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "unsupported-effect");
        }
    }

    [Theory]
    [InlineData("0.02", false)]
    [InlineData("1", true)]
    public void NativeLabelRequiresPerceptibleOpacity(string opacity, bool visible) {
        byte[] source = StaticPdf("0 0 0 RG 1 w 80 80 120 20 re S q /GS1 gs BT /F1 12 Tf 10 85 Td (Name) Tj ET Q",
            "/Resources << /ExtGState << /GS1 << /ca " + opacity + " >> >> /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >>");
        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout();
        if (visible) Assert.Single(report.Proposals);
        else Assert.Empty(report.Proposals);
    }

    [Fact]
    public void UnsupportedTransferStateOnNativeLabelDoesNotProvideEvidence() {
        byte[] source = StaticPdf("0 0 0 RG 1 w 80 80 120 20 re S q /GS1 gs BT /F1 12 Tf 10 85 Td (Name) Tj ET Q",
            "/Resources << /ExtGState << /GS1 << /TR << /FunctionType 2 /Domain [0 1] /C0 [1] /C1 [1] /N 1 >> >> >> /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >>");
        Assert.Empty(PdfDocument.Load(source).Forms.RecognizeStaticLayout().Proposals);
    }

    [Theory]
    [InlineData("0.2", false)]
    [InlineData("1", true)]
    public void NativeLabelContrastIncludesItsOpacity(string opacity, bool visible) {
        byte[] source = StaticPdf("0 0 0 RG 1 w 80 80 120 20 re S q /GS1 gs 0.8235294118 g BT /F1 12 Tf 10 85 Td (Name) Tj ET Q",
            "/Resources << /ExtGState << /GS1 << /ca " + opacity + " >> >> /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >>");
        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout();
        if (visible) Assert.Single(report.Proposals);
        else Assert.Empty(report.Proposals);
    }

    [Theory]
    [InlineData("0.2", false)]
    [InlineData("1", true)]
    public void OutlineContrastIncludesItsOpacity(string opacity, bool visible) {
        byte[] source = StaticPdf("q /GS1 gs 0.8235294118 G 1 w 80 80 120 20 re S Q",
            "/Resources << /ExtGState << /GS1 << /CA " + opacity + " >> >> >>");
        var label = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 100D, 70D, 120D, 1D) };
        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label);
        if (visible) Assert.Single(report.Proposals);
        else Assert.Empty(report.Proposals);
    }

    [Theory]
    [InlineData("10 70 0.01 40", false)]
    [InlineData("0 0 240 200", true)]
    public void NativeLabelRequiresItsFullBoundsInsideTheClip(string clip, bool visible) {
        byte[] source = StaticPdf("0 0 0 RG 1 w 80 80 120 20 re S q " + clip + " re W n BT /F1 12 Tf 10 85 Td (Name) Tj ET Q",
            "/Resources << /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >>");
        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout();
        if (visible) Assert.Single(report.Proposals);
        else Assert.Empty(report.Proposals);
    }

    [Fact]
    public void TextOnlyEffectLookupsRespectTheRecognitionWorkBudget() {
        string content = string.Join(" ", Enumerable.Range(0, 20).Select(index =>
            "/GS" + (index % 2 + 1) + " gs BT /F1 12 Tf 10 85 Td (Name) Tj ET"));
        byte[] source = StaticPdf(content,
            "/Resources << /ExtGState << /GS1 << /BM /Multiply >> /GS2 << /BM /Normal >> >> /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >>");
        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfDocument.Load(source).Forms.RecognizeStaticLayout(new PdfStaticFormRecognitionOptions { MaxCandidateScanWork = 10 }));
        Assert.Equal(nameof(PdfStaticFormRecognitionOptions.MaxCandidateScanWork), error.LimitName);
    }

    [Fact]
    public void RepeatedNonrectangularTextClipChecksShareRecognitionWorkBudget() {
        // Different labels, because the same one a point apart would be one label with a shadow.
        string text = string.Join(" ", Enumerable.Range(0, 16).Select(index =>
            $"BT /F1 12 Tf 10 {85 + index} Td (Name {(char)('A' + index)}) Tj ET"));
        byte[] source = StaticPdf("q 0 0 m 240 0 l 120 200 l h W n " + text + " Q",
            "/Resources << /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >>");

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfDocument.Load(source).Forms.RecognizeStaticLayout(
                new PdfStaticFormRecognitionOptions { MaxCandidateScanWork = 100 }));

        Assert.Equal(nameof(PdfStaticFormRecognitionOptions.MaxCandidateScanWork), error.LimitName);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeLabelOverImageNeedsSeparateVisibilityEvidence(bool supplyOcr) {
        byte[] image = PdfPngTestImages.CreateRgbPng(80, 30);
        byte[] source = PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(400D), global::OfficeIMO.OfficeLength.Points(300D)) } })
            .Canvas(canvas => canvas.Image(image, global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(85D), global::OfficeIMO.OfficeLength.Points(35D))
                .Text("Name:", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(28D), global::OfficeIMO.OfficeLength.Points(70D), global::OfficeIMO.OfficeLength.Points(20D))
                .Shape(Box(140D, 20D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(28D))).ToBytes();
        var labels = supplyOcr
            ? new[] { new PdfStaticFormTextEvidence(1, "Name", 20D, 28D, 90D, 48D, 1D) }
            : Array.Empty<PdfStaticFormTextEvidence>();
        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: labels);
        if (supplyOcr) Assert.Single(report.Proposals);
        else Assert.Empty(report.Proposals);
    }

    [Theory]
    [InlineData("[1 10000] 2 d", "80 120 m 200 120 l S")]
    [InlineData("[1 10000] 2 d", "80 80 120 20 re S")]
    [InlineData("[1 10000] 2 d", "80 80 15 15 re S")]
    [InlineData("[1 10000] 2 d", "80 120 m 200 120 l 80 80 m 200 80 l S")]
    [InlineData("[3 3] 0 d", "80 120 m 200 120 l S")]
    public void DashedGeometryRequiresPaintedSegmentEvidence(string dash, string geometry) {
        byte[] source = StaticPdf("0 0 0 RG 1 w " + dash + " " + geometry);
        var label = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 60D, 70D, 80D, 1D) };
        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label);
        Assert.Empty(report.Proposals);
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "unsupported-outline-dash");
    }

    [Fact]
    public void EmptyDashArrayResetsToContinuousWritingLine() {
        byte[] source = StaticPdf("0 0 0 RG 1 w [1 10000] 2 d [] 0 d 80 120 m 200 120 l S");
        var label = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 60D, 70D, 80D, 1D) };
        Assert.Single(PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label).Proposals);
    }

    [Fact]
    public void TightClipAroundUnderlineStillAllowsItsInferredField() {
        byte[] source = StaticPdf("q 79 118 122 3 re W n 0 0 0 RG 1 w 80 120 m 200 120 l S Q");
        var label = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 60D, 70D, 80D, 1D) };

        PdfStaticFormFieldProposal proposal = Assert.Single(
            PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label).Proposals);
        Assert.Equal(PdfStaticFormEvidenceKind.Underline, proposal.EvidenceKind);
    }

    [Theory]
    [InlineData("80 80 l S", true)]
    [InlineData("80 80 l h S", true)]
    [InlineData("80 80 l B", true)]
    [InlineData("80 80 l b", true)]
    [InlineData("B", false)]
    [InlineData("B*", false)]
    [InlineData("b", true)]
    [InlineData("b*", true)]
    [InlineData("S", false)]
    [InlineData("81 80 l S", false)]
    public void RectangleCandidatesRequireCompleteClosingEvidence(string ending, bool closed) {
        byte[] source = StaticPdf("1 g 0 0 0 RG 1 w 80 80 m 200 80 l 200 100 l 80 100 l " + ending);
        var labels = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 100D, 70D, 120D, 1D) };
        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: labels);
        Assert.Equal(closed ? 1 : 0, report.Proposals.Count);
        if (closed) Assert.Equal(PdfStaticFormEvidenceKind.OutlinedField, report.Proposals[0].EvidenceKind);
    }

    [Fact]
    public void RetracedCornerPathDoesNotCreateARectangleCandidate() {
        byte[] source = StaticPdf("0 G 1 w 80 80 m 200 80 l 80 80 l 80 100 l h S");
        var labels = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 100D, 70D, 120D, 1D) };
        Assert.Empty(PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: labels).Proposals);
    }

    [Fact]
    public void RetracedCornerFillDoesNotCreateEmptyFieldEvidence() {
        byte[] source = StaticPdf("BT /F1 12 Tf 110 85 Td (Value) Tj ET " +
            "1 g 100 70 m 200 70 l 100 70 l 100 110 l h f 0 G 1 w 80 80 120 20 re S",
            "/Resources << /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >> ");
        var labels = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 100D, 70D, 120D, 1D) };
        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: labels);
        Assert.Empty(report.Proposals);
    }

    [Fact]
    public void RetracedCornerClipDoesNotMakeAnUnpaintedFieldEligible() {
        byte[] source = StaticPdf("q 80 80 m 200 80 l 80 80 l 80 100 l h W n 0 G 1 w 80 80 120 20 re S Q");
        var labels = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 100D, 70D, 120D, 1D) };
        Assert.Empty(PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: labels).Proposals);
    }

    [Theory]
    [InlineData("80 80 m 200 80 l 80 80 l 80 100 l h", false)]
    [InlineData("70 70 m 210 70 l 210 110 l 70 110 l h", true)]
    public void FormFieldRecognitionRespectsTheInvokingPathClip(string clip, bool visible) {
        const string form = "0 G 1 w 80 80 120 20 re S";
        byte[] source = StaticPdf("q " + clip + " W n /Fm1 Do Q",
            "/Resources << /XObject << /Fm1 5 0 R >> >> ",
            "5 0 obj\n<< /Type /XObject /Subtype /Form /BBox [0 0 240 200] /Resources << >> /Length " +
            form.Length + " >>\nstream\n" + form + "\nendstream\nendobj");
        var labels = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 100D, 70D, 120D, 1D) };
        Assert.Equal(visible ? 1 : 0,
            PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: labels).Proposals.Count);
    }

    [Fact]
    public void BatchedRectanglesProvideIndependentFieldEvidence() {
        byte[] source = StaticPdf("0 0 0 RG 1 w 80 80 120 20 re 80 40 120 20 re S");
        var labels = new[] {
            new PdfStaticFormTextEvidence(1, "First", 10D, 100D, 70D, 120D, 1D),
            new PdfStaticFormTextEvidence(1, "Second", 10D, 140D, 70D, 160D, 1D)
        };

        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: labels);
        Assert.Equal(2, report.Proposals.Count);
    }

    [Fact]
    public void BatchedHorizontalRulesProvideIndependentFieldEvidence() {
        byte[] source = StaticPdf("0 0 0 RG 1 w 80 120 m 200 120 l 80 80 m 200 80 l S");
        var labels = new[] {
            new PdfStaticFormTextEvidence(1, "First", 10D, 60D, 70D, 80D, 1D),
            new PdfStaticFormTextEvidence(1, "Second", 10D, 100D, 70D, 120D, 1D)
        };

        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: labels);
        Assert.Equal(2, report.Proposals.Count);
    }

    [Fact]
    public void ReadingOrderGroupsSlightlyOffsetRightToLeftFieldsIntoOneRow() {
        byte[] source = PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(400D), global::OfficeIMO.OfficeLength.Points(300D)) } })
            .Canvas(canvas => canvas.Shape(Box(80D, 20D), global::OfficeIMO.OfficeLength.Points(70D), global::OfficeIMO.OfficeLength.Points(82D))
                .Shape(Box(80D, 20D), global::OfficeIMO.OfficeLength.Points(250D), global::OfficeIMO.OfficeLength.Points(80D))).ToBytes();
        var labels = new[] {
            new PdfStaticFormTextEvidence(1, "\u05E9\u05DD", 70D, 45D, 140D, 65D, 1D),
            new PdfStaticFormTextEvidence(1, "\u05E2\u05D9\u05E8", 250D, 45D, 320D, 65D, 1D)
        };

        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: labels);
        Assert.Equal(2, report.Proposals.Count);
        Assert.True(report.Proposals[0].VisualBounds.Left > report.Proposals[1].VisualBounds.Left);
    }

    [Fact]
    public void NonrectangularImageClipOutsideFieldDoesNotOccupyIt() {
        const string content = "0 0 0 RG 1 w 80 80 120 20 re S q 190 101 m 210 101 l 210 120 l h W n 150 0 0 60 70 70 cm /Im1 Do Q";
        byte[] source = System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.4", "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /Resources << /XObject << /Im1 5 0 R >> >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length + " >>", "stream", content, "endstream", "endobj",
            "5 0 obj", "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Length 3 >>",
            "stream", "AAA", "endstream", "endobj", "trailer", "<< /Root 1 0 R >>", "%%EOF", ""
        }));
        var label = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 100D, 70D, 120D, 1D) };

        Assert.Single(PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label).Proposals);
    }

    [Fact]
    public void RepeatedImageClipChecksRespectRecognitionWorkBudget() {
        const string image = "q 190 101 m 210 101 l 210 120 l h W n 150 0 0 60 70 70 cm /Im1 Do Q ";
        byte[] source = StaticPdf("0 0 0 RG 1 w 80 80 120 20 re S " +
            string.Concat(Enumerable.Repeat(image, 16)),
            "/Resources << /XObject << /Im1 5 0 R >> >> ",
            "5 0 obj\n<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Length 3 >>\nstream\nAAA\nendstream\nendobj");
        var label = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 100D, 70D, 120D, 1D) };

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfDocument.Load(source).Forms.RecognizeStaticLayout(
                new PdfStaticFormRecognitionOptions { MaxCandidateScanWork = 100 }, label));

        Assert.Equal(nameof(PdfStaticFormRecognitionOptions.MaxCandidateScanWork), error.LimitName);
    }

    [Fact]
    public void LaterWhiteFillCoveringOnlyTheLargeMarkRestoresAnEmptyField() {
        byte[] source = StaticPdf("0 0 0 RG 1 w 80 80 120 20 re S 0 0 0 rg 82 81 116 18 re f 1 1 1 rg 82 81 116 18 re f");
        var label = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 100D, 70D, 120D, 1D) };

        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label);
        Assert.True(report.Proposals.Count == 1,
            "Expected an erased mark; diagnostics: " + string.Join(", ", report.Diagnostics.Select(static diagnostic => diagnostic.Code)));
    }

    [Fact]
    public void LargePaintedValueReportsAnOccupiedField() {
        byte[] source = StaticPdf("0 0 0 RG 1 w 80 80 120 20 re S 0 0 0 rg 82 81 116 18 re f");
        var label = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 100D, 70D, 120D, 1D) };

        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label);
        Assert.Empty(report.Proposals);
        Assert.Contains(report.Diagnostics, static diagnostic => diagnostic.Code == "occupied-field");
    }

    [Theory]
    [InlineData(-1D, 0D, 10D, 10D)]
    [InlineData(0D, -1D, 10D, 10D)]
    public void OcrEvidenceRejectsNegativeVisualOrigin(double left, double top, double right, double bottom) {
        Assert.Throws<ArgumentOutOfRangeException>(() =>
            new PdfStaticFormTextEvidence(1, "Name", left, top, right, bottom, 1D));
    }

    [Theory]
    [InlineData(0, false)]
    [InlineData(1, false)]
    [InlineData(2, false)]
    [InlineData(0, true)]
    [InlineData(1, true)]
    public void PatternedNativeLabelRequiresResolvedPaint(int mode, bool restoreState) {
        string pattern = "q /Pattern cs /P1 scn /Pattern CS /P1 SCN ";
        string content = "0 0 0 RG 1 w 80 80 120 20 re S " + pattern +
            (restoreState ? "Q " : "") + "BT /F1 12 Tf " + mode + " Tr 10 85 Td (Name) Tj ET";
        const string paint = "1 g 0 0 10 10 re f";
        byte[] source = StaticPdf(content,
            "/Resources << /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> /Pattern << /P1 5 0 R >> >> ",
            "5 0 obj\n<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >> /Length " + paint.Length +
            " >>\nstream\n" + paint + "\nendstream\nendobj");

        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout();

        Assert.Equal(restoreState ? 1 : 0, report.Proposals.Count);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TextCrossingTheVisualPageEdgeStillOccupiesTheField(bool cropPage) {
        int pageWidth = cropPage ? 210 : 240;
        string content = "0 0 0 RG 1 w " + (pageWidth - 60) + " 80 55 20 re S " +
            "BT /F1 12 Tf " + (pageWidth - 50) + " 85 Td (ABCDEFGHIJKLMNO) Tj ET";
        byte[] source = StaticPdf(content,
            (cropPage ? "/CropBox [0 0 210 200] " : "") +
            "/Resources << /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >> ");
        var label = new[] { new PdfStaticFormTextEvidence(1, "Name", pageWidth - 140D, 100D, pageWidth - 80D, 120D, 1D) };

        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label);

        Assert.Empty(report.Proposals);
        Assert.Contains(report.Diagnostics, static diagnostic => diagnostic.Code == "occupied-field");
    }

    [Theory]
    [InlineData(2, true)]
    [InlineData(6, true)]
    [InlineData(2, false)]
    public void CombinedTextPaintRetainsVisibleStrokeOccupancy(int mode, bool visibleStroke) {
        byte[] source = StaticPdf("0 0 0 RG 1 w 80 80 120 20 re S q /GS1 gs BT /F1 12 Tf " +
            mode + " Tr 85 85 Td (VALUE) Tj ET Q",
            "/Resources << /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> " +
            "/ExtGState << /GS1 << /ca 0 /CA " + (visibleStroke ? "1" : "0") + " >> >> >> ");
        var label = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 105D, 60D, 120D, 1D) };

        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label);

        Assert.Equal(visibleStroke ? 0 : 1, report.Proposals.Count);
        if (visibleStroke) Assert.Contains(report.Diagnostics, static diagnostic => diagnostic.Code == "occupied-field");
    }

    private static byte[] StaticPdf(string content, string resources = "", string extraObjects = "") =>
        System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.4", "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R " + resources + "/Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length + " >>", "stream", content, "endstream", "endobj",
            extraObjects, "trailer", "<< /Root 1 0 R >>", "%%EOF", ""
        }));

    [Fact]
    public void DarkOutlineOnMatchingOpaqueBackdropIsNotVisible() {
        OfficeShape backdrop = OfficeShape.Rectangle(400D, 300D);
        backdrop.FillColor = OfficeColor.Black;
        backdrop.StrokeColor = null;
        OfficeShape outline = Box(140D, 20D);
        outline.FillColor = null;
        outline.StrokeColor = OfficeColor.Black;
        byte[] source = PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(400D), global::OfficeIMO.OfficeLength.Points(300D)) } })
            .Canvas(canvas => canvas.Shape(backdrop, global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D)).Shape(outline, global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(28D))).ToBytes();
        var label = new[] { new PdfStaticFormTextEvidence(1, "Name", 20D, 28D, 70D, 48D, 1D) };

        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label);

        Assert.Empty(report.Proposals);
        Assert.Contains(report.Diagnostics, static diagnostic => diagnostic.Code == "invisible-outline");
    }

    [Fact]
    public void OpaqueWhiteFieldFillMakesItsDarkOutlineVisibleOnDarkPage() {
        const string content = "0 0 0 rg 0 0 240 200 re f 1 1 1 rg 0 0 0 RG 1 w 80 80 120 20 re B";
        byte[] source = System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.4", "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length + " >>", "stream", content, "endstream", "endobj",
            "trailer", "<< /Root 1 0 R >>", "%%EOF", ""
        }));
        var label = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 100D, 70D, 120D, 1D) };

        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label);
        Assert.True(report.Proposals.Count == 1,
            "Expected a visible empty field; diagnostics: " + string.Join(", ", report.Diagnostics.Select(static diagnostic => diagnostic.Code)));
    }

    [Fact]
    public void SameSizeDarkBackingCanBeAnEmptyOutlinedField() {
        OfficeShape backing = OfficeShape.Rectangle(140D, 20D);
        backing.FillColor = OfficeColor.Black;
        backing.StrokeColor = null;
        OfficeShape outline = Box(140D, 20D);
        outline.FillColor = null;
        outline.StrokeColor = OfficeColor.White;
        byte[] source = PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(400D), global::OfficeIMO.OfficeLength.Points(300D)) } })
            .Canvas(canvas => canvas.Shape(backing, global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(28D)).Shape(outline, global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(28D))).ToBytes();
        var label = new[] { new PdfStaticFormTextEvidence(1, "Name", 20D, 28D, 70D, 48D, 1D) };

        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label);
        Assert.True(report.Proposals.Count == 1,
            "Expected a visible empty field; diagnostics: " + string.Join(", ", report.Diagnostics.Select(static diagnostic => diagnostic.Code)));
    }

    [Fact]
    public void OpaqueWhiteFillCanEraseTheContrastOfAWhiteOutlineOnDarkBacking() {
        const string content = "0 0 0 rg 80 80 120 20 re f 1 1 1 rg 1 1 1 RG 1 w 80 80 120 20 re B";
        byte[] source = System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.4", "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length + " >>", "stream", content, "endstream", "endobj",
            "trailer", "<< /Root 1 0 R >>", "%%EOF", ""
        }));
        var label = new[] { new PdfStaticFormTextEvidence(1, "Name", 10D, 100D, 70D, 120D, 1D) };

        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label);

        Assert.Empty(report.Proposals);
        Assert.Contains(report.Diagnostics, static diagnostic => diagnostic.Code == "invisible-outline");
    }

    [Fact]
    public void DifferenceBlendedWhiteInteriorMarkOccupiesStaticCheckbox() {
        const string content = "0 0 0 RG 1 w 100 100 15 15 re S q /GS1 gs 1 1 1 rg 106 105 3 5 re f Q";
        byte[] source = System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.4", "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /Resources << /ExtGState << /GS1 << /BM /Difference >> >> >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length + " >>", "stream", content, "endstream", "endobj",
            "trailer", "<< /Root 1 0 R >>", "%%EOF", ""
        }));
        var label = new[] { new PdfStaticFormTextEvidence(1, "Agree", 130D, 85D, 200D, 105D, 1D) };

        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label);

        Assert.Empty(report.Proposals);
        Assert.Contains(report.Diagnostics, static diagnostic => diagnostic.Code == "occupied-field");
    }

    [Fact]
    public void ScaledStrokeCrossingCheckboxInteriorIsAnOccupiedMark() {
        const string content = "0 0 0 RG 1 w 100 100 15 15 re S q 5 0 0 5 0 0 cm 0.4 w 19.9 21.5 m 19.9 21.8 l S Q";
        byte[] source = System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.4", "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length + " >>", "stream", content, "endstream", "endobj",
            "trailer", "<< /Root 1 0 R >>", "%%EOF", ""
        }));
        var label = new[] { new PdfStaticFormTextEvidence(1, "Agree", 130D, 85D, 200D, 105D, 1D) };

        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label);

        Assert.Empty(report.Proposals);
        Assert.Contains(report.Diagnostics, static diagnostic => diagnostic.Code == "occupied-field");
    }

    [Fact]
    public void NonuniformlyScaledStrokeUsesItsMaximumVisibleEnvelope() {
        const string content = "0 0 0 RG 1 w 100 100 15 15 re S q 10 0 0 0.1 0 0 cm 0.4 w 9.85 1050 m 9.85 1100 l S Q";
        byte[] source = System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.4", "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length + " >>", "stream", content, "endstream", "endobj",
            "trailer", "<< /Root 1 0 R >>", "%%EOF", ""
        }));
        var label = new[] { new PdfStaticFormTextEvidence(1, "Agree", 130D, 85D, 200D, 105D, 1D) };

        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label);

        Assert.Empty(report.Proposals);
        Assert.Contains(report.Diagnostics, static diagnostic => diagnostic.Code == "occupied-field");
    }

    [Fact]
    public void ThickRectangleStrokeOutsideCheckboxGeometryOccupiesItsInterior() {
        const string content = "0 0 0 RG 1 w 100 100 15 15 re S q 4 w 97 105 2 5 re S Q";
        byte[] source = System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.4", "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length + " >>", "stream", content, "endstream", "endobj",
            "trailer", "<< /Root 1 0 R >>", "%%EOF", ""
        }));
        var label = new[] { new PdfStaticFormTextEvidence(1, "Agree", 130D, 85D, 200D, 105D, 1D) };

        PdfStaticFormRecognitionReport report = PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: label);

        Assert.Empty(report.Proposals);
        Assert.Contains(report.Diagnostics, static diagnostic => diagnostic.Code == "occupied-field");
    }

    [Fact]
    public void OpaqueImageOverNativeLabelDoesNotSupportAFieldProposal() {
        byte[] image = PdfPngTestImages.CreateRgbPng(80, 30);
        byte[] source = PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(400D), global::OfficeIMO.OfficeLength.Points(300D)) } })
            .Canvas(canvas => canvas.Text("Name:", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(28D), global::OfficeIMO.OfficeLength.Points(70D), global::OfficeIMO.OfficeLength.Points(20D))
                .Shape(Box(140D, 20D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(28D))
                .Image(image, global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(95D), global::OfficeIMO.OfficeLength.Points(35D))).ToBytes();

        Assert.Empty(PdfDocument.Load(source).Forms.RecognizeStaticLayout().Proposals);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void JpxEmbeddedAlphaNeedsSeparateLabelVisibilityEvidence(bool suppliedOcr) {
        const string content = "BT /F1 12 Tf 20 160 Td (Name:) Tj ET 1 w 105 145 115 20 re S q 90 0 0 30 10 145 cm /Im1 Do Q";
        const string jpx = "unsupported";
        byte[] source = System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.7", "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /Resources << /Font << /F1 5 0 R >> /XObject << /Im1 6 0 R >> >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length + " >>", "stream", content, "endstream", "endobj",
            "5 0 obj", "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>", "endobj",
            "6 0 obj", "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /JPXDecode /SMaskInData 1 /Length " + jpx.Length + " >>",
            "stream", jpx, "endstream", "endobj",
            "trailer", "<< /Root 1 0 R /Size 7 >>", "%%EOF", ""
        }));

        PdfExtractedImage extracted = Assert.Single(PdfReadDocument.Open(source).Pages[0].GetImages());
        Assert.True(extracted.HasTransparencyMask);
        var ocr = suppliedOcr ? new[] { new PdfStaticFormTextEvidence(1, "Name", 20D, 30D, 70D, 50D, 1D) } : null;
        Assert.Equal(suppliedOcr ? 1 : 0, PdfDocument.Load(source).Forms.RecognizeStaticLayout(ocrText: ocr).Proposals.Count);
    }

}
