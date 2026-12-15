using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfReviewComparerTests {
    [Fact]
    public void ChangedPixelsOutsideSkipsUnchangedRowsWithoutLosingCoverage() {
        var changed = new System.Collections.BitArray(12);
        changed[0] = true;
        changed[11] = true;
        var page = new PdfVisualPageComparison(1, 1, false, 2, 6, 12, 2, 255, 0D,
            Array.Empty<byte>(), Array.Empty<byte>(), Array.Empty<byte>(), false,
            new PdfPixelRegion(0, 0, 2, 6), changed,
            Array.Empty<PdfRenderCapabilityDiagnostic>(), Array.Empty<PdfRenderCapabilityDiagnostic>());

        Assert.False(page.HasChangedPixelsOutside(new[] {
            new PdfPixelRegion(0, 0, 1, 1), new PdfPixelRegion(1, 5, 1, 1)
        }, default));
        Assert.True(page.HasChangedPixelsOutside(new[] { new PdfPixelRegion(0, 0, 1, 1) }, default));
    }

    [Fact]
    public void ReviewsOnlyChangedPageWhenRepeatedImagesAppearOnAlignedPages() {
        byte[] image = PdfPngTestImages.CreateRgbPng(20, 60, 180);
        static PdfDocument Make(byte[] image, string lastText) {
            PdfDocument document = PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } });
            for (int index = 0; index < 4; index++) {
                if (index > 0) document.PageBreak();
                string text = index == 3 ? lastText : "Unchanged";
                document.Canvas(canvas => canvas.Image(image, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(50D), global::OfficeIMO.OfficeLength.Points(40D), global::OfficeIMO.OfficeLength.Points(40D))
                    .Text(text, global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(25D)));
            }
            return PdfDocument.Load(document.ToBytes());
        }

        PdfReviewComparisonReport report = Make(image, "Original").Proof.CompareReview(Make(image, "Revised"));

        PdfReviewPageComparison page = Assert.Single(report.Pages);
        Assert.Equal(4, page.ExpectedPageNumber);
        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.TextChanged);
    }

    [Fact]
    public void UnusedDashPatternsDoNotConsumeReviewComparisonWork() {
        string sharedDashPrefix = string.Join(" ", Enumerable.Repeat("1", 9_999));
        string rectangles = string.Concat(Enumerable.Repeat("-1000 -1000 10 10 re f\n", 120));
        static string Content(string text, string dashPrefix, string lastDash, string rectangles) =>
            "[" + dashPrefix + " " + lastDash + "] 0 d " + rectangles +
            "BT /F1 12 Tf 25 90 Td (" + text + ") Tj ET";
        PdfDocument expected = PdfDocument.Load(InvisibleTextOperationsPdf(
            Content("ABC", sharedDashPrefix, "2", rectangles)));
        PdfDocument actual = PdfDocument.Load(InvisibleTextOperationsPdf(
            Content("DEF", sharedDashPrefix, "3", rectangles)));

        PdfReviewComparisonReport report = expected.Proof.CompareReview(actual);

        Assert.False(report.IsMatch);
        Assert.Contains(Assert.Single(report.Pages).Changes, change => change.Kind == PdfReviewChangeKind.TextChanged);
    }

    [Fact]
    public void ClassifiesChangedTextAndRetainsRenderedPageProof() {
        PdfDocument expected = Page("Original", 20D);
        PdfDocument actual = Page("Revised", 20D);

        PdfReviewComparisonReport report = expected.Proof.CompareReview(actual);

        Assert.False(report.IsMatch);
        Assert.Equal(PdfPageChangeKind.ModifiedCandidate, Assert.Single(report.PageAlignment.Changes).Kind);
        PdfReviewPageComparison page = Assert.Single(report.Pages);
        PdfReviewChange change = Assert.Single(page.Changes);
        Assert.Equal(PdfReviewChangeKind.TextChanged, change.Kind);
        Assert.Equal("Original", change.ExpectedText);
        Assert.Equal("Revised", change.ActualText);
        Assert.NotNull(change.ExpectedBounds);
        Assert.NotNull(change.ActualBounds);
        PdfVisualPageComparison visual = Assert.IsType<PdfVisualPageComparison>(page.Visual);
        Assert.NotNull(visual.ChangedBounds);
        Assert.NotEmpty(visual.DiffPng);
    }

    [Fact]
    public void MixedTextAndVectorChangeRetainsUnclassifiedVisualEvidence() {
        PdfDocument expected = TextAndVector("Original", OfficeIMO.OfficeColor.Black);
        PdfDocument actual = TextAndVector("Revised", OfficeIMO.OfficeColor.Red);

        PdfReviewPageComparison page = Assert.Single(expected.Proof.CompareReview(actual).Pages);

        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.TextChanged);
        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.UnclassifiedVisual);
    }

    [Fact]
    public void VectorChangeInsideChangedTextBoundsRemainsUnclassified() {
        static PdfDocument Make(string text, OfficeIMO.OfficeColor color) {
            var line = OfficeIMO.Drawing.OfficeShape.Rectangle(22D, 2D);
            line.FillColor = color;
            line.StrokeColor = null;
            return PdfDocument.Load(PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } })
                .Canvas(canvas => canvas.Text(text, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D)).Shape(line, global::OfficeIMO.OfficeLength.Points(42D), global::OfficeIMO.OfficeLength.Points(27D)))
                .ToBytes());
        }

        PdfReviewPageComparison page = Assert.Single(Make("Original", OfficeIMO.OfficeColor.Black)
            .Proof.CompareReview(Make("Revised", OfficeIMO.OfficeColor.Red)).Pages);

        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.TextChanged);
        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.UnclassifiedVisual);
    }

    [Fact]
    public void UnchangedOutlineAroundChangedTextDoesNotAddVisualUncertainty() {
        static PdfDocument Make(string text) {
            var outline = OfficeIMO.Drawing.OfficeShape.Rectangle(100D, 25D);
            outline.FillColor = null;
            outline.StrokeColor = OfficeIMO.OfficeColor.Black;
            return PdfDocument.Load(PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } })
                .Canvas(canvas => canvas.Shape(outline, global::OfficeIMO.OfficeLength.Points(18D), global::OfficeIMO.OfficeLength.Points(18D)).Text(text, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D)))
                .ToBytes());
        }

        PdfReviewPageComparison page = Assert.Single(Make("Original").Proof.CompareReview(Make("Revised")).Pages);

        Assert.Equal(PdfReviewChangeKind.TextChanged, Assert.Single(page.Changes).Kind);
    }

    [Fact]
    public void InsertedTextBeforeUnchangedVectorDoesNotMakeTheVectorAChange() {
        static PdfDocument Make(bool insertText) {
            var outline = OfficeIMO.Drawing.OfficeShape.Rectangle(100D, 25D);
            outline.FillColor = null;
            outline.StrokeColor = OfficeIMO.OfficeColor.Black;
            return PdfDocument.Load(PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } })
                .Canvas(canvas => {
                    canvas.Text("Name", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D));
                    if (insertText) canvas.Text("Added", global::OfficeIMO.OfficeLength.Points(38D), global::OfficeIMO.OfficeLength.Points(21D), global::OfficeIMO.OfficeLength.Points(70D), global::OfficeIMO.OfficeLength.Points(20D));
                    canvas.Shape(outline, global::OfficeIMO.OfficeLength.Points(18D), global::OfficeIMO.OfficeLength.Points(18D));
                }).ToBytes());
        }

        PdfReviewPageComparison page = Assert.Single(Make(false).Proof.CompareReview(Make(true)).Pages);

        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.TextChanged);
        Assert.DoesNotContain(page.Changes, static change => change.Kind == PdfReviewChangeKind.UnclassifiedVisual);
    }

    [Fact]
    public void ReorderedNonoverlappingVectorsRemainUnchangedAroundEditedText() {
        const string textBefore = "BT /F1 12 Tf 25 90 Td (ABC) Tj ET";
        const string textAfter = "BT /F1 12 Tf 25 90 Td (DEF) Tj ET";
        PdfDocument expected = PdfDocument.Load(InvisibleTextOperationsPdf(
            "0 0 0 RG 20 80 100 25 re S 140 80 60 25 re S " + textBefore));
        PdfDocument actual = PdfDocument.Load(InvisibleTextOperationsPdf(
            "0 0 0 RG 140 80 60 25 re S 20 80 100 25 re S " + textAfter));

        PdfReviewPageComparison page = Assert.Single(expected.Proof.CompareReview(actual).Pages);

        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.TextChanged);
        Assert.DoesNotContain(page.Changes, static change => change.Kind == PdfReviewChangeKind.UnclassifiedVisual);
    }

    [Fact]
    public void VectorMovedAcrossTextPaintRetainsCompositingUncertainty() {
        const string textBefore = "1 1 1 rg BT /F1 12 Tf 25 90 Td (ABC) Tj ET";
        const string textAfter = "1 1 1 rg BT /F1 12 Tf 25 90 Td (DEF) Tj ET";
        const string cover = "0 0 0 rg 20 80 100 25 re f";
        PdfDocument expected = PdfDocument.Load(InvisibleTextOperationsPdf(textBefore + " " + cover));
        PdfDocument actual = PdfDocument.Load(InvisibleTextOperationsPdf(cover + " " + textAfter));

        PdfReviewPageComparison page = Assert.Single(expected.Proof.CompareReview(actual).Pages);

        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.TextChanged);
        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.UnclassifiedVisual);
    }

    [Fact]
    public void VectorLayerChangeAroundMovedTextRemainsUncertain() {
        const string cover = "0 0 0 rg 20 80 140 25 re f";
        PdfDocument expected = PdfDocument.Load(InvisibleTextOperationsPdf(
            "1 1 1 rg BT /F1 12 Tf 25 90 Td (ABC) Tj ET " + cover));
        PdfDocument actual = PdfDocument.Load(InvisibleTextOperationsPdf(
            cover + " 1 1 1 rg BT /F1 12 Tf 110 90 Td (DEF) Tj ET"));

        PdfReviewPageComparison page = Assert.Single(expected.Proof.CompareReview(actual).Pages);

        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.UnclassifiedVisual);
    }

    [Fact]
    public void UnsupportedPaintRetainsExplicitReviewUncertainty() {
        static byte[] Pdf(string operation) => System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.4", "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + operation.Length + " >>", "stream", operation, "endstream", "endobj",
            "trailer", "<< /Root 1 0 R /Size 5 >>", "%%EOF", ""
        }));
        PdfDocument expected = PdfDocument.Load(Pdf("UnknownPaintA"));
        PdfDocument actual = PdfDocument.Load(Pdf("UnknownPaintB"));

        PdfReviewComparisonReport report = expected.Proof.CompareReview(actual);

        Assert.False(report.IsMatch);
        PdfReviewPageComparison page = Assert.Single(report.Pages);
        Assert.Equal(0, Assert.IsType<PdfVisualPageComparison>(page.Visual).DifferentPixels);
        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.RenderUncertain);
    }

    [Fact]
    public void ToleratedPageDoesNotSpendRetainedArtifactByteBudget() {
        var options = new PdfReviewComparisonOptions();
        options.Visual.AllowedDifferenceRatio = 1D;
        options.Visual.MaxTotalOutputBytes = 1L;

        PdfReviewComparisonReport report = TextAndVector("Same", OfficeIMO.OfficeColor.Black)
            .Proof.CompareReview(TextAndVector("Same", OfficeIMO.OfficeColor.Red), options);

        Assert.True(report.IsMatch);
        Assert.Empty(report.Pages);
    }

    private static PdfDocument TextAndVector(string text, OfficeIMO.OfficeColor color) {
        var rectangle = OfficeIMO.Drawing.OfficeShape.Rectangle(30D, 30D);
        rectangle.FillColor = color;
        rectangle.StrokeColor = null;
        return PdfDocument.Load(PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } })
            .Canvas(canvas => canvas.Text(text, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D)).Shape(rectangle, global::OfficeIMO.OfficeLength.Points(180D), global::OfficeIMO.OfficeLength.Points(110D)))
            .ToBytes());
    }

    [Fact]
    public void ClassifiesMovedTextAndReportsPageInsertionSeparately() {
        PdfReviewComparisonReport moved = Page("Move me", 20D).Proof.CompareReview(Page("Move me", 80D));
        Assert.Equal(PdfReviewChangeKind.TextMoved, Assert.Single(Assert.Single(moved.Pages).Changes).Kind);

        PdfDocument expected = Pages("Alpha", "Bravo");
        PdfDocument actual = Pages("Intro", "Alpha", "Bravo");
        PdfReviewComparisonReport inserted = expected.Proof.CompareReview(actual);
        Assert.Empty(inserted.Pages);
        Assert.Single(inserted.PageAlignment.Changes, static change => change.Kind == PdfPageChangeKind.Inserted);
        Assert.False(inserted.IsMatch);
    }

    [Fact]
    public void EnforcesChangedPairBudgetBeforeDetailedComparison() {
        PdfDocument expected = Pages("First", "Second");
        PdfDocument actual = Pages("Changed first", "Changed second");
        Assert.Throws<OfficeLimitExceededException>(() => expected.Proof.CompareReview(actual,
            new PdfReviewComparisonOptions { MaxChangedPagePairs = 1 }));
    }

    [Fact]
    public void IgnoredPixelRegionAlsoExcludesItsSemanticTextChange() {
        PdfDocument expected = Page("Original", 20D);
        PdfDocument actual = Page("Revised", 20D);
        var options = new PdfReviewComparisonOptions();
        options.Visual.IgnoredRegions.Add(new PdfPixelRegion(0, 0, 240, 180));

        PdfReviewComparisonReport report = expected.Proof.CompareReview(actual, options);

        Assert.True(report.IsMatch);
        Assert.Empty(report.Pages);
    }

    [Fact]
    public void PartialPixelMaskRetainsTextBlockChangeForReview() {
        PdfDocument expected = Page("Invoice 123", 20D);
        PdfDocument actual = Page("Invoice 999", 20D);
        PdfPixelRegion changed = Assert.IsType<PdfPixelRegion>(
            expected.Proof.CompareVisualPages(1, actual, 1).ChangedBounds);
        var options = new PdfReviewComparisonOptions();
        options.Visual.IgnoredRegions.Add(changed);

        PdfReviewComparisonReport report = expected.Proof.CompareReview(actual, options);

        Assert.False(report.IsMatch);
        PdfReviewPageComparison page = Assert.Single(report.Pages);
        Assert.Null(page.Visual);
        Assert.Equal(PdfReviewChangeKind.TextChanged, Assert.Single(page.Changes).Kind);
    }

    [Fact]
    public void DetectsChangedSearchableTextWhenRenderedPixelsMatch() {
        PdfDocument expected = PdfDocument.Load(InvisibleTextPdf("Searchable original"));
        PdfDocument actual = PdfDocument.Load(InvisibleTextPdf("Searchable revised"));

        PdfReviewComparisonReport report = expected.Proof.CompareReview(actual);

        Assert.Equal(PdfPageChangeKind.Unchanged, Assert.Single(report.PageAlignment.Changes).Kind);
        PdfReviewPageComparison page = Assert.Single(report.Pages);
        Assert.Null(page.Visual);
        Assert.Equal(PdfReviewChangeKind.TextChanged, Assert.Single(page.Changes).Kind);
        Assert.False(report.IsMatch);
    }

    [Fact]
    public void InvisibleTextChangeDoesNotCoverAnUnrelatedRenderedChange() {
        PdfDocument expected = PdfDocument.Load(InvisibleTextPdf("Searchable original",
            vectorPaint: "0 0 0 rg 20 87 70 5 re f"));
        PdfDocument actual = PdfDocument.Load(InvisibleTextPdf("Searchable revised",
            vectorPaint: "1 0 0 rg 20 87 70 5 re f"));

        PdfReviewPageComparison page = Assert.Single(expected.Proof.CompareReview(actual).Pages);

        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.TextChanged);
        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.UnclassifiedVisual);
    }

    [Fact]
    public void DetectsChangedActualTextWhitespaceWhenRenderedPixelsMatch() {
        PdfDocument expected = PdfDocument.Load(InvisibleTextPdf("Visible", actualTextHex: "FEFF004100200042"));
        PdfDocument actual = PdfDocument.Load(InvisibleTextPdf("Visible", actualTextHex: "FEFF004100A00042"));

        Assert.Equal("A B", Assert.Single(PdfReadDocument.Open(expected.ToBytes()).Pages[0].GetTextSpans()).SourceActualText);
        Assert.Equal("A\u00a0B", Assert.Single(PdfReadDocument.Open(actual.ToBytes()).Pages[0].GetTextSpans()).SourceActualText);

        PdfReviewPageComparison page = Assert.Single(expected.Proof.CompareReview(actual).Pages);

        PdfReviewChange change = Assert.Single(page.Changes);
        Assert.Equal(PdfReviewChangeKind.TextChanged, change.Kind);
        Assert.Equal("A B", change.ExpectedText);
        Assert.Equal("A\u00a0B", change.ActualText);
    }

    [Fact]
    public void ChangedActualTextKeepsWhitespaceInCorrespondingBlockEvidence() {
        static string Hex(string value) => "FEFF" + BitConverter.ToString(
            System.Text.Encoding.BigEndianUnicode.GetBytes(value)).Replace("-", string.Empty);
        PdfDocument before = PdfDocument.Load(InvisibleTextPdf("Old", actualTextHex: Hex("Old  Name")));
        PdfDocument after = PdfDocument.Load(InvisibleTextPdf("New", actualTextHex: Hex("New  Name")));

        PdfReviewChange change = Assert.Single(Assert.Single(before.Proof.CompareReview(after).Pages).Changes);

        Assert.Equal(PdfReviewChangeKind.TextChanged, change.Kind);
        Assert.Equal("Old  Name", change.ExpectedText);
        Assert.Equal("New  Name", change.ActualText);
    }

    [Fact]
    public void ActualTextSubstitutionPreservesLayoutInsertedSpace() {
        var first = new PdfTextSpan("A", "F1", 12D, 10D, 20D, 0D, null, true, 0D, null, null,
            hasActualText: true);
        first.SetSourceActualText("X");
        var second = new PdfTextSpan("B", "F1", 12D, 30D, 20D);
        var block = new PdfLogicalTextBlock(1, PdfLogicalElementKind.TextBlock, "A B", 10D, 40D,
            20D, 12D, new[] { first, second });

        Assert.Equal("X B", PdfReviewSemanticComparer.ReconstructSemanticText(block));
    }

    [Fact]
    public void ActualTextSubstitutionUsesPositionForDuplicateSpans() {
        var visualRight = new PdfTextSpan("A", "F1", 12D, 30D, 20D, 0D, null, true, 0D, null, null,
            hasActualText: true);
        visualRight.SetSourceActualText("X");
        var visualLeft = new PdfTextSpan("A", "F1", 12D, 10D, 20D);
        var block = new PdfLogicalTextBlock(1, PdfLogicalElementKind.TextBlock, "A A", 10D, 40D,
            20D, 12D, new[] { visualRight, visualLeft });

        Assert.Equal("A X", PdfReviewSemanticComparer.ReconstructSemanticText(block));
    }

    [Fact]
    public void FarOffPageTextDoesNotOverflowVisualRegionConversion() {
        PdfDocument expected = PdfDocument.Load(InvisibleTextPdf("Before", x: 1e12D, visibleText: true,
            vectorPaint: "0 0 0 rg 20 20 20 20 re f"));
        PdfDocument actual = PdfDocument.Load(InvisibleTextPdf("After", x: 1e12D, visibleText: true,
            vectorPaint: "1 0 0 rg 20 20 20 20 re f"));

        PdfReviewPageComparison page = Assert.Single(expected.Proof.CompareReview(actual).Pages);

        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.TextChanged);
    }

    [Fact]
    public void ActualTextSubstitutionPreservesRightToLeftReadingOrder() {
        var visualLeft = new PdfTextSpan("\u05D0\u05D1", "F1", 12D, 10D, 20D);
        var visualRight = new PdfTextSpan("\u05D2\u05D3", "F1", 12D, 40D, 20D, 0D, null, true, 0D, null, null,
            hasActualText: true);
        visualRight.SetSourceActualText("\u05E9\u05DD");
        var block = new PdfLogicalTextBlock(1, PdfLogicalElementKind.TextBlock,
            "\u05D2\u05D3 \u05D0\u05D1", 10D, 55D, 20D, 12D, new[] { visualLeft, visualRight });

        Assert.Equal("\u05E9\u05DD \u05D0\u05D1", PdfReviewSemanticComparer.ReconstructSemanticText(block));
    }

    [Fact]
    public void ActualTextMappingRejectsExcessiveAmbiguousSpanWork() {
        PdfTextSpan[] spans = Enumerable.Range(0, 2_000)
            .Select(static _ => new PdfTextSpan("A", "F1", 12D, 10D, 20D))
            .ToArray();
        spans[0] = new PdfTextSpan("A", "F1", 12D, 10D, 20D, 0D, null, true, 0D, null, null,
            hasActualText: true);
        spans[0].SetSourceActualText("X");
        var block = new PdfLogicalTextBlock(1, PdfLogicalElementKind.TextBlock,
            new string('A', 2_000), 10D, 40D, 20D, 12D, spans);

        Assert.Throws<OfficeLimitExceededException>(() => PdfReviewSemanticComparer.ReconstructSemanticText(block));
    }

    [Fact]
    public void ConfiguredButUnusedMaskDoesNotCompareExactScansByPayload() {
        const string content = "q 240 0 0 180 0 0 cm /Im0 Do Q\n";
        PdfDocument expected = PdfDocument.Load(ImageWithPaintStatePdf("ABCDEF", content, width: 1));
        PdfDocument actual = PdfDocument.Load(ImageWithPaintStatePdf("ABCXYZ", content, width: 1));
        var options = new PdfReviewComparisonOptions();
        options.Visual.IgnoredRegions.Add(new PdfPixelRegion(0, 0, 20, 20));

        PdfReviewComparisonReport report = expected.Proof.CompareReview(actual, options);

        Assert.False(Assert.Single(report.PageAlignment.Changes).UsesIgnoredRegions);
        Assert.True(report.IsMatch);
    }

    [Fact]
    public void IdenticalWhiteRasterStillReportsChangedScanPlacement() {
        byte[] white = PdfPngTestImages.CreateRgbPng(255, 255, 255);
        var pageOptions = new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } };
        PdfDocument expected = PdfDocument.Load(PdfDocument.Create(pageOptions)
            .Canvas(canvas => canvas.Image(white, global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D))).ToBytes());
        PdfDocument actual = PdfDocument.Load(PdfDocument.Create(pageOptions)
            .Canvas(canvas => canvas.Image(white, global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(220D), global::OfficeIMO.OfficeLength.Points(160D))).ToBytes());

        Assert.True(expected.Proof.CompareVisual(actual).IsMatch);
        PdfReviewPageComparison page = Assert.Single(expected.Proof.CompareReview(actual).Pages);

        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.ScannedPageUncertain);
    }

    [Fact]
    public void RemovingAnExactWhiteScanStillReportsSemanticUncertainty() {
        byte[] white = PdfPngTestImages.CreateRgbPng(255, 255, 255);
        var pageOptions = new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } };
        PdfDocument scanned = PdfDocument.Load(PdfDocument.Create(pageOptions)
            .Canvas(canvas => canvas.Image(white, global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D))
                .Text("Anchor", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D))).ToBytes());
        PdfDocument blank = PdfDocument.Load(PdfDocument.Create(pageOptions)
            .Canvas(canvas => canvas.Text("Anchor", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D))).ToBytes());

        PdfReviewComparisonReport report = scanned.Proof.CompareReview(blank);

        Assert.False(report.IsMatch);
        Assert.Contains(Assert.Single(report.Pages).Changes,
            static change => change.Kind == PdfReviewChangeKind.ScannedPageUncertain);
    }

    [Fact]
    public void FullyIgnoredScanDoesNotReportItsRemoval() {
        byte[] white = PdfPngTestImages.CreateRgbPng(255, 255, 255);
        var pageOptions = new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(400D), global::OfficeIMO.OfficeLength.Points(180D)) } };
        PdfDocument scanned = PdfDocument.Load(PdfDocument.Create(pageOptions)
            .Canvas(canvas => canvas.Image(white, global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(360D), global::OfficeIMO.OfficeLength.Points(180D))
                .Text("Anchor", global::OfficeIMO.OfficeLength.Points(370D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(28D), global::OfficeIMO.OfficeLength.Points(20D))).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        PdfDocument blank = PdfDocument.Load(PdfDocument.Create(pageOptions)
            .Canvas(canvas => canvas.Text("Anchor", global::OfficeIMO.OfficeLength.Points(370D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(28D), global::OfficeIMO.OfficeLength.Points(20D))).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var options = new PdfReviewComparisonOptions();
        options.Visual.IgnoredRegions.Add(new PdfPixelRegion(0, 0, 360, 180));

        PdfReviewComparisonReport report = scanned.Proof.CompareReview(blank, options);

        Assert.True(report.IsMatch, "Alignment: " + string.Join(",", report.PageAlignment.Changes.Select(static change => change.Kind)) +
            "; changes: " + string.Join(",", report.Pages.SelectMany(static page => page.Changes).Select(static change => change.Kind)));
        Assert.DoesNotContain(report.Pages.SelectMany(static page => page.Changes),
            static change => change.Kind == PdfReviewChangeKind.ScannedPageUncertain);
    }

    [Fact]
    public void DetectsChangedActualTextAfterRotatedTextProjection() {
        PdfDocument expected = PdfDocument.Load(InvisibleTextPdf("Visible", rotated: true, actualTextHex: "FEFF004100200042"));
        PdfDocument actual = PdfDocument.Load(InvisibleTextPdf("Visible", rotated: true, actualTextHex: "FEFF004100A00042"));

        PdfReviewChange change = Assert.Single(Assert.Single(expected.Proof.CompareReview(actual).Pages).Changes);

        Assert.Equal(PdfReviewChangeKind.TextChanged, change.Kind);
        Assert.Equal("A B", change.ExpectedText);
        Assert.Equal("A\u00a0B", change.ActualText);
    }

    [Fact]
    public void SmallInvisibleTextMoveRemainsASemanticChange() {
        PdfDocument expected = PdfDocument.Load(InvisibleTextPdf("Searchable  text", y: 90D));
        PdfDocument moved = PdfDocument.Load(InvisibleTextPdf("Searchable  text", y: 92D));

        Assert.Contains(Assert.Single(expected.Proof.CompareReview(moved).Pages).Changes,
            static change => change.Kind == PdfReviewChangeKind.TextMoved);
    }

    [Fact]
    public void AlignsReorderedPagesUsingTheSelectedIgnoreRegion() {
        PdfDocument expected = PagesWithHeaders(("Old A", "Alpha"), ("Old B", "Bravo"));
        PdfDocument actual = PagesWithHeaders(("New B", "Bravo"), ("New A", "Alpha"));
        var options = new PdfReviewComparisonOptions();
        options.Visual.IgnoredRegions.Add(new PdfPixelRegion(0, 0, 240, 55));

        PdfReviewComparisonReport report = expected.Proof.CompareReview(actual, options);

        Assert.Empty(report.Pages);
        Assert.Contains(report.PageAlignment.Changes, static change =>
            change.ExpectedPageNumber == 1 && change.ActualPageNumber == 2 && change.UsesIgnoredRegions && !change.IsExactRenderedMatch);
        Assert.Contains(report.PageAlignment.Changes, static change =>
            change.ExpectedPageNumber == 2 && change.ActualPageNumber == 1 && change.UsesIgnoredRegions && !change.IsExactRenderedMatch);
    }

    [Fact]
    public void ExactPageMatchDoesNotClaimIgnoredPixelsWereNeeded() {
        PdfDocument document = Page("Same", 20D);
        var options = new PdfReviewComparisonOptions();
        options.Visual.IgnoredRegions.Add(new PdfPixelRegion(0, 0, 240, 55));

        PdfReviewComparisonReport report = document.Proof.CompareReview(PdfDocument.Load(document.ToBytes()), options);

        PdfPageChange alignment = Assert.Single(report.PageAlignment.Changes);
        Assert.True(alignment.IsExactRenderedMatch);
        Assert.False(alignment.UsesIgnoredRegions);
        Assert.True(report.IsMatch);
    }

    [Fact]
    public void CountsSemanticOnlyChangedPagesAgainstThePairBudget() {
        PdfDocument expected = PdfDocument.Merge(new PdfMergeOptions(),
            PdfDocument.Load(InvisibleTextPdf("Original one")), PdfDocument.Load(InvisibleTextPdf("Original two")));
        PdfDocument actual = PdfDocument.Merge(new PdfMergeOptions(),
            PdfDocument.Load(InvisibleTextPdf("Revised one")), PdfDocument.Load(InvisibleTextPdf("Revised two")));

        Assert.Throws<OfficeLimitExceededException>(() => expected.Proof.CompareReview(actual,
            new PdfReviewComparisonOptions { MaxChangedPagePairs = 1 }));
    }

    [Fact]
    public void KeepsRotatedInvisibleTextInSemanticComparison() {
        PdfDocument expected = PdfDocument.Load(InvisibleTextPdf("Original", rotated: true));
        PdfDocument actual = PdfDocument.Load(InvisibleTextPdf("Revised", rotated: true));

        PdfReviewComparisonReport report = expected.Proof.CompareReview(actual);

        Assert.False(report.IsMatch);
        Assert.Contains(Assert.Single(report.Pages).Changes, static change =>
            change.Kind == PdfReviewChangeKind.TextChanged);
    }

    [Fact]
    public void ClippedTextDoesNotClaimAnUnrelatedVisiblePaintChange() {
        PdfDocument expected = PdfDocument.Load(InvisibleTextPdf("Original", clippedText: true,
            vectorPaint: "0 0 0 rg 20 83 70 12 re f"));
        PdfDocument actual = PdfDocument.Load(InvisibleTextPdf("Revised", clippedText: true,
            vectorPaint: "1 0 0 rg 20 83 70 12 re f"));

        PdfReviewPageComparison page = Assert.Single(expected.Proof.CompareReview(actual).Pages);

        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.TextChanged);
        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.UnclassifiedVisual);
    }

    [Fact]
    public void ReviewRejectsIgnoredRegionWorkBeforeRasterizing() {
        PdfDocument page = PdfDocument.Load(PdfDocument.Create(new PdfCreateOptions {
            PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(600D), global::OfficeIMO.OfficeLength.Points(400D)) }
        }).Canvas(canvas => canvas.Text("Page", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D))).ToBytes());
        var options = new PdfReviewComparisonOptions();
        for (int index = 0; index < 1000; index++) {
            options.Visual.IgnoredRegions.Add(new PdfPixelRegion(0, 0, 600, 400));
        }

        OfficeLimitExceededException failure = Assert.Throws<OfficeLimitExceededException>(() => page.Proof.CompareReview(page, options));

        Assert.Equal(nameof(PdfReadLimitKind.UnderstandingArtifacts), failure.LimitName);
    }

    [Fact]
    public void OrdersMixedTextChangesByPagePosition() {
        PdfDocument expected = PdfDocument.Load(PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } })
            .Canvas(canvas => {
                canvas.Text("Remove", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(15D), global::OfficeIMO.OfficeLength.Points(130D), global::OfficeIMO.OfficeLength.Points(20D));
                canvas.Text("Original", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(90D), global::OfficeIMO.OfficeLength.Points(130D), global::OfficeIMO.OfficeLength.Points(20D));
            }).ToBytes());
        PdfDocument actual = PdfDocument.Load(PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } })
            .Canvas(canvas => canvas.Text("Revised", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(90D), global::OfficeIMO.OfficeLength.Points(130D), global::OfficeIMO.OfficeLength.Points(20D))).ToBytes());

        PdfReviewChangeKind[] kinds = Assert.Single(expected.Proof.CompareReview(actual).Pages).Changes
            .Select(static change => change.Kind).ToArray();

        Assert.Equal(new[] { PdfReviewChangeKind.TextRemoved, PdfReviewChangeKind.TextChanged }, kinds);
    }

    [Fact]
    public void EnforcesVisualPairAndOutputBudgetsAcrossTheReview() {
        PdfDocument expected = Pages("First", "Second");
        PdfDocument actual = Pages("Changed first", "Changed second");
        var pairLimit = new PdfReviewComparisonOptions();
        pairLimit.Visual.MaxPages = 1;
        Assert.Throws<OfficeLimitExceededException>(() => expected.Proof.CompareReview(actual, pairLimit));

        var outputLimit = new PdfReviewComparisonOptions();
        outputLimit.Visual.MaxTotalOutputBytes = 1;
        Assert.Throws<OfficeLimitExceededException>(() => expected.Proof.CompareReview(actual, outputLimit));
    }

    [Fact]
    public void RejectsDifferentAlignmentAndVisualRasterPolicies() {
        PdfDocument document = Page("Same", 20D);
        var options = new PdfReviewComparisonOptions();
        options.Visual.Scale = 2D;

        Assert.Throws<ArgumentException>(() => document.Proof.CompareReview(document, options));
    }

    [Fact]
    public void ClassifiesChangedImagePayloadAndKeepsScannedPagesUncertain() {
        byte[] blue = PdfPngTestImages.CreateRgbPng(20, 60, 180);
        byte[] red = PdfPngTestImages.CreateRgbPng(180, 30, 20);
        PdfDocument expected = ImagePage(blue, scan: false);
        PdfDocument actual = ImagePage(red, scan: false);

        PdfReviewComparisonReport image = expected.Proof.CompareReview(actual);
        Assert.Contains(Assert.Single(image.Pages).Changes,
            static change => change.Kind == PdfReviewChangeKind.ImageChangedCandidate);

        PdfReviewComparisonReport scanned = ImagePage(blue, scan: true).Proof.CompareReview(ImagePage(red, scan: true));
        Assert.Equal(PdfReviewChangeKind.ScannedPageUncertain, Assert.Single(Assert.Single(scanned.Pages).Changes).Kind);

        PdfReviewComparisonReport stampedScan = ScanWithStamp(blue).Proof.CompareReview(ScanWithStamp(red));
        Assert.Contains(Assert.Single(stampedScan.Pages).Changes,
            static change => change.Kind == PdfReviewChangeKind.ScannedPageUncertain);
    }

    [Fact]
    public void QuarterTurnImageCoveringPageRemainsAScannedPage() {
        const string rotatedScan = "q 0 180 -240 0 240 0 cm /Im0 Do Q\n";
        PdfDocument expected = PdfDocument.Load(ImageWithPaintStatePdf("ABC", rotatedScan));
        PdfDocument actual = PdfDocument.Load(ImageWithPaintStatePdf("DEF", rotatedScan));

        PdfReviewPageComparison page = Assert.Single(expected.Proof.CompareReview(actual).Pages);

        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.ScannedPageUncertain);
        Assert.DoesNotContain(page.Changes, static change => change.Kind == PdfReviewChangeKind.ImageChangedCandidate);
    }

    [Fact]
    public void SparsePageSizedImageMaskIsNotClassifiedAsAScan() {
        const string image = "q 240 0 0 180 0 0 cm /Im0 Do Q\n";
        PdfDocument expected = PdfDocument.Load(ImageWithPaintStatePdf("A", image, width: 8, imageMask: true));
        PdfDocument actual = PdfDocument.Load(ImageWithPaintStatePdf("B", image, width: 8, imageMask: true));

        PdfReviewPageComparison page = Assert.Single(expected.Proof.CompareReview(actual).Pages);

        Assert.DoesNotContain(page.Changes, static change => change.Kind == PdfReviewChangeKind.ScannedPageUncertain);
        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.ImageChangedCandidate);
    }

    [Theory]
    [InlineData(23D, 20D, 20D, 20D)]
    [InlineData(20D, 20D, 24D, 20D)]
    public void ReportsImagePlacementChangeEvenWhenWhitePixelsStayIdentical(
        double actualX, double actualY, double actualWidth, double actualHeight) {
        byte[] white = PdfPngTestImages.CreateRgbPng(255, 255, 255);
        PdfDocument expected = PdfDocument.Load(PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } })
            .Canvas(canvas => canvas.Image(white, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D))).ToBytes());
        PdfDocument actual = PdfDocument.Load(PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } })
            .Canvas(canvas => canvas.Image(white, global::OfficeIMO.OfficeLength.Points(actualX), global::OfficeIMO.OfficeLength.Points(actualY), global::OfficeIMO.OfficeLength.Points(actualWidth), global::OfficeIMO.OfficeLength.Points(actualHeight))).ToBytes());

        PdfReviewComparisonReport report = expected.Proof.CompareReview(actual);

        Assert.False(report.IsMatch);
        Assert.Contains(Assert.Single(report.Pages).Changes, static change => change.Kind == PdfReviewChangeKind.ImageMoved);
    }

    [Fact]
    public void ReportsRotatedSquareImageWithUnchangedBoundsAndPixels() {
        PdfDocument expected = PdfDocument.Load(ImageWithPaintStatePdf("ABC", "q 20 0 0 20 20 20 cm /Im0 Do Q\n"));
        PdfDocument actual = PdfDocument.Load(ImageWithPaintStatePdf("ABC", "q 0 20 -20 0 40 20 cm /Im0 Do Q\n"));

        PdfReviewComparisonReport report = expected.Proof.CompareReview(actual);

        Assert.False(report.IsMatch);
        Assert.Contains(Assert.Single(report.Pages).Changes, static change => change.Kind == PdfReviewChangeKind.ImageMoved);
    }

    [Fact]
    public void EquivalentImagePlacementAcrossCropOriginsStillMatches() {
        PdfDocument expected = PdfDocument.Load(ImageWithPaintStatePdf("ABC",
            "q 20 0 0 20 20 20 cm /Im0 Do Q\n",
            pageBox: "/MediaBox [0 0 240 180] /CropBox [0 0 240 180]"));
        PdfDocument actual = PdfDocument.Load(ImageWithPaintStatePdf("ABC",
            "q 20 0 0 20 120 220 cm /Im0 Do Q\n",
            pageBox: "/MediaBox [0 0 340 380] /CropBox [100 200 340 380]"));

        Assert.True(expected.Proof.CompareReview(actual).IsMatch);
    }

    [Fact]
    public void ReportsInvisibleTextExtentChangeWithUnchangedCenter() {
        byte[] beforeBytes = InvisibleTextPdf("Searchable", fontSize: 12D);
        byte[] provisionalBytes = InvisibleTextPdf("Searchable", fontSize: 18D);
        PdfLogicalVisualBounds before = Assert.IsType<PdfLogicalVisualBounds>(
            Assert.Single(PdfDocument.Load(beforeBytes).Reader.TextBlocks()).VisualBounds);
        PdfLogicalVisualBounds provisional = Assert.IsType<PdfLogicalVisualBounds>(
            Assert.Single(PdfDocument.Load(provisionalBytes).Reader.TextBlocks()).VisualBounds);
        double shiftX = (before.Left + before.Right - provisional.Left - provisional.Right) / 2D;
        double shiftY = (provisional.Top + provisional.Bottom - before.Top - before.Bottom) / 2D;
        PdfDocument actual = PdfDocument.Load(InvisibleTextPdf("Searchable", x: 20D + shiftX,
            y: 90D + shiftY, fontSize: 18D));

        PdfReviewComparisonReport report = PdfDocument.Load(beforeBytes).Proof.CompareReview(actual);

        Assert.False(report.IsMatch);
        Assert.Contains(Assert.Single(report.Pages).Changes, static change => change.Kind == PdfReviewChangeKind.TextMoved);
    }

    [Fact]
    public void ReportsMovedMiddleSpanInsideUnchangedInvisibleTextBounds() {
        byte[] expectedBytes = InvisibleThreeSpanPdf(30D);
        byte[] actualBytes = InvisibleThreeSpanPdf(36D);
        PdfLogicalTextBlock before = Assert.Single(PdfDocument.Load(expectedBytes).Reader.TextBlocks());
        PdfLogicalTextBlock after = Assert.Single(PdfDocument.Load(actualBytes).Reader.TextBlocks());
        Assert.Equal(before.Text, after.Text);
        Assert.NotNull(before.VisualBounds);
        Assert.NotNull(after.VisualBounds);
        Assert.Equal(before.VisualBounds!.Left, after.VisualBounds!.Left);
        Assert.Equal(before.VisualBounds.Top, after.VisualBounds.Top);
        Assert.Equal(before.VisualBounds.Right, after.VisualBounds.Right);
        Assert.Equal(before.VisualBounds.Bottom, after.VisualBounds.Bottom);
        Assert.Equal(3, before.Spans.Count);

        PdfReviewComparisonReport report = PdfDocument.Load(expectedBytes).Proof.CompareReview(
            PdfDocument.Load(actualBytes));

        Assert.False(report.IsMatch);
        Assert.Contains(Assert.Single(report.Pages).Changes, static change => change.Kind == PdfReviewChangeKind.TextMoved);
    }

    [Fact]
    public void EquivalentInvisibleTextSpanSegmentationStillMatches() {
        PdfDocument combined = PdfDocument.Load(InvisibleTextOperationsPdf(
            "BT /F1 12 Tf 3 Tr 10 90 Td (AB) Tj ET"));
        PdfDocument split = PdfDocument.Load(InvisibleTextOperationsPdf(
            "BT /F1 12 Tf 3 Tr 10 90 Td (A) Tj (B) Tj ET"));

        Assert.Equal(Assert.Single(combined.Reader.TextBlocks()).Text, Assert.Single(split.Reader.TextBlocks()).Text);
        Assert.True(combined.Proof.CompareReview(split).IsMatch);
    }

    [Fact]
    public void RemovingTheFirstOfTwoIdenticalTextBlocksDoesNotMoveTheSecond() {
        PdfDocument expected = PdfDocument.Load(PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } })
            .Canvas(canvas => {
                canvas.Text("Duplicate", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D));
                canvas.Text("Duplicate", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D));
            }).ToBytes());
        PdfDocument actual = PageAt("Duplicate", 100D);

        PdfReviewChange change = Assert.Single(Assert.Single(expected.Proof.CompareReview(actual).Pages).Changes);
        Assert.Equal(PdfReviewChangeKind.TextRemoved, change.Kind);
    }

    [Fact]
    public void RemovingTheFirstOfTwoIdenticalImagesDoesNotMoveTheSecond() {
        byte[] image = PdfPngTestImages.CreateRgbPng(20, 60, 180);
        PdfDocument expected = PdfDocument.Load(PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } })
            .Canvas(canvas => {
                canvas.Image(image, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(40D), global::OfficeIMO.OfficeLength.Points(40D));
                canvas.Image(image, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(40D), global::OfficeIMO.OfficeLength.Points(40D));
            }).ToBytes());
        PdfDocument actual = PdfDocument.Load(PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } })
            .Canvas(canvas => canvas.Image(image, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(40D), global::OfficeIMO.OfficeLength.Points(40D))).ToBytes());

        PdfReviewChange change = Assert.Single(Assert.Single(expected.Proof.CompareReview(actual).Pages).Changes);
        Assert.Equal(PdfReviewChangeKind.ImageRemoved, change.Kind);
    }

    [Fact]
    public void ScanClassificationStillEnforcesImagePlacementBudget() {
        byte[] blue = PdfPngTestImages.CreateRgbPng(20, 60, 180);
        PdfDocument expected = ImagePage(blue, scan: true);
        PdfDocument actual = PdfDocument.Load(PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } })
            .Canvas(canvas => {
                canvas.Image(blue, global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D));
                canvas.Image(blue, global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D));
            }).ToBytes());

        Assert.Throws<OfficeLimitExceededException>(() => expected.Proof.CompareReview(actual,
            new PdfReviewComparisonOptions { MaxImagePlacementsPerPage = 1 }));
    }

    [Fact]
    public void AdjacentImageTilesAreClassifiedAsAScan() {
        byte[] blue = PdfPngTestImages.CreateRgbPng(20, 60, 180);
        byte[] red = PdfPngTestImages.CreateRgbPng(180, 30, 20);
        PdfDocument expected = TiledScan(blue);
        PdfDocument actual = TiledScan(red);

        PdfReviewChange change = Assert.Single(Assert.Single(expected.Proof.CompareReview(actual).Pages).Changes);
        Assert.Equal(PdfReviewChangeKind.ScannedPageUncertain, change.Kind);
    }

    private static PdfDocument TiledScan(byte[] image) => PdfDocument.Load(PdfDocument.Create(
        new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } })
        .Canvas(canvas => {
            canvas.Image(image, global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(180D));
            canvas.Image(image, global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(180D));
        }).ToBytes());

    [Fact]
    public void MostlyOffPageImageIsComparedAsAnImageRatherThanAScan() {
        PdfDocument expected = PdfDocument.Load(OffPageImagePdf("ABC"));
        PdfDocument actual = PdfDocument.Load(OffPageImagePdf("DEF"));

        Assert.Contains(Assert.Single(expected.Proof.CompareReview(actual).Pages).Changes,
            static change => change.Kind == PdfReviewChangeKind.ImageChangedCandidate);
    }

    [Fact]
    public void ZeroOpacityImagePayloadDoesNotCreateSemanticChangeOrScan() {
        PdfDocument expected = PdfDocument.Load(ImageWithPaintStatePdf("ABC",
            "q /GS0 gs 240 0 0 180 0 0 cm /Im0 Do Q\n", withZeroOpacity: true));
        PdfDocument actual = PdfDocument.Load(ImageWithPaintStatePdf("DEF",
            "q /GS0 gs 240 0 0 180 0 0 cm /Im0 Do Q\n", withZeroOpacity: true));

        PdfReviewComparisonReport report = expected.Proof.CompareReview(actual);

        Assert.True(report.IsMatch);
        Assert.Empty(report.Pages);
    }

    [Fact]
    public void SoftMaskedImagePayloadDoesNotCreateAVisibleImageChange() {
        const string content = "q /GS0 gs 60 0 0 40 10 10 cm /Im0 Do Q\n";
        PdfDocument expected = PdfDocument.Load(ImageWithPaintStatePdf("ABC", content, withSoftMask: true));
        PdfDocument actual = PdfDocument.Load(ImageWithPaintStatePdf("DEF", content, withSoftMask: true));

        PdfReviewComparisonReport report = expected.Proof.CompareReview(actual);

        Assert.DoesNotContain(report.Pages.SelectMany(static page => page.Changes),
            static change => change.Kind is PdfReviewChangeKind.ImageChangedCandidate or
                PdfReviewChangeKind.ImageAdded or PdfReviewChangeKind.ImageRemoved);
    }

    [Fact]
    public void IgnoredRegionCoversEffectiveClippedImageBounds() {
        const string content = "q 20 20 40 40 re W n 240 0 0 180 0 0 cm /Im0 Do Q\n";
        PdfDocument expected = PdfDocument.Load(ImageWithPaintStatePdf("ABC", content));
        PdfDocument actual = PdfDocument.Load(ImageWithPaintStatePdf("DEF", content));
        var options = new PdfReviewComparisonOptions();
        options.Visual.IgnoredRegions.Add(new PdfPixelRegion(20, 120, 40, 40));

        PdfReviewComparisonReport report = expected.Proof.CompareReview(actual, options);

        Assert.True(report.IsMatch);
        Assert.Empty(report.Pages);
    }

    [Fact]
    public void PartiallyMaskedScanWithChangedImagePayloadRemainsUncertain() {
        const string content = "q 240 0 0 180 0 0 cm /Im0 Do Q\n";
        PdfDocument expected = PdfDocument.Load(ImageWithPaintStatePdf("ABCDEF", content, width: 2));
        PdfDocument actual = PdfDocument.Load(ImageWithPaintStatePdf("XYZDEF", content, width: 2));
        var options = new PdfReviewComparisonOptions();
        options.Visual.IgnoredRegions.Add(new PdfPixelRegion(0, 0, 130, 180));

        PdfReviewComparisonReport report = expected.Proof.CompareReview(actual, options);

        Assert.False(report.IsMatch);
        Assert.Contains(Assert.Single(report.Pages).Changes,
            static change => change.Kind == PdfReviewChangeKind.ScannedPageUncertain);
    }

    [Fact]
    public void PartiallyMaskedScanResizeAroundSameCenterRemainsUncertain() {
        byte[] image = PdfPngTestImages.CreateRgbPng(20, 60, 180);
        PdfDocument expected = PdfDocument.Load(PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } })
            .Canvas(canvas => canvas.Image(image, global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D))).ToBytes());
        PdfDocument actual = PdfDocument.Load(PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } })
            .Canvas(canvas => canvas.Image(image, global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(220D), global::OfficeIMO.OfficeLength.Points(160D))).ToBytes());
        var options = new PdfReviewComparisonOptions();
        options.Visual.IgnoredRegions.Add(new PdfPixelRegion(0, 0, 12, 180));
        options.Visual.IgnoredRegions.Add(new PdfPixelRegion(228, 0, 12, 180));
        options.Visual.IgnoredRegions.Add(new PdfPixelRegion(0, 0, 240, 12));
        options.Visual.IgnoredRegions.Add(new PdfPixelRegion(0, 168, 240, 12));

        PdfReviewPageComparison page = Assert.Single(expected.Proof.CompareReview(actual, options).Pages);

        Assert.Contains(page.Changes, static change => change.Kind == PdfReviewChangeKind.ScannedPageUncertain);
    }

    private static byte[] ImageWithPaintStatePdf(string pixels, string content, bool withZeroOpacity = false,
        int width = 1, bool withSoftMask = false, string pageBox = "/MediaBox [0 0 240 180]", bool imageMask = false) =>
        System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R " + pageBox + " /Resources << /XObject << /Im0 5 0 R >>" +
                (withZeroOpacity || withSoftMask ? " /ExtGState << /GS0 6 0 R >>" : string.Empty) + " >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + System.Text.Encoding.ASCII.GetByteCount(content) + " >>", "stream", content.TrimEnd('\n'), "endstream", "endobj",
            "5 0 obj", $"<< /Type /XObject /Subtype /Image /Width {width} /Height 1 " +
                (imageMask ? "/ImageMask true /BitsPerComponent 1 " : "/ColorSpace /DeviceRGB /BitsPerComponent 8 ") +
                $"/Length {pixels.Length} >>", "stream", pixels, "endstream", "endobj",
            withZeroOpacity ? "6 0 obj\n<< /Type /ExtGState /ca 0 >>\nendobj" : string.Empty,
            withSoftMask ? "6 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 7 0 R >> >>\nendobj" : string.Empty,
            withSoftMask ? "7 0 obj\n<< /Type /XObject /Subtype /Form /BBox [0 0 1 1] /Group << /S /Transparency >> /Length 0 >>\nstream\n\nendstream\nendobj" : string.Empty,
            "trailer", withSoftMask ? "<< /Root 1 0 R /Size 8 >>" : withZeroOpacity ? "<< /Root 1 0 R /Size 7 >>" : "<< /Root 1 0 R /Size 6 >>", "%%EOF", string.Empty
        }));

    private static PdfDocument PageAt(string text, double y) => PdfDocument.Load(PdfDocument.Create(
        new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } })
        .Canvas(canvas => canvas.Text(text, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(y), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D))).ToBytes());

    private static byte[] OffPageImagePdf(string pixels) {
        const string content = "q 240 0 0 180 230 0 cm /Im0 Do Q\n";
        return System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
        "%PDF-1.7",
        "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
        "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
        "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /XObject << /Im0 5 0 R >> >> /Contents 4 0 R >>", "endobj",
        "4 0 obj", "<< /Length " + System.Text.Encoding.ASCII.GetByteCount(content) + " >>", "stream", content.TrimEnd('\n'), "endstream", "endobj",
        "5 0 obj", "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Length 3 >>", "stream", pixels, "endstream", "endobj",
        "trailer", "<< /Root 1 0 R /Size 6 >>", "%%EOF", string.Empty
        }));
    }

    private static PdfDocument Page(string text, double x) => PdfDocument.Load(PdfDocument.Create(
        new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } })
        .Canvas(canvas => canvas.Text(text, global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(130D), global::OfficeIMO.OfficeLength.Points(25D))).ToBytes());

    private static PdfDocument ImagePage(byte[] png, bool scan) => PdfDocument.Load(PdfDocument.Create(
        new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } })
        .Canvas(canvas => {
            if (!scan) canvas.Text("Proof", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(20D));
            canvas.Image(png, global::OfficeIMO.OfficeLength.Points(scan ? 0D : 20D), global::OfficeIMO.OfficeLength.Points(scan ? 0D : 50D),
                global::OfficeIMO.OfficeLength.Points(scan ? 240D : 40D), global::OfficeIMO.OfficeLength.Points(scan ? 180D : 40D));
        }).ToBytes());

    private static PdfDocument ScanWithStamp(byte[] png) => PdfDocument.Load(PdfDocument.Create(
        new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } })
        .Canvas(canvas => {
            canvas.Image(png, global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D));
            canvas.Text("Reviewed", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D));
        }).ToBytes());

    private static PdfDocument PagesWithHeaders(params (string Header, string Body)[] pages) {
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } });
        for (int index = 0; index < pages.Length; index++) {
            if (index > 0) document.PageBreak();
            (string header, string body) = pages[index];
            document.Canvas(canvas => {
                canvas.Text(header, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(160D), global::OfficeIMO.OfficeLength.Points(20D));
                canvas.Text(body, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(90D), global::OfficeIMO.OfficeLength.Points(160D), global::OfficeIMO.OfficeLength.Points(25D));
            });
        }
        return PdfDocument.Load(document.ToBytes());
    }

    private static PdfDocument Pages(params string[] texts) {
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(180D)) } });
        for (int index = 0; index < texts.Length; index++) {
            if (index > 0) document.PageBreak();
            string text = texts[index];
            document.Canvas(canvas => canvas.Text(text, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(160D), global::OfficeIMO.OfficeLength.Points(25D)));
        }
        return PdfDocument.Load(document.ToBytes());
    }

    private static byte[] InvisibleTextPdf(string text, bool rotated = false, double y = 90D,
        string? actualTextHex = null, string? vectorPaint = null, bool clippedText = false,
        double x = 20D, bool visibleText = false, double fontSize = 12D) {
        string position = rotated ? "0 1 -1 0 100 20 Tm " :
            x.ToString(System.Globalization.CultureInfo.InvariantCulture) + " " +
            y.ToString(System.Globalization.CultureInfo.InvariantCulture) + " Td ";
        string prefix = actualTextHex is null ? string.Empty : "/Span << /ActualText <" + actualTextHex + "> >> BDC ";
        string suffix = actualTextHex is null ? string.Empty : " EMC";
        string clipPrefix = clippedText ? "q 0 0 5 5 re W n " : string.Empty;
        string clipSuffix = clippedText ? " Q" : string.Empty;
        byte[] content = System.Text.Encoding.ASCII.GetBytes(prefix + clipPrefix + "BT /F1 " +
            fontSize.ToString(System.Globalization.CultureInfo.InvariantCulture) + " Tf " +
            (clippedText || visibleText ? "0" : "3") + " Tr " + position + "(" + text + ") Tj ET" + clipSuffix + suffix +
            "\n" + vectorPaint + "\n");
        using var stream = new System.IO.MemoryStream();
        void Write(string value) {
            byte[] bytes = System.Text.Encoding.ASCII.GetBytes(value);
            stream.Write(bytes, 0, bytes.Length);
        }
        Write("%PDF-1.7\n");
        Write("1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        Write("2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n");
        Write("3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>\nendobj\n");
        Write("4 0 obj\n<< /Length " + content.Length + " >>\nstream\n");
        stream.Write(content, 0, content.Length);
        Write("endstream\nendobj\n");
        Write("5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n");
        Write("trailer\n<< /Root 1 0 R /Size 6 >>\n%%EOF\n");
        return stream.ToArray();
    }

    private static byte[] InvisibleThreeSpanPdf(double middleX) {
        string content = "BT /F1 12 Tf 3 Tr 1 0 0 1 10 90 Tm (A) Tj 1 0 0 1 " +
            middleX.ToString(System.Globalization.CultureInfo.InvariantCulture) +
            " 90 Tm (B) Tj 1 0 0 1 50 90 Tm (C) Tj ET";
        return InvisibleTextOperationsPdf(content);
    }

    private static byte[] InvisibleTextOperationsPdf(string content) {
        return System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.7", "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length + " >>", "stream", content, "endstream", "endobj",
            "5 0 obj", "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>", "endobj",
            "trailer", "<< /Root 1 0 R /Size 6 >>", "%%EOF", ""
        }));
    }
}
