using OfficeIMO.Pdf;
using OfficeIMO.Tests;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfTextEditorTests {
    [Theory]
    [InlineData(0)]
    [InlineData(90)]
    [InlineData(180)]
    [InlineData(270)]
    public void SearchVisualBoundsAccountForCropRotationAndUserUnit(int rotation) {
        const string content = "BT /F1 12 Tf 50 700 Td (Needle needle) Tj ET\n";
        var baseline = PdfDocument.Load(BuildRawTextPdf(content)).TextEditor.Find("needle");
        var document = PdfDocument.Load(BuildRawTextPdf(content,
            pageEntries: $"/CropBox [20 30 580 780] /Rotate {rotation} /UserUnit 2"));
        var matches = document.TextEditor.Find("needle");
        PdfLogicalPage page = Assert.Single(document.Read().Pages);
        Assert.Equal(2, matches.Count);
        for (int i = 0; i < matches.Count; i++) {
            var original = baseline[i]; var match = matches[i];
            double x = original.X - 20, y = original.Y - 30, w = original.Width, h = original.Height;
            var expected = rotation switch {
                90 => (Left: y, Top: x, Width: h, Height: w),
                180 => (Left: 560 - x - w, Top: y, Width: w, Height: h),
                270 => (Left: 750 - y - h, Top: 560 - x - w, Width: h, Height: w),
                _ => (Left: x, Top: 750 - y - h, Width: w, Height: h)
            };
            Assert.Equal(expected.Left * 2, match.VisualBounds.Left, 5);
            Assert.Equal(expected.Top * 2, match.VisualBounds.Top, 5);
            Assert.Equal(expected.Width * 2, match.VisualBounds.Width, 5);
            Assert.Equal(expected.Height * 2, match.VisualBounds.Height, 5);
            PdfSelectionQuad mapped = page.MapUserSpaceRectangleToVisual(original.X, original.Y,
                original.X + original.Width, original.Y + original.Height);
            Assert.Equal(expected.Left * 2, mapped.Left, 5);
            Assert.Equal(expected.Top * 2, mapped.Top, 5);
            Assert.Equal(expected.Width * 2, mapped.Width, 5);
            Assert.Equal(expected.Height * 2, mapped.Height, 5);
            Assert.Equal(x, match.X, 5); Assert.Equal(y, match.Y, 5);
        }
    }

    [Fact]
    public void InspectAndFindExposeBoundedTextGeometryAndStyle() {
        byte[] pdf = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Alpha beta alphabet"))
            .ToBytes();
        IReadOnlyList<PdfTextSpan> spans = PdfReadDocument.Open(pdf).Pages[0].GetTextSpans();
        PdfPageRegion region = RegionAround(spans);

        PdfRegionText inspected = PdfDocument.Load(pdf).TextEditor.Inspect(region);
        IReadOnlyList<PdfTextMatch> contains = PdfDocument.Load(pdf).TextEditor.Find("alpha");
        IReadOnlyList<PdfTextMatch> words = PdfDocument.Load(pdf).TextEditor.Find("alpha", new PdfTextSearchOptions { WholeWords = true });

        Assert.Contains("Alpha beta alphabet", inspected.Text, StringComparison.Ordinal);
        Assert.NotEmpty(inspected.Spans);
        Assert.True(inspected.FontSize > 0D);
        Assert.Equal(2, contains.Count);
        PdfTextMatch wholeWord = Assert.Single(words);
        Assert.Equal("Alpha", wholeWord.Text, ignoreCase: true);
        Assert.True(wholeWord.Width > 0D);
        Assert.True(wholeWord.Height > 0D);
    }

    [Fact]
    public void InspectTreatsGenericSansSerifFontsAsHelvetica() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 50 700 Td (sans source) Tj ET\n",
            firstBaseFont: "GenericSansSerif");

        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find(
            "sans source",
            new PdfTextSearchOptions { MatchCase = true }));

        Assert.Equal(PdfStandardFont.Helvetica, match.SuggestedFont);
    }

    [Fact]
    public void FindAndReplaceAllBoundMaterializedMatches() {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf 50 700 Td (aaaa) Tj ET\n");
        var options = new PdfLoadOptions { Limits = new PdfReadLimits { MaxTextSearchMatches = 2 } };

        OfficeLimitExceededException findException = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfDocument.Load(source).TextEditor.Find("a", new PdfTextSearchOptions { MatchCase = true }, options));
        OfficeLimitExceededException replaceException = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfDocument.Load(source).TextEditor.ReplaceAll("a", "b", new PdfTextSearchOptions { MatchCase = true }, readOptions: options));

        Assert.Equal(nameof(PdfReadLimitKind.TextSearchMatches), findException.LimitName);
        Assert.Equal(nameof(PdfReadLimitKind.TextSearchMatches), replaceException.LimitName);
        Assert.Equal(2, findException.Limit);
    }

    [Theory]
    [InlineData("/Perceptual ri", "")]
    [InlineData("/IntentGs gs", "/ExtGState << /IntentGs << /RI /Perceptual >> >>")]
    public void PortableTextRestampsPreserveSupportedAuthoredRenderingIntent(
        string renderingIntentOperation,
        string additionalResources) {
        byte[] source = BuildRawTextPdf(
            "q " + renderingIntentOperation + " BT /F1 12 Tf 50 700 Td (managed color) Tj ET Q\n",
            additionalResources);
        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find("managed color", new PdfTextSearchOptions { MatchCase = true }));
        var region = new PdfPageRegion(1, match.X, match.Y, match.Width, match.Height);

        PdfTextEditResult moved = PdfDocument.Load(source).TextEditor.Move(region, 10D, 0D);
        PdfTextEditResult replaced = PdfDocument.Load(source).TextEditor.Replace(region, "replacement");

        Assert.Contains("managed color", moved.Document.Reader.Text(), StringComparison.Ordinal);
        Assert.Contains("replacement", replaced.Document.Reader.Text(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("42 ri")]
    [InlineData("/Perceptual /RelativeColorimetric ri")]
    public void PortableTextRestampsRejectMalformedRenderingIntentOperands(string renderingIntentOperation) {
        byte[] source = BuildRawTextPdf(
            renderingIntentOperation + " BT /F1 12 Tf 50 700 Td (unsafe intent) Tj ET\n");
        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find(
            "unsafe intent",
            new PdfTextSearchOptions { MatchCase = true }));
        var region = new PdfPageRegion(1, match.X, match.Y, match.Width, match.Height);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Move(region, 10D, 0D));
    }

    [Fact]
    public void ReplaceRemovesOnlyTextAndPreservesIntersectingAnnotation() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Keep line above"))
            .Paragraph(paragraph => paragraph.AddText("Replace this sentence"))
            .Paragraph(paragraph => paragraph.AddText("Keep line below"))
            .ToBytes();
        PdfTextMatch sourceMatch = Assert.Single(PdfDocument.Load(source).TextEditor.Find("Replace this sentence", new PdfTextSearchOptions { MatchCase = true }));
        PdfPageRegion region = new PdfPageRegion(1, sourceMatch.X, sourceMatch.Y, sourceMatch.Width, sourceMatch.Height);
        PdfAnnotationEditResult annotated = PdfDocument.Load(source).Annotations.Add(new PdfAnnotationCreateOptions {
            PageNumber = 1,
            Subtype = "Highlight",
            Rectangle = new[] { region.X, region.Y, region.Right, region.Top },
            QuadPoints = new[] { region.X, region.Top, region.Right, region.Top, region.X, region.Y, region.Right, region.Y }
        });

        PdfTextEditResult result = PdfDocument.Load(annotated.Bytes).TextEditor.Replace(region, "Replacement text");
        string text = result.Document.Reader.Text();

        Assert.True(result.AffectedCount > 0);
        Assert.DoesNotContain("Replace this sentence", text, StringComparison.Ordinal);
        Assert.Contains("Replacement text", text, StringComparison.Ordinal);
        Assert.Contains("Keep line above", text, StringComparison.Ordinal);
        Assert.Contains("Keep line below", text, StringComparison.Ordinal);
        Assert.Single(result.Document.Reader.AnnotationsBySubtype("Highlight"));
    }

    [Fact]
    public void RegionReplacementCanRejectOrShrinkHorizontalOverflowBeforeMutation() {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf 50 700 Td (short) Tj ET\n");
        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find("short", new PdfTextSearchOptions { MatchCase = true }));
        var region = new PdfPageRegion(1, match.X, match.Y, match.Width, match.Height);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(
            region,
            "a substantially wider replacement",
            new PdfTextEditOptions { RegionWidthPolicy = PdfTextRegionWidthPolicy.RejectOverflow }));

        PdfTextEditResult fitted = PdfDocument.Load(source).TextEditor.Replace(
            region,
            "wider",
            new PdfTextEditOptions { RegionWidthPolicy = PdfTextRegionWidthPolicy.ShrinkToFit, MinFontSize = 3D });
        PdfTextMatch replacement = Assert.Single(fitted.Document.TextEditor.Find("wider", new PdfTextSearchOptions { MatchCase = true }));

        Assert.True(replacement.FontSize < match.FontSize);
        Assert.True(replacement.Width <= region.Width + 0.1D);
        Assert.Contains(fitted.Warnings, warning => warning.Contains("reduced", StringComparison.Ordinal));
    }

    [Fact]
    public void RegionShrinkRejectsUnreadableFitBelowConfiguredMinimum() {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf 50 700 Td (short) Tj ET\n");
        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find("short", new PdfTextSearchOptions { MatchCase = true }));
        var region = new PdfPageRegion(1, match.X, match.Y, match.Width, match.Height);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(
            region,
            "a substantially wider replacement",
            new PdfTextEditOptions { RegionWidthPolicy = PdfTextRegionWidthPolicy.ShrinkToFit, MinFontSize = 8D }));
    }

    [Fact]
    public void MoveAndAddProduceInspectableTextAtRequestedLocations() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Stationary line above"))
            .Paragraph(paragraph => paragraph.AddText("Move me"))
            .Paragraph(paragraph => paragraph.AddText("Stationary line below"))
            .ToBytes();
        PdfTextMatch originalMatch = Assert.Single(PdfDocument.Load(source).TextEditor.Find("Move me", new PdfTextSearchOptions { MatchCase = true }));
        PdfPageRegion sourceRegion = new PdfPageRegion(1, originalMatch.X, originalMatch.Y, originalMatch.Width, originalMatch.Height);

        PdfTextEditResult moved = PdfDocument.Load(source).TextEditor.Move(sourceRegion, 80D, -40D);
        IReadOnlyList<PdfTextMatch> movedMatches = moved.Document.TextEditor.Find("Move me", new PdfTextSearchOptions { MatchCase = true });
        PdfTextMatch movedMatch = Assert.Single(movedMatches);
        Assert.InRange(movedMatch.X, originalMatch.X + 79D, originalMatch.X + 81D);
        Assert.InRange(movedMatch.Y, sourceRegion.Y - 41D, sourceRegion.Top - 39D);
        Assert.Contains("Stationary line above", moved.Document.Reader.Text(), StringComparison.Ordinal);
        Assert.Contains("Stationary line below", moved.Document.Reader.Text(), StringComparison.Ordinal);

        var addRegion = new PdfPageRegion(1, 72D, 120D, 200D, 40D);
        PdfTextEditResult added = moved.Document.TextEditor.Add(addRegion, "Added caption", new PdfTextEditOptions {
            Font = PdfStandardFont.CourierBold,
            FontSize = 14D,
            Color = global::OfficeIMO.OfficeColor.FromRgb(10, 80, 160)
        });
        PdfTextMatch addedMatch = Assert.Single(added.Document.TextEditor.Find("Added caption", new PdfTextSearchOptions { MatchCase = true }));
        Assert.InRange(addedMatch.X, 71.9D, 72.1D);
        Assert.Equal(PdfStandardFont.CourierBold, addedMatch.SuggestedFont);
    }

    [Fact]
    public void ReplaceAllPreservesUnmatchedTextInTheSameSourceSpan() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Keep heading"))
            .Paragraph(paragraph => paragraph.AddText("cat cat dog"))
            .Paragraph(paragraph => paragraph.AddText("Keep footer"))
            .ToBytes();

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.ReplaceAll(
            "cat",
            "fox",
            new PdfTextSearchOptions { MatchCase = true, WholeWords = true });
        string text = result.Document.Reader.Text();

        Assert.Equal(2, result.AffectedCount);
        Assert.Contains("fox fox dog", text, StringComparison.Ordinal);
        Assert.DoesNotContain("cat", text, StringComparison.Ordinal);
        Assert.Contains("Keep heading", text, StringComparison.Ordinal);
        Assert.Contains("Keep footer", text, StringComparison.Ordinal);
    }

    [Fact]
    public void LocatedOccurrenceReplaceAndMovePreserveUnmatchedTextInTheSameSourceSpan() {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf 50 700 Td (Alpha target Omega) Tj ET\n");
        PdfDocument original = PdfDocument.Load(source);
        PdfTextMatch target = Assert.Single(original.TextEditor.Find("target", new PdfTextSearchOptions { MatchCase = true }));

        PdfTextEditResult replaced = original.TextEditor.Replace(target, "replacement");
        string replacedText = replaced.Document.Reader.Text();
        Assert.Contains("Alpha replacement Omega", replacedText, StringComparison.Ordinal);

        PdfDocument moveSource = PdfDocument.Load(source);
        PdfTextMatch alphaBefore = Assert.Single(moveSource.TextEditor.Find("Alpha", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextMatch targetBefore = Assert.Single(moveSource.TextEditor.Find("target", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextMatch omegaBefore = Assert.Single(moveSource.TextEditor.Find("Omega", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextEditResult moved = moveSource.TextEditor.Move(targetBefore, 12D, -4D);
        string movedText = moved.Document.Reader.Text();
        PdfTextMatch alphaAfter = Assert.Single(moved.Document.TextEditor.Find("Alpha", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextMatch targetAfter = Assert.Single(moved.Document.TextEditor.Find("target", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextMatch omegaAfter = Assert.Single(moved.Document.TextEditor.Find("Omega", new PdfTextSearchOptions { MatchCase = true }));

        Assert.Equal(alphaBefore.X, alphaAfter.X, 2);
        Assert.Equal(alphaBefore.Y, alphaAfter.Y, 2);
        Assert.Equal(targetBefore.X + 12D, targetAfter.X, 2);
        Assert.Equal(targetBefore.Y - 4D, targetAfter.Y, 2);
        Assert.Equal(omegaBefore.X, omegaAfter.X, 2);
        Assert.Equal(omegaBefore.Y, omegaAfter.Y, 2);
        Assert.Contains("Alpha Omega", movedText, StringComparison.Ordinal);
        string movedRaw = PdfEncoding.Latin1GetString(moved.Document.ToBytes());
        Assert.Contains("<416C70686120> Tj", movedRaw, StringComparison.Ordinal);
        Assert.Contains("<20> Tj", movedRaw, StringComparison.Ordinal);
    }

    [Fact]
    public void LocatedOccurrenceMoveLeavesIndependentSameBaselineSpanUntouched() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 50 700 Td (target) Tj ET\n" +
            "BT /F2 20 Tf 350 700 Td (neighbor) Tj ET\n");
        PdfDocument original = PdfDocument.Load(source);
        PdfTextMatch target = Assert.Single(original.TextEditor.Find("target", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextMatch neighborBefore = Assert.Single(original.TextEditor.Find("neighbor", new PdfTextSearchOptions { MatchCase = true }));

        PdfTextEditResult moved = original.TextEditor.Move(target, 12D, -4D);
        PdfTextMatch targetAfter = Assert.Single(moved.Document.TextEditor.Find("target", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextMatch neighborAfter = Assert.Single(moved.Document.TextEditor.Find("neighbor", new PdfTextSearchOptions { MatchCase = true }));

        Assert.Equal(target.X + 12D, targetAfter.X, 2);
        Assert.Equal(target.Y - 4D, targetAfter.Y, 2);
        Assert.Equal(neighborBefore.X, neighborAfter.X, 2);
        Assert.Equal(neighborBefore.Y, neighborAfter.Y, 2);
        Assert.Equal(PdfStandardFont.Courier, neighborAfter.SuggestedFont);
        Assert.Equal(20D, neighborAfter.FontSize, 2);
    }

    [Fact]
    public void ReplaceAllKeepsSameBaselineColumnsSeparateAndUsesMatchedSpanStyle() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 50 700 Td (left cat) Tj ET\n" +
            "BT /F2 20 Tf 350 700 Td (right cat) Tj ET\n");

        IReadOnlyList<PdfTextMatch> matches = PdfDocument.Load(source).TextEditor.Find("cat", new PdfTextSearchOptions { MatchCase = true });
        PdfTextMatch right = Assert.Single(matches, static match => match.X > 300D);
        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.ReplaceAll("left cat", "left fox", new PdfTextSearchOptions { MatchCase = true });
        string text = result.Document.Reader.Text();

        Assert.Equal(PdfStandardFont.Courier, right.SuggestedFont);
        Assert.Equal(20D, right.FontSize, 2);
        Assert.Contains("left fox", text, StringComparison.Ordinal);
        Assert.Contains("right cat", text, StringComparison.Ordinal);
    }

    [Fact]
    public void ReplaceAllDoesNotReflowIndependentColumns() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 50 700 Td (cat) Tj ET\n" +
            "BT /F1 12 Tf 350 700 Td (cat) Tj ET\n");
        PdfTextMatch originalRight = Assert.Single(
            PdfDocument.Load(source).TextEditor.Find("cat", new PdfTextSearchOptions { MatchCase = true }),
            static match => match.X > 300D);

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.ReplaceAll(
            "cat",
            "a much longer replacement",
            new PdfTextSearchOptions { MatchCase = true });
        IReadOnlyList<PdfTextMatch> replacements = result.Document.TextEditor.Find(
            "a much longer replacement",
            new PdfTextSearchOptions { MatchCase = true });

        Assert.Equal(2, result.AffectedCount);
        Assert.Equal(2, replacements.Count);
        PdfTextMatch rewrittenRight = Assert.Single(replacements, static match => match.X > 300D);
        Assert.InRange(rewrittenRight.X, originalRight.X - 0.1D, originalRight.X + 0.1D);
    }

    [Fact]
    public void ReplaceAllPreservesExactUnmatchedWhitespaceAndCarriesInputBudgetAcrossRewrites() {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf 50 700 Td (cat  cat dog) Tj ET\n");
        var readOptions = new PdfLoadOptions { Limits = new PdfReadLimits { MaxInputBytes = source.Length } };
        string decodedSource = Assert.Single(PdfReadDocument.Open(source).Pages[0].GetTextSpans()).Text;

        PdfTextEditResult result = PdfDocument.Load(source, readOptions).TextEditor.ReplaceAll(
            "cat",
            "longer-fox",
            new PdfTextSearchOptions { MatchCase = true, WholeWords = true });
        string rewritten = string.Concat(PdfReadDocument.Open(result.Document.ToBytes()).Pages[0]
            .GetTextSpans()
            .OrderBy(static span => span.X)
            .Select(static span => span.Text));

        Assert.Equal(decodedSource.Replace("cat", "longer-fox"), rewritten);
        Assert.Equal(2, result.AffectedCount);
    }

    [Fact]
    public void SearchExcludesInvisibleAndClippedTextAndMutationPreservesAdjacentHiddenText() {
        byte[] invisible = BuildRawTextPdf(
            "BT /F1 12 Tf 50 700 Td (visible) Tj 3 Tr ( hidden secret) Tj 0 Tr ET\n");
        byte[] clipped = BuildRawTextPdf(
            "q 0 0 10 10 re W n BT /F1 12 Tf 50 700 Td (clipped secret) Tj ET Q\n");

        Assert.Empty(PdfDocument.Load(invisible).TextEditor.Find("secret", new PdfTextSearchOptions { MatchCase = true }));
        Assert.Empty(PdfDocument.Load(clipped).TextEditor.Find("secret", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextMatch visible = Assert.Single(PdfDocument.Load(invisible).TextEditor.Find("visible", new PdfTextSearchOptions { MatchCase = true }));
        var visibleRegion = new PdfPageRegion(1, visible.X, visible.Y, visible.Width, visible.Height);

        PdfTextEditResult result = PdfDocument.Load(invisible).TextEditor.Replace(visibleRegion, "updated");

        Assert.Single(result.Document.TextEditor.Find("updated", new PdfTextSearchOptions { MatchCase = true }));
        Assert.Empty(result.Document.TextEditor.Find("secret", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextMatch hidden = Assert.Single(result.Document.TextEditor.Find(
            "secret",
            new PdfTextSearchOptions { MatchCase = true, IncludeTextRenderingMode3 = true }));
        Assert.True(hidden.IsTextRenderingMode3);
    }

    [Fact]
    public void SearchFindsTextInsideAClipThatContainsItButNotTextAClipCuts() {
        // Word and other producers set a page-sized clip before drawing; it hides nothing.
        byte[] pageClip = BuildRawTextPdf("q 0 0 600 800 re W n BT /F1 12 Tf 50 700 Td (page clip needle) Tj ET Q\n");
        byte[] cutClip = BuildRawTextPdf("q 0 0 600 800 re W n q 50 690 30 30 re W n BT /F1 12 Tf 50 700 Td (cut needle) Tj ET Q Q\n");

        PdfTextMatch match = Assert.Single(PdfDocument.Load(pageClip).TextEditor.Find("needle"));
        Assert.Equal(1, match.PageNumber);
        Assert.Empty(PdfDocument.Load(cutClip).TextEditor.Find("needle"));
        // Editing keeps refusing text under a clip, whose state it cannot recreate.
        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(pageClip).TextEditor.Replace(match, "pin"));

        // Text turned to read across a rotated page, as an OCR layer writes it, follows the same rule.
        byte[] turnedPageClip = BuildRawTextPdf("q 0 0 600 800 re W n BT /F1 12 Tf 0 1 -1 0 300 200 Tm (turned needle) Tj ET Q\n",
            pageEntries: "/Rotate 90");
        byte[] turnedCutClip = BuildRawTextPdf("q 0 0 600 800 re W n q 290 190 20 20 re W n BT /F1 12 Tf 0 1 -1 0 300 200 Tm (turned needle) Tj ET Q Q\n",
            pageEntries: "/Rotate 90");
        Assert.Single(PdfDocument.Load(turnedPageClip).TextEditor.Find("needle"));
        Assert.Empty(PdfDocument.Load(turnedCutClip).TextEditor.Find("needle"));
    }

    [Fact]
    public void RenderingMode3SearchAndReplacementRequireExplicitOptInsAndRemainInvisible() {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf 3 Tr 50 700 Td (searchable scan text) Tj ET\n");
        var searchOptions = new PdfTextSearchOptions { MatchCase = true, IncludeTextRenderingMode3 = true };

        Assert.Empty(PdfDocument.Load(source).TextEditor.Find("scan", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find("scan", searchOptions));
        Assert.True(match.IsTextRenderingMode3);
        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(match, "OCR"));
        var region = new PdfPageRegion(1, match.X, match.Y, match.Width, match.Height);

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.Replace(
            region,
            "OCR",
            new PdfTextEditOptions { AllowTextRenderingMode3 = true });

        Assert.Empty(result.Document.TextEditor.Find("OCR", new PdfTextSearchOptions { MatchCase = true }));
        Assert.Single(result.Document.TextEditor.Find("OCR", searchOptions));
        Assert.DoesNotContain("scan", result.Document.Reader.Text(), StringComparison.Ordinal);
        PdfTextSpan replacement = Assert.Single(
            PdfReadDocument.Open(result.Document.ToBytes()).Pages[0].GetTextSpans(),
            static span => span.Text.Contains("OCR", StringComparison.Ordinal));
        Assert.False(replacement.IsVisible);
        Assert.Equal(3, replacement.TextRenderingMode);
        Assert.Equal(PdfPageImageRenderer.RenderPageAsPng(source), PdfPageImageRenderer.RenderPageAsPng(result.Document.ToBytes()));
    }

    [Fact]
    public void RenderingMode3ReplaceAllRequiresBothOptInsAndPreservesInvisibleOutput() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 3 Tr 50 700 Td (OCR token) Tj 0 -20 Td (OCR token) Tj ET\n");
        var searchOptions = new PdfTextSearchOptions { MatchCase = true, IncludeTextRenderingMode3 = true };

        Assert.Throws<NotSupportedException>(() =>
            PdfDocument.Load(source).TextEditor.ReplaceAll("token", "value", searchOptions));

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.ReplaceAll(
            "token",
            "value",
            searchOptions,
            new PdfTextEditOptions { AllowTextRenderingMode3 = true });

        Assert.Equal(2, result.AffectedCount);
        Assert.Empty(result.Document.TextEditor.Find("value", new PdfTextSearchOptions { MatchCase = true }));
        Assert.Equal(2, result.Document.TextEditor.Find("value", searchOptions).Count);
        Assert.All(
            PdfReadDocument.Open(result.Document.ToBytes()).Pages[0].GetTextSpans(),
            static span => Assert.Equal(3, span.TextRenderingMode));
        Assert.Equal(PdfPageImageRenderer.RenderPageAsPng(source), PdfPageImageRenderer.RenderPageAsPng(result.Document.ToBytes()));
    }

    [Fact]
    public void ReplaceAllHandlesIndependentVisibleAndRenderingMode3Occurrences() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 50 700 Td (token) Tj 3 Tr 0 -30 Td (token) Tj ET\n");
        var searchOptions = new PdfTextSearchOptions { MatchCase = true, IncludeTextRenderingMode3 = true };

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.ReplaceAll(
            "token",
            "value",
            searchOptions,
            new PdfTextEditOptions { AllowTextRenderingMode3 = true });

        PdfTextMatch[] replacements = result.Document.TextEditor.Find("value", searchOptions).ToArray();
        Assert.Equal(2, result.AffectedCount);
        Assert.Equal(2, replacements.Length);
        Assert.Single(replacements, static match => !match.IsTextRenderingMode3);
        Assert.Single(replacements, static match => match.IsTextRenderingMode3);
    }

    [Fact]
    public void ReplaceAllHandlesCoincidentVisibleAndRenderingMode3FlowsIndependently() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 50 700 Td (token) Tj ET\n" +
            "BT /F2 12 Tf 3 Tr 50 700 Td (token) Tj ET\n");
        var searchOptions = new PdfTextSearchOptions { MatchCase = true, IncludeTextRenderingMode3 = true };

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.ReplaceAll(
            "token",
            "value",
            searchOptions,
            new PdfTextEditOptions { AllowTextRenderingMode3 = true });

        PdfTextMatch[] replacements = result.Document.TextEditor.Find("value", searchOptions).ToArray();
        Assert.Equal(2, result.AffectedCount);
        Assert.Equal(2, replacements.Length);
        PdfTextMatch visible = Assert.Single(replacements, static match => !match.IsTextRenderingMode3);
        PdfTextMatch ocr = Assert.Single(replacements, static match => match.IsTextRenderingMode3);
        Assert.InRange(visible.X, 49.99D, 50.01D);
        Assert.InRange(ocr.X, 49.99D, 50.01D);
    }

    [Fact]
    public void SearchDoesNotCombineCoincidentVisibleAndRenderingMode3Flows() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 50 700 Td (alpha) Tj ET\n" +
            "BT /F1 12 Tf 3 Tr 50 700 Td (beta) Tj ET\n");
        var searchOptions = new PdfTextSearchOptions { MatchCase = true, IncludeTextRenderingMode3 = true };

        IReadOnlyList<PdfTextMatch> matches = PdfDocument.Load(source).TextEditor.Find("alphabeta", searchOptions);

        Assert.Empty(matches);
        Assert.Single(PdfDocument.Load(source).TextEditor.Find("alpha", searchOptions), static match => !match.IsTextRenderingMode3);
        Assert.Single(PdfDocument.Load(source).TextEditor.Find("beta", searchOptions), static match => match.IsTextRenderingMode3);
    }

    [Fact]
    public void RenderingMode3MovePreservesInvisibleRenderingState() {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf 3 Tr 50 700 Td (move OCR text) Tj ET\n");
        var searchOptions = new PdfTextSearchOptions { MatchCase = true, IncludeTextRenderingMode3 = true };
        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find("OCR", searchOptions));

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.Move(
            match,
            40D,
            -20D,
            new PdfTextEditOptions { AllowTextRenderingMode3 = true });

        PdfTextMatch moved = Assert.Single(result.Document.TextEditor.Find("OCR", searchOptions));
        Assert.InRange(moved.X, match.X + 39.9D, match.X + 40.1D);
        Assert.InRange(moved.Y, match.Y - 20.1D, match.Y - 19.9D);
        Assert.Equal(PdfPageImageRenderer.RenderPageAsPng(source), PdfPageImageRenderer.RenderPageAsPng(result.Document.ToBytes()));
    }

    [Theory]
    [InlineData("7 Tr")]
    [InlineData("4 Tr")]
    public void RenderingMode3OptInDoesNotAuthorizeOtherNonPaintingOrClippingModes(string renderingMode) {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf " + renderingMode + " 50 700 Td (unsupported hidden text) Tj ET\n");
        var region = new PdfPageRegion(1, 40D, 680D, 180D, 45D);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(
            region,
            "replacement",
            new PdfTextEditOptions { AllowTextRenderingMode3 = true }));
    }

    [Fact]
    public void RenderingMode3ReplacementDoesNotReflowVisibleTrailingSpan() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 50 700 Td 3 Tr (OCR token) Tj 0 Tr ( visible tail) Tj ET\n");
        var searchOptions = new PdfTextSearchOptions { MatchCase = true, IncludeTextRenderingMode3 = true };
        PdfTextMatch beforeVisible = Assert.Single(PdfDocument.Load(source).TextEditor.Find("visible tail"));

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.ReplaceAll(
            "token",
            "replacement",
            searchOptions,
            new PdfTextEditOptions { AllowTextRenderingMode3 = true });

        Assert.Single(result.Document.TextEditor.Find("replacement", searchOptions), static match => match.IsTextRenderingMode3);
        Assert.Contains("visible tail", result.Document.Reader.Text(), StringComparison.Ordinal);
        PdfTextMatch afterVisible = Assert.Single(result.Document.TextEditor.Find("visible tail"));
        Assert.InRange(afterVisible.X, beforeVisible.X - 0.01D, beforeVisible.X + 0.01D);
        Assert.InRange(afterVisible.Y, beforeVisible.Y - 0.01D, beforeVisible.Y + 0.01D);
        VisualRasterComparison rendering = VisualBaselineTestSupport.CompareRasterImages(
            PdfPageImageRenderer.RenderPageAsPng(source),
            PdfPageImageRenderer.RenderPageAsPng(result.Document.ToBytes()),
            channelTolerance: 0,
            allowedDifferentPixels: 0);
        Assert.True(rendering.Passed, $"Visible rendering changed by {rendering.DifferentPixels} pixels.");
    }

    [Fact]
    public void RenderingMode3OccurrenceIdentityDisambiguatesCoincidentVisibleText() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 50 700 Td (token) Tj ET\n" +
            "BT /F1 12 Tf 3 Tr 50 700 Td (token) Tj ET\n");
        var searchOptions = new PdfTextSearchOptions { MatchCase = true, IncludeTextRenderingMode3 = true };
        PdfTextMatch[] matches = PdfDocument.Load(source).TextEditor.Find("token", searchOptions).ToArray();
        PdfTextMatch ocrMatch = Assert.Single(matches, static match => match.IsTextRenderingMode3);

        PdfTextEditResult replaced = PdfDocument.Load(source).TextEditor.Replace(
            ocrMatch,
            "value",
            new PdfTextEditOptions { AllowTextRenderingMode3 = true });
        PdfTextMatch replacement = Assert.Single(replaced.Document.TextEditor.Find("value", searchOptions));
        Assert.True(replacement.IsTextRenderingMode3);
        Assert.Single(replaced.Document.TextEditor.Find("token", searchOptions), static match => !match.IsTextRenderingMode3);
        Assert.Contains("(token) Tj ET", PdfEncoding.Latin1GetString(replaced.Document.ToBytes()), StringComparison.Ordinal);

        PdfTextEditResult moved = PdfDocument.Load(source).TextEditor.Move(
            ocrMatch,
            30D,
            -20D,
            new PdfTextEditOptions { AllowTextRenderingMode3 = true });
        PdfTextMatch movedOcr = Assert.Single(moved.Document.TextEditor.Find("token", searchOptions), static match => match.IsTextRenderingMode3);
        Assert.InRange(movedOcr.X, ocrMatch.X + 29.9D, ocrMatch.X + 30.1D);
        Assert.InRange(movedOcr.Y, ocrMatch.Y - 20.1D, ocrMatch.Y - 19.9D);
        Assert.Single(moved.Document.TextEditor.Find("token", searchOptions), static match => !match.IsTextRenderingMode3);
    }

    [Fact]
    public void RenderingMode3ExactEditIgnoresCoincidentUnsupportedVisibleOperator() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 50 700 Td <00410042> Tj /F2 12 Tf 3 Tr 1 0 0 1 50 700 Tm (token) Tj ET\n",
            additionalObjects: "7 0 obj\n<< /Type /Font /Subtype /CIDFontType2 /BaseFont /Vertical /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /DW 600 >>\nendobj\n");
        source = PdfEncoding.Latin1GetBytes(PdfEncoding.Latin1GetString(source).Replace(
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            "<< /Type /Font /Subtype /Type0 /BaseFont /Vertical /Encoding /Identity-V /DescendantFonts [7 0 R] >>"));
        var searchOptions = new PdfTextSearchOptions { MatchCase = true, IncludeTextRenderingMode3 = true };
        PdfTextMatch ocr = Assert.Single(PdfDocument.Load(source).TextEditor.Find("token", searchOptions));

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.Replace(
            ocr,
            "value",
            new PdfTextEditOptions { AllowTextRenderingMode3 = true });
        string raw = PdfEncoding.Latin1GetString(result.Document.ToBytes());

        Assert.Contains("<00410042> Tj", raw, StringComparison.Ordinal);
        Assert.Single(result.Document.TextEditor.Find("value", searchOptions), static match => match.IsTextRenderingMode3);
    }

    [Fact]
    public void LocatedEditPreservesNumericOnlyTJPositioningOperator() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 50 700 Td (keep) Tj [-5000] TJ (token) Tj ET\n");
        PdfTextMatch target = Assert.Single(PdfDocument.Load(source).TextEditor.Find("token", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextMatch keepBefore = Assert.Single(PdfDocument.Load(source).TextEditor.Find("keep", new PdfTextSearchOptions { MatchCase = true }));

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.Replace(target, "value");
        string raw = PdfEncoding.Latin1GetString(result.Document.ToBytes());
        PdfTextMatch keepAfter = Assert.Single(result.Document.TextEditor.Find("keep", new PdfTextSearchOptions { MatchCase = true }));

        Assert.Contains("(keep) Tj [-5000] TJ", raw, StringComparison.Ordinal);
        Assert.InRange(keepAfter.X, keepBefore.X - 0.01D, keepBefore.X + 0.01D);
        Assert.Single(result.Document.TextEditor.Find("value", new PdfTextSearchOptions { MatchCase = true }));
    }

    [Fact]
    public void RenderingMode3OptInsExcludeType3GlyphPrograms() {
        byte[] source = BuildRenderingMode3Type3TextPdf();
        var searchOptions = new PdfTextSearchOptions { MatchCase = true, IncludeTextRenderingMode3 = true };
        PdfTextSpan span = Assert.Single(PdfReadDocument.Open(source).Pages[0].GetTextSpans());
        var region = new PdfPageRegion(1, span.X, span.Y - span.FontSize, Math.Max(1D, span.Advance), span.FontSize * 2D);

        Assert.True(span.IsType3Font);
        Assert.Empty(PdfDocument.Load(source).TextEditor.Find("A", searchOptions));
        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(
            region,
            "B",
            new PdfTextEditOptions { AllowTextRenderingMode3 = true }));
    }

    [Fact]
    public void RotatedMatchUsesMatchedSliceGeometryAndPreservesRotationDuringReplacement() {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf 0 1 -1 0 200 300 Tm (rotate cat) Tj ET\n");

        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find("cat", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.ReplaceAll("cat", "fox", new PdfTextSearchOptions { MatchCase = true });
        PdfTextMatch replacement = Assert.Single(result.Document.TextEditor.Find("fox", new PdfTextSearchOptions { MatchCase = true }));

        Assert.InRange(match.RotationDegrees, 89.9D, 90.1D);
        Assert.True(match.Height > match.Width);
        Assert.InRange(replacement.RotationDegrees, 89.9D, 90.1D);
    }

    [Fact]
    public void ReplaceAllMapsCrossSpanPhraseEditsWithoutNormalizingUnmatchedSpanText() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 50 700 Td (alpha) Tj 38 0 Td (beta tail) Tj ET\n");

        PdfTextMatch phrase = Assert.Single(PdfDocument.Load(source).TextEditor.Find("alpha beta", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.ReplaceAll("alpha beta", "gamma", new PdfTextSearchOptions { MatchCase = true });
        string text = result.Document.Reader.Text();

        Assert.True(phrase.Width > 38D);
        Assert.Contains("gamma", text, StringComparison.Ordinal);
        Assert.Contains("tail", text, StringComparison.Ordinal);
        Assert.DoesNotContain("alpha", text, StringComparison.Ordinal);
        Assert.DoesNotContain("beta", text, StringComparison.Ordinal);
    }

    [Fact]
    public void FindUsesDecodedGlyphAdvancesForSubstringGeometry() {
        byte[] source = BuildRawTextPdf("BT /F1 20 Tf 50 700 Td (iiiiWWWW) Tj ET\n");

        PdfTextMatch narrow = Assert.Single(PdfDocument.Load(source).TextEditor.Find("iiii", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextMatch wide = Assert.Single(PdfDocument.Load(source).TextEditor.Find("WWWW", new PdfTextSearchOptions { MatchCase = true }));

        Assert.True(wide.Width > narrow.Width * 2D);
    }

    [Fact]
    public void FindGroupsRotatedSpansByTheirProjectedBaseline() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 0 1 -1 0 200 300 Tm (alpha) Tj ET\n" +
            "BT /F1 12 Tf 0 1 -1 0 200 340 Tm (beta) Tj ET\n");

        PdfTextMatch phrase = Assert.Single(PdfDocument.Load(source).TextEditor.Find("alpha beta", new PdfTextSearchOptions { MatchCase = true }));

        Assert.InRange(phrase.RotationDegrees, 89.9D, 90.1D);
    }

    [Fact]
    public void InspectOrdersRotatedSpansAlongTheirProjectedBaseline() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 0 1 -1 0 200 300 Tm (alpha) Tj ET\n" +
            "BT /F1 12 Tf 0 1 -1 0 200 340 Tm (beta) Tj ET\n");

        PdfRegionText inspected = PdfDocument.Load(source).TextEditor.Inspect(
            new PdfPageRegion(1, 180D, 280D, 50D, 100D));

        Assert.Equal("alpha beta", inspected.Text);
    }

    [Fact]
    public void MovePreservesIndependentSpanStyleAndPlacement() {
        byte[] source = BuildRawTextPdf(
            "1 0 0 rg BT /F1 12 Tf 50 700 Td (red) Tj ET\n" +
            "0 0 1 rg BT /F2 18 Tf 90 700 Td (blue) Tj ET\n");
        var region = new PdfPageRegion(1, 45D, 680D, 140D, 45D);

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.Move(region, 40D, -30D);
        PdfReadPage page = PdfReadDocument.Open(result.Document.ToBytes()).Pages[0];
        PdfTextSpan red = Assert.Single(page.GetTextSpans(), static span => span.Text == "red");
        PdfTextSpan blue = Assert.Single(page.GetTextSpans(), static span => span.Text == "blue");

        Assert.InRange(red.X, 89.9D, 90.1D);
        Assert.InRange(blue.X, 129.9D, 130.1D);
        Assert.Equal(12D, red.FontSize, 2);
        Assert.Equal(18D, blue.FontSize, 2);
        Assert.True(red.Color!.Value.R > red.Color.Value.B);
        Assert.True(blue.Color!.Value.B > blue.Color.Value.R);
    }

    [Fact]
    public void InspectDominantStyleIncludesPaintColor() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 0 0 1 rg 50 700 Td (x) Tj ET\n" +
            "BT /F1 12 Tf 1 0 0 rg 65 700 Td (dominant-red) Tj ET\n");

        PdfRegionText inspected = PdfDocument.Load(source).TextEditor.Inspect(new PdfPageRegion(1, 45D, 680D, 180D, 45D));

        Assert.True(inspected.Color.ToNormalizedRgb().R > inspected.Color.ToNormalizedRgb().B);
    }

    [Fact]
    public void ReplaceAllReflowsTrailingCrossSpanSuffixAndUsesOneBatchStamp() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 50 700 Td (alpha) Tj 38 0 Td (beta tail) Tj ET\n");

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.ReplaceAll("alpha beta", "a much wider replacement", new PdfTextSearchOptions { MatchCase = true });
        PdfTextMatch replacement = Assert.Single(result.Document.TextEditor.Find("a much wider replacement", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextMatch tail = Assert.Single(result.Document.TextEditor.Find("tail", new PdfTextSearchOptions { MatchCase = true }));
        string syntax = System.Text.Encoding.GetEncoding(28591).GetString(result.Document.ToBytes());

        Assert.True(tail.X >= replacement.X + replacement.Width - 1D);
        Assert.Contains("/OIMOEditF1", syntax, StringComparison.Ordinal);
        Assert.DoesNotContain("/OIMOEditF2", syntax, StringComparison.Ordinal);
    }

    [Fact]
    public void ReplaceAllPreflightsTheCompleteBatchStreamAgainstDecodedByteLimits() {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf 50 700 Td (cat cat) Tj ET\n");
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxDecodedStreamBytes = 256 }
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfDocument.Load(source).TextEditor.ReplaceAll(
                "cat",
                new string('x', 300),
                new PdfTextSearchOptions { MatchCase = true },
                readOptions: readOptions));

        Assert.Equal(nameof(PdfReadLimitKind.DecodedStreamBytes), exception.LimitName);
        Assert.True(exception.Actual > exception.Limit);
    }

    [Fact]
    public void ReplaceAllReflowsDenseSharedLineSpansWithoutPerMatchRescans() {
        const int spanCount = 256;
        var content = new System.Text.StringBuilder("BT /F1 12 Tf 20 700 Td ");
        for (int index = 0; index < spanCount; index++) content.Append("(a) Tj 6 0 Td ");
        content.Append("ET\n");
        byte[] source = BuildRawTextPdf(content.ToString());

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.ReplaceAll(
            "a",
            "b",
            new PdfTextSearchOptions { MatchCase = true });

        Assert.Equal(spanCount, result.AffectedCount);
        Assert.Equal(spanCount, result.Document.TextEditor.Find("b", new PdfTextSearchOptions { MatchCase = true }).Count);
    }

    [Fact]
    public void ReplaceAllReflowsAnUnmatchedTrailingSpanInTheSameTextFlow() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 50 700 Td (cat) Tj ET\n" +
            "BT /F1 12 Tf 75 700 Td (tail) Tj ET\n");

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.ReplaceAll(
            "cat",
            "a much wider replacement",
            new PdfTextSearchOptions { MatchCase = true });
        PdfTextMatch replacement = Assert.Single(result.Document.TextEditor.Find(
            "a much wider replacement",
            new PdfTextSearchOptions { MatchCase = true }));
        PdfTextMatch tail = Assert.Single(result.Document.TextEditor.Find(
            "tail",
            new PdfTextSearchOptions { MatchCase = true }));

        Assert.True(tail.X >= replacement.X + replacement.Width - 1D);
    }

    [Theory]
    [InlineData("1 Tr")]
    [InlineData("2 Tr")]
    [InlineData("4 Tr")]
    [InlineData("5 Tr")]
    [InlineData("6 Tr")]
    public void MutationRejectsTextRenderingModesTheFillOnlyStamperCannotPreserve(string renderingMode) {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf " + renderingMode + " 50 700 Td (clip source) Tj ET\n");
        var region = new PdfPageRegion(1, 45D, 680D, 120D, 45D);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(region, "replacement"));
    }

    [Theory]
    [InlineData("2 0 0 1 50 700 Tm")]
    [InlineData("-1 0 0 1 150 700 Tm")]
    [InlineData("1 .3 0 1 50 700 Tm")]
    public void MutationRejectsTextTransformsTheStandardFontStamperCannotPreserve(string matrix) {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf " + matrix + " (transformed) Tj ET\n");
        var region = new PdfPageRegion(1, 0D, 650D, 300D, 100D);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(region, "replacement"));
    }

    [Fact]
    public void ConformalTextScaleIsPreservedAndMutationRecordsContentOperationAndReadOptions() {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf 2 0 0 2 50 350 Tm (scaled) Tj ET\n");
        var readOptions = new PdfLoadOptions { Limits = new PdfReadLimits { MaxContentOperations = 321 } };
        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find("scaled", new PdfTextSearchOptions { MatchCase = true }));

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.ReplaceAll("scaled", "updated", readOptions: readOptions);
        PdfTextMatch updated = Assert.Single(result.Document.TextEditor.Find("updated", new PdfTextSearchOptions { MatchCase = true }));
        PdfPipelineStep mutation = Assert.Single(result.Document.Pipeline.Steps, static step => step.Kind == PdfPipelineStepKind.Mutation);

        Assert.Equal(24D, match.FontSize, 2);
        Assert.Equal(24D, updated.FontSize, 2);
        Assert.Equal(PdfMutationOperation.ModifyPageContent, mutation.MutationOperation);
        Assert.Equal(321, result.Document.ReadOptions.Limits.MaxContentOperations);
    }

    [Fact]
    public void MutationFailsClosedWhenAppendingWouldReverseOverlappingPaintOrder() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 20 Tf 50 700 Td (covered) Tj ET\n" +
            "1 1 1 rg 45 685 100 30 re f\n");
        var region = new PdfPageRegion(1, 45D, 680D, 110D, 45D);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(region, "changed"));
    }

    [Fact]
    public void MoveChecksTheProjectedDestinationAgainstLaterPaint() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 20 Tf 50 700 Td (move me) Tj ET\n" +
            "1 1 1 rg 295 685 110 30 re f\n");
        var region = new PdfPageRegion(1, 45D, 680D, 120D, 45D);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Move(region, 250D, 0D));
    }

    [Fact]
    public void RotatedPageMoveChecksDestinationInVisualCoordinates() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 20 Tf 50 700 Td (move me) Tj ET\n" +
            "1 1 1 rg 295 685 110 30 re f\n",
            pageEntries: "/Rotate 90");
        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find("move me", new PdfTextSearchOptions { MatchCase = true }));
        var region = new PdfPageRegion(1, match.X - 5D, match.Y - 5D, match.Width + 10D, match.Height + 10D);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Move(region, 250D, 0D));
    }

    [Fact]
    public void ConformalScaleUsesTheRestampFontSizeForStackingBounds() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 2 0 0 2 50 350 Tm (scaled) Tj ET\n" +
            "1 1 1 rg 45 362 120 4 re f\n");
        var region = new PdfPageRegion(1, 45D, 325D, 150D, 60D);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(region, "updated"));
    }

    [Theory]
    [InlineData("2 Tc (spaced) Tj")]
    [InlineData("4 Tw (spaced text) Tj")]
    [InlineData("[(spa) -120 (ced)] TJ")]
    public void MutationRejectsTextSpacingThePlainStamperCannotRecreate(string showText) {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf 50 700 Td " + showText + " ET\n");
        var region = new PdfPageRegion(1, 45D, 680D, 180D, 45D);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(region, "updated"));
    }

    [Fact]
    public void FindReturnsVisibleTextThatMutationCannotSafelyRestamp() {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf 50 700 Td 2 Tc (spaced) Tj ET\n");

        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find(
            "spaced",
            new PdfTextSearchOptions { MatchCase = true }));
        var region = new PdfPageRegion(1, match.X, match.Y, match.Width, match.Height);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(region, "updated"));
    }

    [Fact]
    public void MutationRejectsRemovingTextObjectWhoseFontStateFeedsLaterText() {
        byte[] source = BuildRawTextPdf(
            "BT /F2 20 Tf 50 700 Td (remove me) Tj ET\n" +
            "BT 50 650 Td (keep me) Tj ET\n");
        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find(
            "remove me",
            new PdfTextSearchOptions { MatchCase = true }));

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(
            new PdfPageRegion(1, match.X, match.Y, match.Width, match.Height),
            "updated"));
    }

    [Fact]
    public void WholeWordSearchDoesNotSplitADecomposedGrapheme() {
        const string decomposed = "re\u0301sume\u0301";
        byte[] source = BuildRawTextPdf(
            "/Span << /ActualText <FEFF00720065030100730075006D00650301> >> BDC " +
            "BT /F1 12 Tf 50 700 Td (resume) Tj ET EMC\n");

        Assert.Empty(PdfDocument.Load(source).TextEditor.Find(
            "re",
            new PdfTextSearchOptions { MatchCase = true, WholeWords = true }));
        Assert.Single(PdfDocument.Load(source).TextEditor.Find(
            decomposed,
            new PdfTextSearchOptions { MatchCase = true, WholeWords = true }));
    }

    [Fact]
    public void WholeWordSearchDoesNotSplitBeforeASupplementaryPlaneLetter() {
        const string text = "cat\U00010400";
        byte[] source = BuildRawTextPdf(
            "/Span << /ActualText <FEFF006300610074D801DC00> >> BDC " +
            "BT /F1 12 Tf 50 700 Td (catX) Tj ET EMC\n");

        Assert.Empty(PdfDocument.Load(source).TextEditor.Find(
            "cat",
            new PdfTextSearchOptions { MatchCase = true, WholeWords = true }));
        Assert.Single(PdfDocument.Load(source).TextEditor.Find(
            text,
            new PdfTextSearchOptions { MatchCase = true, WholeWords = true }));
    }

    [Fact]
    public void SearchExcludesInferredSpacesAtMatchBoundaries() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 50 700 Td (alpha) Tj 38 0 Td (beta) Tj ET\n");

        Assert.Empty(PdfDocument.Load(source).TextEditor.Find(" ", new PdfTextSearchOptions { MatchCase = true }));
        Assert.Empty(PdfDocument.Load(source).TextEditor.Find(" beta", new PdfTextSearchOptions { MatchCase = true }));
        Assert.Single(PdfDocument.Load(source).TextEditor.Find("alpha beta", new PdfTextSearchOptions { MatchCase = true }));
    }

    [Fact]
    public void ReplaceAllAppliesOverridesOnlyToReplacementFragments() {
        byte[] source = BuildRawTextPdf(
            "1 0 0 rg BT /F1 12 Tf 50 700 Td (cat tail) Tj ET\n");

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.ReplaceAll(
            "cat",
            "a much wider replacement",
            new PdfTextSearchOptions { MatchCase = true },
            new PdfTextEditOptions { Color = global::OfficeIMO.OfficeColor.FromRgb(0, 0, 255) });
        PdfTextMatch replacement = Assert.Single(result.Document.TextEditor.Find("a much wider replacement", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextMatch tail = Assert.Single(result.Document.TextEditor.Find("tail", new PdfTextSearchOptions { MatchCase = true }));

        Assert.True(replacement.Color.ToNormalizedRgb().B > replacement.Color.ToNormalizedRgb().R);
        Assert.True(tail.Color.ToNormalizedRgb().R > tail.Color.ToNormalizedRgb().B);
        Assert.True(tail.X >= replacement.X + replacement.Width - 1D);
    }

    [Fact]
    public void SearchAndReflowUseAFontRelativeIndependentFlowCutoff() {
        byte[] source = BuildRawTextPdf(
            "BT /F2 72 Tf 50 700 Td (alpha) Tj ET\n" +
            "BT /F2 72 Tf 310 700 Td (beta) Tj ET\n");

        Assert.Single(PdfDocument.Load(source).TextEditor.Find("alpha beta", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.ReplaceAll(
            "alpha",
            "a",
            new PdfTextSearchOptions { MatchCase = true });
        PdfTextMatch beta = Assert.Single(result.Document.TextEditor.Find("beta", new PdfTextSearchOptions { MatchCase = true }));

        Assert.True(beta.X < 310D);
    }

    [Fact]
    public void ReplaceSelectsATextSpanThatOnlyIntersectsTheRegionEdge() {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf 50 700 Td (long source text) Tj ET\n");
        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find(
            "long source text",
            new PdfTextSearchOptions { MatchCase = true }));
        var edge = new PdfPageRegion(1, match.X + 0.25D, match.Y, 1D, match.Height);

        PdfRegionText inspected = PdfDocument.Load(source).TextEditor.Inspect(edge);
        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.Replace(edge, "updated");

        Assert.Contains("long source text", inspected.Text, StringComparison.Ordinal);
        Assert.Equal(1, result.AffectedCount);
        Assert.DoesNotContain("long source text", result.Document.Reader.Text(), StringComparison.Ordinal);
        Assert.Contains("updated", result.Document.Reader.Text(), StringComparison.Ordinal);
    }

    [Fact]
    public void MutationRejectsNonDefaultBlendAndSoftMaskTextEffects() {
        byte[] blend = BuildRawTextPdf(
            "/GSBlend gs BT /F1 12 Tf 50 700 Td (blended) Tj ET\n",
            "/ExtGState << /GSBlend << /BM /Multiply >> >>");
        byte[] masked = BuildRawTextPdf(
            "/GSMask gs BT /F1 12 Tf 50 700 Td (masked) Tj ET\n",
            "/ExtGState << /GSMask << /SMask << /S /Alpha /G 7 0 R >> >> >>",
            "7 0 obj\n<< /Type /XObject /Subtype /Form /BBox [0 0 600 800] /Group << /S /Transparency /CS /DeviceRGB >> /Length 0 >>\nstream\nendstream\nendobj\n");
        var region = new PdfPageRegion(1, 45D, 680D, 160D, 45D);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(blend).TextEditor.Replace(region, "updated"));
        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(masked).TextEditor.Replace(region, "updated"));
    }

    [Fact]
    public void MutationRejectsUnsupportedBlendAndMalformedSoftMaskEffects() {
        byte[] blend = BuildRawTextPdf(
            "/GSBlend gs BT /F1 12 Tf 50 700 Td (blended) Tj ET\n",
            "/ExtGState << /GSBlend << /BM /UnsupportedMode >> >>");
        byte[] masked = BuildRawTextPdf(
            "/GSMask gs BT /F1 12 Tf 50 700 Td (masked) Tj ET\n",
            "/ExtGState << /GSMask << /SMask << /S /Alpha >> >> >>");
        var region = new PdfPageRegion(1, 45D, 680D, 160D, 45D);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(blend).TextEditor.Replace(region, "updated"));
        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(masked).TextEditor.Replace(region, "updated"));
    }

    [Fact]
    public void MutationRejectsTextInAFormWithInheritedBlendEffect() {
        const string formText = "BT /F1 12 Tf 50 700 Td (form text) Tj ET\n";
        byte[] source = BuildRawTextPdf(
            "/GSBlend gs /Fm Do\n",
            "/ExtGState << /GSBlend << /BM /Multiply >> >> /XObject << /Fm 7 0 R >>",
            "7 0 obj\n<< /Type /XObject /Subtype /Form /BBox [0 0 600 800] /Resources << /Font << /F1 5 0 R >> >> /Length " + System.Text.Encoding.ASCII.GetByteCount(formText) + " >>\nstream\n" + formText + "endstream\nendobj\n");
        var region = new PdfPageRegion(1, 45D, 680D, 160D, 45D);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(region, "updated"));
    }

    [Fact]
    public void InnerGraphicsStateDoesNotClearAnInheritedUnsupportedFormEffect() {
        const string formText = "/GSOpacity gs BT /F1 12 Tf 50 700 Td (form text) Tj ET\n";
        byte[] source = BuildRawTextPdf(
            "/GSBlend gs /Fm Do\n",
            "/ExtGState << /GSBlend << /BM /Multiply >> >> /XObject << /Fm 7 0 R >>",
            "7 0 obj\n<< /Type /XObject /Subtype /Form /BBox [0 0 600 800] /Resources << /Font << /F1 5 0 R >> /ExtGState << /GSOpacity << /ca 0.5 >> >> >> /Length " + System.Text.Encoding.ASCII.GetByteCount(formText) + " >>\nstream\n" + formText + "endstream\nendobj\n");
        var region = new PdfPageRegion(1, 45D, 680D, 160D, 45D);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(region, "updated"));
    }

    [Fact]
    public void EditingEarlierTextDoesNotDuplicateASurvivingLaterSpan() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 50 700 Td (edit) Tj ET\n" +
            "BT /F1 12 Tf 50 650 Td (survivor) Tj ET\n");

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.ReplaceAll(
            "edit",
            "updated",
            new PdfTextSearchOptions { MatchCase = true });

        Assert.Single(result.Document.TextEditor.Find("survivor", new PdfTextSearchOptions { MatchCase = true }));
        Assert.Single(PdfReadDocument.Open(result.Document.ToBytes()).Pages[0].GetTextSpans(), static span => span.Text == "survivor");
    }

    [Fact]
    public void MutationFailsClosedWhenAReferencedLaterPaintCannotBeBounded() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 50 700 Td (source) Tj ET\n/Sh1 sh\n",
            "/Shading << /Sh1 7 0 R >>",
            "7 0 obj\n<< /ShadingType 4 /ColorSpace /DeviceRGB >>\nendobj\n");
        var region = new PdfPageRegion(1, 45D, 680D, 120D, 45D);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(region, "updated"));
    }

    [Fact]
    public void MutationRejectsTextWhosePatternPaintCannotBeRestamped() {
        byte[] source = BuildRawTextPdf(
            "/PCS cs /P1 scn BT /F1 12 Tf 50 700 Td (pattern text) Tj ET\n",
            "/ColorSpace << /PCS /Pattern >> /Pattern << /P1 7 0 R >>",
            "7 0 obj\n<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 8 8] /XStep 8 /YStep 8 /Resources << >> /Length 0 >>\nstream\nendstream\nendobj\n");
        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find("pattern text", new PdfTextSearchOptions { MatchCase = true }));
        var region = new PdfPageRegion(1, match.X, match.Y, match.Width, match.Height);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(region, "updated"));
    }

    [Fact]
    public void MutationRejectsTextAfterAnUnresolvedFillColorSpaceSelection() {
        byte[] source = BuildRawTextPdf(
            "1 0 0 rg /Missing cs 0 1 0 scn BT /F1 12 Tf 50 700 Td (unknown color) Tj ET\n");
        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find("unknown color", new PdfTextSearchOptions { MatchCase = true }));
        var region = new PdfPageRegion(1, match.X, match.Y, match.Width, match.Height);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(region, "updated"));
    }

    [Theory]
    [InlineData("/Span << /MCID 0 >> BDC", "EMC")]
    [InlineData("/OC /Layer BDC", "EMC")]
    public void MutationRejectsTextBoundToTaggedOrOptionalContent(string beginMarkedContent, string endMarkedContent) {
        byte[] source = BuildRawTextPdf(
            beginMarkedContent + " BT /F1 12 Tf 50 700 Td (structured text) Tj ET " + endMarkedContent + "\n");
        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find("structured text", new PdfTextSearchOptions { MatchCase = true }));
        var region = new PdfPageRegion(1, match.X, match.Y, match.Width, match.Height);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(region, "updated"));
    }

    [Fact]
    public void MutationRejectsTextObjectsThatEstablishPersistentGraphicsState() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 1 0 0 rg 50 700 Td (stateful text) Tj ET\n" +
            "0 0 40 40 re f\n");
        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find("stateful text", new PdfTextSearchOptions { MatchCase = true }));
        var region = new PdfPageRegion(1, match.X, match.Y, match.Width, match.Height);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(region, "updated"));
    }

    [Fact]
    public void SearchAndInspectOrderRightToLeftSpansAlongDecreasingBaselines() {
        byte[] source = BuildRawTextPdf(
            "/Span << /ActualText <FEFF05E905DC05D505DD> >> BDC BT /F1 12 Tf 220 700 Td (x) Tj ET EMC\n" +
            "/Span << /ActualText <FEFF05E205D505DC05DD> >> BDC BT /F1 12 Tf 205 700 Td (x) Tj ET EMC\n");
        Assert.Equal(new[] { "שלום", "עולם" }, PdfReadDocument.Open(source).Pages[0].GetTextSpans().Select(static span => span.Text).ToArray());

        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find("שלום עולם", new PdfTextSearchOptions { MatchCase = true }));
        PdfRegionText inspected = PdfDocument.Load(source).TextEditor.Inspect(new PdfPageRegion(1, 190, 680, 60, 40));

        Assert.Equal("שלום עולם", match.Text);
        Assert.Equal("שלום עולם", inspected.Text);
    }

    [Fact]
    public void ReplaceAllContinuesSuffixFromTheFinalReplacementLine() {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf 50 700 Td (cat tail) Tj ET\n");

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.ReplaceAll("cat", "foo\nbar", new PdfTextSearchOptions { MatchCase = true });

        Assert.Single(result.Document.TextEditor.Find("bar tail", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextMatch bar = Assert.Single(result.Document.TextEditor.Find("bar", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextMatch tail = Assert.Single(result.Document.TextEditor.Find("tail", new PdfTextSearchOptions { MatchCase = true }));
        Assert.InRange(tail.Y, bar.Y - 0.5D, bar.Y + 0.5D);
        Assert.True(tail.X > bar.X);
    }

    [Theory]
    [InlineData("foo\n")]
    [InlineData("\n")]
    public void ReplaceAllContinuesSuffixAfterTrailingEmptyReplacementLine(string replacement) {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf 50 700 Td (cat tail) Tj ET\n");

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.ReplaceAll(
            "cat",
            replacement,
            new PdfTextSearchOptions { MatchCase = true });

        PdfTextMatch tail = Assert.Single(result.Document.TextEditor.Find("tail", new PdfTextSearchOptions { MatchCase = true }));
        Assert.True(tail.Y < 699D);
        Assert.InRange(tail.X, 49D, 53D);
    }

    [Fact]
    public void ReplaceAllProjectsRotatedReplacementAdvanceOntoSourceFlow() {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf 50 700 Td (cat tail) Tj ET\n");

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.ReplaceAll(
            "cat",
            "fox",
            new PdfTextSearchOptions { MatchCase = true },
            new PdfTextEditOptions { RotationDegrees = 90D });
        PdfTextMatch replacement = Assert.Single(result.Document.TextEditor.Find("fox", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextMatch tail = Assert.Single(result.Document.TextEditor.Find("tail", new PdfTextSearchOptions { MatchCase = true }));

        Assert.InRange(replacement.RotationDegrees, 89.9D, 90.1D);
        Assert.InRange(tail.X, 49D, 53D);
        Assert.True(tail.Y > replacement.Y);
    }

    [Fact]
    public void SearchIncludesVisibleArtifactTextButMutationFailsClosed() {
        byte[] source = BuildRawTextPdf("/Artifact BMC BT /F1 12 Tf 50 700 Td (visible footer) Tj ET EMC\n");
        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find("visible footer", new PdfTextSearchOptions { MatchCase = true }));
        var region = new PdfPageRegion(1, match.X, match.Y, match.Width, match.Height);

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(region, "updated footer"));
    }

    [Fact]
    public void TextBatchStampIsolatesInheritedTransformAndClipState() {
        byte[] source = BuildRawTextPdf("2 0 0 2 0 0 cm 0 0 10 10 re W n\n");

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.Add(
            new PdfPageRegion(1, 100D, 100D, 160D, 30D),
            "isolated stamp");
        PdfTextMatch match = Assert.Single(result.Document.TextEditor.Find("isolated stamp", new PdfTextSearchOptions { MatchCase = true }));

        Assert.InRange(match.X, 99.9D, 100.1D);
        Assert.InRange(match.Y, 113D, 117D);
    }

    [Fact]
    public void MutationRejectsTextInheritedFromTransparencyGroupForm() {
        const string formText = "BT /F1 12 Tf 50 700 Td (group text) Tj ET\n";
        byte[] source = BuildRawTextPdf(
            "/Fm Do\n",
            "/XObject << /Fm 7 0 R >>",
            "7 0 obj\n<< /Type /XObject /Subtype /Form /BBox [0 0 600 800] /Group << /S /Transparency >> /Resources << /Font << /F1 5 0 R >> >> /Length " + System.Text.Encoding.ASCII.GetByteCount(formText) + " >>\nstream\n" + formText + "endstream\nendobj\n");
        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(
            new PdfPageRegion(1, 45, 680, 100, 40),
            "updated"));
    }

    [Fact]
    public void TextEditorCoordinatesAreRelativeToNonzeroPageBoxOrigin() {
        byte[] source = BuildRawTextPdf(
            "BT /F1 12 Tf 150 650 Td (existing) Tj ET\n",
            pageEntries: "/CropBox [100 100 500 700]");

        PdfTextMatch existing = Assert.Single(PdfDocument.Load(source).TextEditor.Find("existing", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextEditResult replaced = PdfDocument.Load(source).TextEditor.Replace(
            new PdfPageRegion(1, existing.X, existing.Y, existing.Width, existing.Height),
            "changed");
        PdfTextEditResult added = PdfDocument.Load(source).TextEditor.Add(new PdfPageRegion(1, 0, 0, 120, 40), "origin text");
        PdfTextMatch addedMatch = Assert.Single(added.Document.TextEditor.Find("origin text", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextMatch changed = Assert.Single(replaced.Document.TextEditor.Find("changed", new PdfTextSearchOptions { MatchCase = true }));

        Assert.InRange(existing.X, 49.9D, 50.1D);
        Assert.InRange(existing.Y, 546D, 548D);
        Assert.InRange(addedMatch.X, -0.1D, 0.1D);
        Assert.InRange(addedMatch.Y, 24D, 26D);
        Assert.InRange(changed.X, existing.X - 0.1D, existing.X + 0.1D);
    }

    [Theory]
    [InlineData("\n")]
    [InlineData("\r\n")]
    [InlineData("\r\n\n")]
    public void AddRejectsLineBreakOnlyText(string text) {
        byte[] source = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Page")).ToBytes();

        Assert.Throws<ArgumentException>(() => PdfDocument.Load(source).TextEditor.Add(new PdfPageRegion(1, 20, 20, 100, 30), text));
    }

    [Fact]
    public void MutationRejectsUnmodeledNonstrokingOverprintState() {
        byte[] source = BuildRawTextPdf(
            "/GSOverprint gs BT /F1 12 Tf 50 700 Td (overprint) Tj ET\n",
            "/ExtGState << /GSOverprint << /op true /OPM 1 >> >>");

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Replace(
            new PdfPageRegion(1, 45D, 680D, 160D, 45D),
            "updated"));
    }

    [Fact]
    public void MutationRejectsActualTextThatDiffersFromPaintedGlyphs() {
        byte[] source = BuildRawTextPdf(
            "/Span << /ActualText <FEFF006600660069> >> BDC " +
            "BT /F1 12 Tf 50 700 Td (x) Tj ET EMC\n");
        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find("ffi", new PdfTextSearchOptions { MatchCase = true }));

        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).TextEditor.Move(
            new PdfPageRegion(1, match.X, match.Y, match.Width, match.Height),
            20D,
            0D));
    }

    [Fact]
    public void MovePreservesAuthoredEdgeWhitespace() {
        byte[] source = BuildRawTextPdf("BT /F1 12 Tf 50 700 Td ( tail ) Tj ET\n");
        PdfTextMatch match = Assert.Single(PdfDocument.Load(source).TextEditor.Find("tail", new PdfTextSearchOptions { MatchCase = true }));

        PdfTextEditResult result = PdfDocument.Load(source).TextEditor.Move(
            new PdfPageRegion(1, match.X, match.Y, match.Width, match.Height),
            20D,
            0D);

        Assert.Contains("<207461696C20> Tj", PdfEncoding.Latin1GetString(result.Document.ToBytes()), StringComparison.Ordinal);
        PdfTextSpan moved = Assert.Single(PdfReadDocument.Open(result.Document.ToBytes()).Pages[0].GetTextSpans(), static span => span.Text == "tail");
        Assert.Equal(" tail ", moved.RestampText);
    }

    [Fact]
    public void TextMutationsPreserveAnExistingAcroFormCatalogGraph() {
        byte[] source = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Form and text edit")).ToBytes();
        byte[] form = PdfDocument.Load(source).Forms.Edit(edit => edit.Create(new PdfFormFieldCreateOptions {
            Name = "customer.notes",
            Kind = PdfFormFieldCreationKind.Text,
            X = 72D,
            Y = 600D,
            Width = 180D,
            Height = 24D,
            Value = "kept"
        })).ToBytes();

        PdfTextEditResult added = PdfDocument.Load(form).TextEditor.Add(new PdfPageRegion(1, 72D, 520D, 180D, 30D), "added text");
        PdfTextMatch sourceMatch = Assert.Single(added.Document.TextEditor.Find("Form and text edit", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextEditResult moved = added.Document.TextEditor.Move(
            new PdfPageRegion(1, sourceMatch.X, sourceMatch.Y, sourceMatch.Width, sourceMatch.Height),
            20D,
            -20D);
        PdfTextMatch movedMatch = Assert.Single(moved.Document.TextEditor.Find("Form and text edit", new PdfTextSearchOptions { MatchCase = true }));
        PdfTextEditResult result = moved.Document.TextEditor.Replace(
            new PdfPageRegion(1, movedMatch.X, movedMatch.Y, movedMatch.Width, movedMatch.Height),
            "updated text");

        PdfFormField field = Assert.Single(result.Document.Inspect().FormFields);
        Assert.Equal("customer.notes", field.Name);
        Assert.Equal("kept", field.Value);
        Assert.Single(result.Document.TextEditor.Find("added text", new PdfTextSearchOptions { MatchCase = true }));
        Assert.Single(result.Document.TextEditor.Find("updated text", new PdfTextSearchOptions { MatchCase = true }));
    }

    [Fact]
    public void ReplaceCarriesConfiguredContentNestingLimitThroughTextRemoval() {
        string nestedOperand = new string('[', 129) + "0" + new string(']', 129) + " n\n";
        byte[] source = BuildRawTextPdf(nestedOperand + "BT /F1 12 Tf 50 700 Td (replace me) Tj ET\n");
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxContentNestingDepth = 130 }
        };
        PdfDocument document = PdfDocument.Load(source, readOptions);
        PdfTextMatch match = Assert.Single(document.TextEditor.Find("replace me", new PdfTextSearchOptions { MatchCase = true }));

        PdfTextEditResult result = document.TextEditor.Replace(
            new PdfPageRegion(1, match.X, match.Y, match.Width, match.Height),
            "replaced");

        Assert.Single(result.Document.TextEditor.Find("replaced", new PdfTextSearchOptions { MatchCase = true }));
    }

    [Fact]
    public void ReplaceUsesTokenizedTextObjectsAcrossNamesAndInlineImagePayloads() {
        byte[] source = BuildRawTextPdf(
            "BI /W 1 /H 1 /BPC 8 /CS /RGB ID BT EI " +
            "BT /F1 12 Tf 50 700 Td /ET MP (replace me) Tj ET\n");
        PdfDocument document = PdfDocument.Load(source);
        PdfTextMatch match = Assert.Single(document.TextEditor.Find("replace me", new PdfTextSearchOptions { MatchCase = true }));

        PdfTextEditResult result = document.TextEditor.Replace(
            new PdfPageRegion(1, match.X, match.Y, match.Width, match.Height),
            "replaced");

        Assert.Empty(result.Document.TextEditor.Find("replace me", new PdfTextSearchOptions { MatchCase = true }));
        Assert.Single(result.Document.TextEditor.Find("replaced", new PdfTextSearchOptions { MatchCase = true }));
    }

    [Fact]
    public void TextAddRejectsTaggedCatalogWithoutOwnedStructureAssociation() {
        byte[] raw = BuildRawTextPdf(
            "BT /F1 12 Tf 50 700 Td (tagged source) Tj ET\n",
            additionalObjects: "7 0 obj\n<< /Type /StructTreeRoot /K [] >>\nendobj\n");
        string taggedText = PdfEncoding.Latin1GetString(raw).Replace(
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Catalog /Pages 2 0 R /MarkInfo << /Marked true >> /StructTreeRoot 7 0 R >>");

        PdfMutationBlockedException exception = Assert.Throws<PdfMutationBlockedException>(() =>
            PdfDocument.Load(PdfEncoding.Latin1GetBytes(taggedText)).TextEditor.Add(
                new PdfPageRegion(1, 100D, 100D, 160D, 30D),
                "new text"));

        Assert.Contains("FullRewrite.TaggedContent", exception.Plan.BlockerCodes);
    }

    [Fact]
    public void SearchOptionsSnapshotPagesAndRejectInvalidSelection() {
        int[] pages = { 1 };
        var options = new PdfTextSearchOptions { PageNumbers = pages };
        pages[0] = 2;

        Assert.Equal(1, Assert.Single(options.PageNumbers!));
        Assert.Throws<ArgumentOutOfRangeException>(() => options.PageNumbers = new[] { 0 });
        Assert.Throws<ArgumentException>(() => options.PageNumbers = new[] { 1, 1 });
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfPageRegion(0, 0D, 0D, 10D, 10D));
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfTextEditOptions { FontSize = 0D });
    }

    [Fact]
    public void PublicRedactionStillPaintsAndRemovesIntersectingAnnotations() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Secret marker"))
            .ToBytes();
        IReadOnlyList<PdfTextSpan> spans = PdfReadDocument.Open(source).Pages[0].GetTextSpans();
        PdfPageRegion region = RegionAround(spans);
        byte[] annotated = PdfDocument.Load(source).Annotations.Add(new PdfAnnotationCreateOptions {
            PageNumber = 1,
            Subtype = "Highlight",
            Rectangle = new[] { region.X, region.Y, region.Right, region.Top },
            QuadPoints = new[] { region.X, region.Top, region.Right, region.Top, region.X, region.Y, region.Right, region.Y }
        }).Bytes;

        PdfDocument redacted = PdfDocument.Load(annotated).Edited(copy => copy.Redactions.Apply(new[] { region.ToRedactionAreaForTest() }));

        Assert.DoesNotContain("Secret marker", redacted.Reader.Text(), StringComparison.Ordinal);
        Assert.Empty(redacted.Reader.AnnotationsBySubtype("Highlight"));
    }

    private static PdfPageRegion RegionAround(IReadOnlyList<PdfTextSpan> spans) {
        double left = spans.Min(static span => span.X);
        double right = spans.Max(static span => span.X + Math.Max(1D, Math.Abs(span.Advance)));
        double bottom = spans.Min(static span => span.Y - span.FontSize * 0.3D);
        double top = spans.Max(static span => span.Y + span.FontSize * 0.9D);
        return new PdfPageRegion(1, left - 0.5D, bottom, right - left + 1D, top - bottom);
    }

    private static byte[] BuildRawTextPdf(string content, string additionalResources = "", string additionalObjects = "", string pageEntries = "", string firstBaseFont = "Helvetica") {
        byte[] contentBytes = System.Text.Encoding.ASCII.GetBytes(content);
        using var output = new MemoryStream();
        WriteAscii(output, "%PDF-1.7\n");
        WriteAscii(output, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        WriteAscii(output, "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n");
        WriteAscii(output, "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 800] " + pageEntries + " /Resources << /Font << /F1 5 0 R /F2 6 0 R >> " + additionalResources + " >> /Contents 4 0 R >>\nendobj\n");
        WriteAscii(output, "4 0 obj\n<< /Length " + contentBytes.Length + " >>\nstream\n");
        output.Write(contentBytes, 0, contentBytes.Length);
        WriteAscii(output, "endstream\nendobj\n");
        WriteAscii(output, "5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /" + firstBaseFont + " >>\nendobj\n");
        WriteAscii(output, "6 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>\nendobj\n");
        WriteAscii(output, additionalObjects);
        WriteAscii(output, "trailer\n<< /Root 1 0 R /Size 8 >>\n%%EOF\n");
        return output.ToArray();
    }

    private static byte[] BuildRenderingMode3Type3TextPdf() {
        const string type3Font = "<< /Type /Font /Subtype /Type3 /Name /F1 /BaseFont /PaintedGlyph " +
            "/FontBBox [0 0 600 700] /FontMatrix [0.001 0 0 0.001 0 0] " +
            "/CharProcs << /A 7 0 R >> /Encoding << /Type /Encoding /Differences [65 /A] >> " +
            "/FirstChar 65 /LastChar 65 /Widths [600] /Resources << >> >>";
        const string glyph = "0 0 600 700 d1 0 0 600 700 re f\n";
        byte[] source = BuildRawTextPdf(
            "BT /F1 24 Tf 3 Tr 50 700 Td (A) Tj ET\n",
            additionalObjects: "7 0 obj\n<< /Length " + glyph.Length + " >>\nstream\n" + glyph + "endstream\nendobj\n");
        string raw = PdfEncoding.Latin1GetString(source).Replace(
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            type3Font);
        return PdfEncoding.Latin1GetBytes(raw);
    }

    private static void WriteAscii(Stream stream, string value) {
        byte[] bytes = System.Text.Encoding.ASCII.GetBytes(value);
        stream.Write(bytes, 0, bytes.Length);
    }

}

internal static class PdfTextEditorTestExtensions {
    internal static PdfRedactionArea ToRedactionAreaForTest(this PdfPageRegion region) =>
        new PdfRedactionArea(region.PageNumber, region.X, region.Y, region.Width, region.Height);
}
