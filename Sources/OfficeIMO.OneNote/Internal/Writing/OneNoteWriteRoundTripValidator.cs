using OfficeIMO.Drawing;

namespace OfficeIMO.OneNote;

/// <summary>
/// Checks the generated section's page identity/order/relationships, structural content hierarchy,
/// rich-text runs, supported layout, ink, math and media metadata, and binary payload resolution state.
/// </summary>
internal static class OneNoteWriteRoundTripValidator {
    internal static void ValidateSection(OneNoteSection expected, OneNoteSection actual) {
        ArgumentNullException.ThrowIfNull(expected);
        ArgumentNullException.ThrowIfNull(actual);
        if (!string.Equals(expected.Name, actual.Name, StringComparison.Ordinal)) Fail("section name");
        ValidatePageList(expected.Pages, actual.Pages, "section", PageRole.Current);
    }

    private static void ValidatePageList(
        IReadOnlyList<OneNotePage> expected,
        IReadOnlyList<OneNotePage> actual,
        string path,
        PageRole role) {
        if (expected.Count != actual.Count) Fail(path + " page count");
        for (int index = 0; index < expected.Count; index++) {
            ValidatePage(expected[index], actual[index], path + "/page[" + index + "]", role);
        }
    }

    private static void ValidatePage(OneNotePage expected, OneNotePage actual, string path, PageRole role) {
        if (!Equals(expected.Id, actual.Id)) Fail(path + " identity");
        if (!Equals(expected.RevisionContextId, actual.RevisionContextId)) Fail(path + " revision context");
        if (!string.Equals(expected.Title, actual.Title, StringComparison.Ordinal)) Fail(path + " title");
        bool expectedConflict = role == PageRole.Conflict || expected.IsConflictPage;
        bool expectedVersion = role == PageRole.Version || expected.IsVersionHistoryPage;
        if (expected.Level != actual.Level ||
            expected.IsDeleted != actual.IsDeleted ||
            expectedConflict != actual.IsConflictPage ||
            expectedVersion != actual.IsVersionHistoryPage ||
            !NormalizedStringEquals(expected.OriginalAuthor, actual.OriginalAuthor) ||
            !NormalizedStringEquals(expected.MostRecentAuthor, actual.MostRecentAuthor) ||
            !FloatEquals(expected.WidthHalfInches, actual.WidthHalfInches) ||
            !FloatEquals(expected.HeightHalfInches, actual.HeightHalfInches) ||
            !ExpectedNullableEquals(expected.PageSize, actual.PageSize) ||
            !ExpectedNullableEquals(expected.Orientation, actual.Orientation) ||
            !ExpectedNullableEquals(expected.RightToLeft, actual.RightToLeft) ||
            !ExpectedNullableEquals(expected.IsReadOnly, actual.IsReadOnly) ||
            !ExpectedNullableEquals(expected.ResolveChildCollisions, actual.ResolveChildCollisions) ||
            !FloatEquals(expected.Margins.LeftHalfInches, actual.Margins.LeftHalfInches) ||
            !FloatEquals(expected.Margins.RightHalfInches, actual.Margins.RightHalfInches) ||
            !FloatEquals(expected.Margins.TopHalfInches, actual.Margins.TopHalfInches) ||
            !FloatEquals(expected.Margins.BottomHalfInches, actual.Margins.BottomHalfInches) ||
            !FloatEquals(expected.Margins.OriginXHalfInches, actual.Margins.OriginXHalfInches) ||
            !FloatEquals(expected.Margins.OriginYHalfInches, actual.Margins.OriginYHalfInches)) {
            Fail(path + " metadata");
        }

        if (expected.Outlines.Count != actual.Outlines.Count) Fail(path + " outline count");
        for (int index = 0; index < expected.Outlines.Count; index++) {
            ValidateElement(expected.Outlines[index], actual.Outlines[index], path + "/outline[" + index + "]");
        }
        ValidateElementList(expected.DirectContentList, actual.DirectContentList, path + "/direct");
        ValidatePageList(expected.ConflictPages.ToList(), actual.ConflictPages.ToList(), path + "/conflicts", PageRole.Conflict);
        ValidatePageList(expected.VersionHistory.ToList(), actual.VersionHistory.ToList(), path + "/versions", PageRole.Version);
    }

    private static void ValidateElementList(
        IList<OneNoteElement> expected,
        IList<OneNoteElement> actual,
        string path) {
        if (expected.Count != actual.Count) Fail(path + " content count");
        for (int index = 0; index < expected.Count; index++) {
            ValidateElement(expected[index], actual[index], path + "[" + index + "]");
        }
    }

    private static void ValidateElement(OneNoteElement expected, OneNoteElement actual, string path) {
        if (expected is OneNoteMath expectedMathBlock && actual is OneNoteParagraph actualMathParagraph) {
            ValidateLayout(expected.Layout, actual.Layout, path + " layout");
            if (!NormalizedStringEquals(expected.Author?.Name, actual.Author?.Name)) Fail(path + " author");
            OfficeMathExpression expectedExpression = expectedMathBlock.GetExpression();
            OfficeMathExpression[] actualExpressions = actualMathParagraph.Runs
                .Where(run => run.MathExpression != null)
                .Select(run => run.MathExpression!)
                .ToArray();
            OfficeMathExpression actualExpression = actualExpressions.Length == 1
                ? actualExpressions[0]
                : OfficeMath.Row(actualExpressions);
            if (!OneNoteMathNativeCodec.SameNativeStructure(expectedExpression, actualExpression)) Fail(path + " math expression");
            return;
        }
        if (expected.Kind != actual.Kind) Fail(path + " kind");
        ValidateLayout(expected.Layout, actual.Layout, path + " layout");
        if (!NormalizedStringEquals(expected.Author?.Name, actual.Author?.Name)) Fail(path + " author");

        if (expected is OneNoteOutline expectedOutline && actual is OneNoteOutline actualOutline) {
            ValidateElementList(expectedOutline.ChildList, actualOutline.ChildList, path + "/children");
            return;
        }
        if (expected is OneNoteParagraph expectedParagraph && actual is OneNoteParagraph actualParagraph) {
            ValidateParagraph(expectedParagraph, actualParagraph, path);
            return;
        }
        if (expected is OneNoteTable expectedTable && actual is OneNoteTable actualTable) {
            ValidateTable(expectedTable, actualTable, path);
            return;
        }
        if (expected is OneNoteImage expectedImage && actual is OneNoteImage actualImage) {
            ValidateBinary(expectedImage, actualImage, path);
            if (!NormalizedStringEquals(expectedImage.AltText, actualImage.AltText) ||
                !NormalizedStringEquals(expectedImage.SourcePath, actualImage.SourcePath) ||
                !NormalizedStringEquals(expectedImage.Hyperlink, actualImage.Hyperlink) ||
                !NormalizedStringEquals(expectedImage.OcrText, actualImage.OcrText) ||
                !ExpectedNullableEquals(expectedImage.OcrLanguageId, actualImage.OcrLanguageId) ||
                !ExpectedNullableEquals(expectedImage.DisplayedPageNumber, actualImage.DisplayedPageNumber) ||
                !ExpectedNullableEquals(expectedImage.IsBackground, actualImage.IsBackground) ||
                !ExpectedNullableEquals(expectedImage.SizeSetByUser, actualImage.SizeSetByUser) ||
                !ExpectedNullableEquals(expectedImage.UploadState, actualImage.UploadState) ||
                !FloatEquals(expectedImage.WidthHalfInches, actualImage.WidthHalfInches) ||
                !FloatEquals(expectedImage.HeightHalfInches, actualImage.HeightHalfInches)) {
                Fail(path + " image metadata");
            }
            return;
        }
        if (expected is OneNoteEmbeddedFile expectedFile && actual is OneNoteEmbeddedFile actualFile) {
            ValidateBinary(expectedFile, actualFile, path);
            if (!NormalizedStringEquals(expectedFile.SourcePath, actualFile.SourcePath)) Fail(path + " source path");
            return;
        }
        if (expected is OneNoteMedia expectedMedia && actual is OneNoteMedia actualMedia) {
            ValidateBinary(expectedMedia, actualMedia, path);
            if (expectedMedia.RecordingKind != actualMedia.RecordingKind ||
                !ExpectedNullableEquals(expectedMedia.RecordingId, actualMedia.RecordingId) ||
                !DurationEquals(expectedMedia.Duration, actualMedia.Duration) ||
                !NormalizedStringEquals(expectedMedia.SourcePath, actualMedia.SourcePath)) {
                Fail(path + " media metadata");
            }
            return;
        }
        if (expected is OneNoteInk expectedInk && actual is OneNoteInk actualInk) {
            ValidateBinary(expectedInk, actualInk, path);
            ValidateInk(expectedInk, actualInk, path);
            return;
        }
        if (expected is OneNoteMath expectedMath && actual is OneNoteMath actualMath) {
            OfficeIMO.Drawing.OfficeMathExpression expectedExpression = expectedMath.GetExpression();
            OfficeIMO.Drawing.OfficeMathExpression actualExpression = actualMath.GetExpression();
            if (!OneNoteMathNativeCodec.SameNativeStructure(expectedExpression, actualExpression)) Fail(path + " math expression");
            ValidatePayload(expectedMath.RawBytes, actualMath.RawBytes, path + " math payload");
            return;
        }

        if (expected is OneNoteBinaryElement expectedBinary && actual is OneNoteBinaryElement actualBinary) {
            ValidateBinary(expectedBinary, actualBinary, path);
        }
    }

    private static void ValidateParagraph(OneNoteParagraph expected, OneNoteParagraph actual, string path) {
        int expectedRunCount = Math.Max(1, expected.Runs.Count);
        if (expectedRunCount != actual.Runs.Count) Fail(path + " run count");
        for (int index = 0; index < expectedRunCount; index++) {
            OneNoteTextRun? expectedRun = expected.Runs.Count == 0 ? null : expected.Runs[index];
            OneNoteTextRun actualRun = actual.Runs[index];
            if (!string.Equals(expectedRun?.Text ?? string.Empty, actualRun.Text, StringComparison.Ordinal) ||
                !NormalizedStringEquals(expectedRun?.Hyperlink, actualRun.Hyperlink) ||
                (expectedRun?.HyperlinkProtected ?? false) != actualRun.HyperlinkProtected) {
                Fail(path + "/run[" + index + "]");
            }
            if (!OneNoteMathNativeCodec.SameNativeStructure(expectedRun?.MathExpression, actualRun.MathExpression)) {
                Fail(path + "/run[" + index + "] math expression");
            }
            if (expectedRun != null) ValidateTextStyle(expectedRun.Style, actualRun.Style, path + "/run[" + index + "] style");
        }
        ValidateList(expected.List, actual.List, path + " list");
        ValidateParagraphStyle(expected.Style, actual.Style, path + " paragraph style");
        ValidateElementList(expected.ChildList, actual.ChildList, path + "/children");
    }

    private static void ValidateList(OneNoteListFormat? expected, OneNoteListFormat? actual, string path) {
        if (expected == null || actual == null) {
            if (expected != null || actual != null) Fail(path);
            return;
        }

        uint? expectedFormat = expected.Ordered ? expected.Format ?? 0U : null;
        bool expectedRestart = expected.Restart || expected.DisplayIndex.HasValue;
        int? expectedDisplayIndex = expectedRestart ? Math.Max(1, expected.DisplayIndex ?? 1) : (int?)null;
        if (expected.Ordered != actual.Ordered ||
            expectedFormat != actual.Format ||
            expected.Level != actual.Level ||
            expectedRestart != actual.Restart ||
            expectedDisplayIndex != actual.DisplayIndex ||
            !NormalizedStringEquals(expected.FontFamily, actual.FontFamily)) {
            Fail(path);
        }
    }

    private static void ValidateTable(OneNoteTable expected, OneNoteTable actual, string path) {
        if (expected.BordersVisible != actual.BordersVisible || expected.ColumnWidthsHalfInches.Count != actual.ColumnWidthsHalfInches.Count) {
            Fail(path + " table metadata");
        }
        for (int index = 0; index < expected.ColumnWidthsHalfInches.Count; index++) {
            if (!FloatEquals(expected.ColumnWidthsHalfInches[index], actual.ColumnWidthsHalfInches[index])) Fail(path + "/column[" + index + "]");
        }
        if (expected.Rows.Count != actual.Rows.Count) Fail(path + " row count");
        for (int rowIndex = 0; rowIndex < expected.Rows.Count; rowIndex++) {
            OneNoteTableRow expectedRow = expected.Rows[rowIndex];
            OneNoteTableRow actualRow = actual.Rows[rowIndex];
            if (expectedRow.Cells.Count != actualRow.Cells.Count) Fail(path + "/row[" + rowIndex + "] cell count");
            for (int cellIndex = 0; cellIndex < expectedRow.Cells.Count; cellIndex++) {
                OneNoteTableCell expectedCell = expectedRow.Cells[cellIndex];
                OneNoteTableCell actualCell = actualRow.Cells[cellIndex];
                if (Opaque(expectedCell.ShadingColor) != actualCell.ShadingColor) {
                    Fail(path + "/row[" + rowIndex + "]/cell[" + cellIndex + "] shading");
                }
                ValidateElementList(
                    expectedCell.ContentList,
                    actualCell.ContentList,
                    path + "/row[" + rowIndex + "]/cell[" + cellIndex + "]");
            }
        }
    }

    private static void ValidateBinary(OneNoteBinaryElement expected, OneNoteBinaryElement actual, string path) {
        if (!NormalizedStringEquals(expected.FileName, actual.FileName)) Fail(path + " file name");
        ValidatePayload(expected.Bytes, actual.Bytes, path + " payload");
    }

    private static bool DurationEquals(TimeSpan? expected, TimeSpan? actual) {
        if (!expected.HasValue || !actual.HasValue) return expected.HasValue == actual.HasValue;
        return Math.Abs((expected.Value - actual.Value).TotalMilliseconds) <= 0.500001D;
    }

    private static void ValidateInk(OneNoteInk expected, OneNoteInk actual, string path) {
        if (expected.Strokes.Count != actual.Strokes.Count) Fail(path + " stroke count");
        for (int strokeIndex = 0; strokeIndex < expected.Strokes.Count; strokeIndex++) {
            OfficeInkStroke expectedStroke = expected.Strokes[strokeIndex];
            OfficeInkStroke actualStroke = actual.Strokes[strokeIndex];
            if (expectedStroke.Points.Count != actualStroke.Points.Count) Fail(path + "/stroke[" + strokeIndex + "] point count");

            OfficeTransform transform = expectedStroke.Transform ?? OfficeTransform.Identity;
            (double transformedTipWidth, double transformedTipHeight) = expectedStroke.TransformedTipDimensions;
            double expectedOpacity = OfficeInkRenderer.GetEffectiveOpacity(expectedStroke);
            double actualOpacity = OfficeInkRenderer.GetEffectiveOpacity(actualStroke);
            if (expectedStroke.Color.R != actualStroke.Color.R ||
                expectedStroke.Color.G != actualStroke.Color.G ||
                expectedStroke.Color.B != actualStroke.Color.B ||
                !InkFloatEquals(transformedTipWidth, actualStroke.Width) ||
                !InkFloatEquals(transformedTipHeight, actualStroke.Height) ||
                Math.Abs(expectedOpacity - actualOpacity) > 1D / byte.MaxValue + 0.000001D ||
                expectedStroke.TipShape != actualStroke.TipShape ||
                expectedStroke.Bias != actualStroke.Bias ||
                expectedStroke.FitToCurve != actualStroke.FitToCurve ||
                expectedStroke.IgnorePressure != actualStroke.IgnorePressure ||
                !ExpectedNullableEquals(expectedStroke.LanguageId, actualStroke.LanguageId)) {
                Fail(path + "/stroke[" + strokeIndex + "] style");
            }

            bool hasPressure = expectedStroke.Points.Any(point => point.Pressure.HasValue);
            for (int pointIndex = 0; pointIndex < expectedStroke.Points.Count; pointIndex++) {
                OfficeInkPoint expectedPoint = expectedStroke.Points[pointIndex].Transform(transform);
                OfficeInkPoint actualPoint = actualStroke.Points[pointIndex];
                double expectedX = OneNoteInkCodec.ToNativeCoordinate(expectedPoint.X) / OneNoteInkCodec.NativeUnitsPerHalfInch;
                double expectedY = OneNoteInkCodec.ToNativeCoordinate(expectedPoint.Y) / OneNoteInkCodec.NativeUnitsPerHalfInch;
                double? expectedPressure = hasPressure
                    ? Math.Round(Math.Max(0D, Math.Min(1D, expectedPoint.Pressure ?? 1D)) * 32767D) / 32767D
                    : (double?)null;
                if (!InkFloatEquals(expectedX, actualPoint.X) ||
                    !InkFloatEquals(expectedY, actualPoint.Y) ||
                    !InkFloatEquals(expectedPressure, actualPoint.Pressure)) {
                    Fail(path + "/stroke[" + strokeIndex + "]/point[" + pointIndex + "]");
                }
            }

            IReadOnlyList<string> expectedAlternatives = NormalizedRecognitionAlternatives(expectedStroke);
            if (!string.Equals(expectedAlternatives.FirstOrDefault(), actualStroke.RecognizedText, StringComparison.Ordinal) ||
                !expectedAlternatives.SequenceEqual(actualStroke.RecognitionAlternatives)) {
                Fail(path + "/stroke[" + strokeIndex + "] recognition");
            }
        }
    }

    private static IReadOnlyList<string> NormalizedRecognitionAlternatives(OfficeInkStroke stroke) {
        var result = new List<string>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        if (!string.IsNullOrWhiteSpace(stroke.RecognizedText) && seen.Add(stroke.RecognizedText!)) result.Add(stroke.RecognizedText!);
        foreach (string alternative in stroke.RecognitionAlternatives) {
            if (!string.IsNullOrWhiteSpace(alternative) && seen.Add(alternative)) result.Add(alternative);
        }
        return result;
    }

    private static bool InkFloatEquals(double? expected, double? actual) {
        if (!expected.HasValue || !actual.HasValue) return expected.HasValue == actual.HasValue;
        return Math.Abs(expected.Value - actual.Value) <= 0.00001D;
    }

    private static void ValidatePayload(OneNoteBinaryPayload? expected, OneNoteBinaryPayload? actual, string path) {
        if ((expected == null) != (actual == null)) Fail(path + " resolution");
        if (expected?.Length.HasValue == true && expected.Length != actual?.Length) Fail(path + " length");
    }

    private static void ValidateLayout(OneNoteLayout? expected, OneNoteLayout? actual, string path) {
        if (!FloatEquals(expected?.XHalfInches, actual?.XHalfInches) ||
            !FloatEquals(expected?.YHalfInches, actual?.YHalfInches) ||
            !FloatEquals(expected?.WidthHalfInches, actual?.WidthHalfInches) ||
            !FloatEquals(expected?.HeightHalfInches, actual?.HeightHalfInches) ||
            !ExpectedNullableEquals(expected?.Tight, actual?.Tight) ||
            !ExpectedNullableEquals(expected?.RightToLeft, actual?.RightToLeft) ||
            !FloatEquals(expected?.MinimumWidthHalfInches, actual?.MinimumWidthHalfInches) ||
            !ExpectedNullableEquals(expected?.AlignmentInParent, actual?.AlignmentInParent) ||
            !ExpectedNullableEquals(expected?.AlignmentSelf, actual?.AlignmentSelf) ||
            !ExpectedNullableEquals(expected?.CollisionPriority, actual?.CollisionPriority) ||
            !ExpectedNullableEquals(expected?.TightAlignment, actual?.TightAlignment)) {
            Fail(path);
        }
    }

    private static void ValidateTextStyle(OneNoteTextStyle expected, OneNoteTextStyle actual, string path) {
        double? expectedFontSize = expected.FontSizePoints.HasValue
            ? Math.Round(expected.FontSizePoints.Value * 2, MidpointRounding.AwayFromZero) / 2.0
            : (double?)null;
        if (!NormalizedStringEquals(expected.FontFamily, actual.FontFamily) ||
            !ExpectedNullableEquals(expectedFontSize, actual.FontSizePoints) ||
            !ExpectedNullableEquals(Opaque(expected.Color), actual.Color) ||
            !ExpectedNullableEquals(Opaque(expected.HighlightColor), actual.HighlightColor) ||
            !ExpectedNullableEquals(expected.Bold, actual.Bold) ||
            !ExpectedNullableEquals(expected.Italic, actual.Italic) ||
            !ExpectedNullableEquals(expected.Underline, actual.Underline) ||
            !ExpectedNullableEquals(expected.Strikethrough, actual.Strikethrough) ||
            !ExpectedNullableEquals(expected.Superscript, actual.Superscript) ||
            !ExpectedNullableEquals(expected.Subscript, actual.Subscript) ||
            !ExpectedNullableEquals(expected.LanguageId, actual.LanguageId) ||
            !ExpectedNullableEquals(expected.IsMath, actual.IsMath)) {
            Fail(path);
        }
    }

    private static void ValidateParagraphStyle(OneNoteParagraphStyle expected, OneNoteParagraphStyle actual, string path) {
        if (!NormalizedStringEquals(expected.StyleId, actual.StyleId) ||
            !ExpectedNullableEquals(expected.Alignment, actual.Alignment) ||
            !FloatEquals(expected.SpaceBeforeHalfInches, actual.SpaceBeforeHalfInches) ||
            !FloatEquals(expected.SpaceAfterHalfInches, actual.SpaceAfterHalfInches) ||
            !FloatEquals(expected.ExactLineSpacingHalfInches, actual.ExactLineSpacingHalfInches)) {
            Fail(path);
        }
    }

    private static bool FloatEquals(double expected, double actual) => (double)(float)expected == actual;

    private static bool FloatEquals(double? expected, double? actual) =>
        !expected.HasValue ? !actual.HasValue : actual.HasValue && FloatEquals(expected.Value, actual.Value);

    // Native colors carry no alpha channel; serialization stores the RGB components only.
    private static OfficeColor? Opaque(OfficeColor? color) => color.HasValue ? OfficeColor.FromRgb(color.Value.R, color.Value.G, color.Value.B) : null;

    private static bool ExpectedNullableEquals<T>(T? expected, T? actual) where T : struct =>
        !expected.HasValue || expected.Equals(actual);

    private static bool NormalizedStringEquals(string? expected, string? actual) =>
        string.Equals(NormalizeString(expected), NormalizeString(actual), StringComparison.Ordinal);

    private static string? NormalizeString(string? value) => string.IsNullOrWhiteSpace(value) ? null : value;

    private static void Fail(string boundary) => throw new OneNoteFormatException(
        "ONENOTE_WRITE_ROUNDTRIP_SEMANTICS",
        "The generated OneNote section changed validated public-model semantics at " + boundary + ".");

    private enum PageRole {
        Current,
        Conflict,
        Version
    }
}
