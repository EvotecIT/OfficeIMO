using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // Prepare the same contextual casing and first-letter fragment used by final
    // inline layout before whitespace normalization or intrinsic measurement.
    // Paragraph markers carry the originating box; inline descendants retain it.
    private IReadOnlyList<IntrinsicTextRun> PrepareIntrinsicFirstLetterRuns(IReadOnlyList<IntrinsicTextRun> rawRuns) {
        if (rawRuns.Count == 0) return rawRuns;
        List<HtmlInlineRun>? transformRuns = null;
        if (rawRuns.Any(static run => run.TextTransformPending
            && !run.IsParagraphStart && !run.IsForcedBreak && !run.IsReplaced
            && (!string.Equals(run.Style.TextTransform, "none", StringComparison.OrdinalIgnoreCase)
                || run.Style.ApproximateSmallCaps))) {
            transformRuns = new List<HtmlInlineRun>(rawRuns.Count);
            foreach (IntrinsicTextRun run in rawRuns) {
                transformRuns.Add(new HtmlInlineRun(run.Text, run.Style, null, "intrinsic-text",
                    textTransformPending: run.TextTransformPending && !run.IsParagraphStart && !run.IsForcedBreak && !run.IsReplaced) {
                    IsInlineStrutMarker = run.IsInlineInset
                });
            }
            ApplyPendingInlineTextTransforms(transformRuns, retainSuppressedText: true, intrinsic: true);
        }

        var prepared = new List<IntrinsicTextRun>(rawRuns.Count);
        IElement? firstLetterOwner = null;
        double firstLetterWidth = 0D;
        HtmlRenderBoxStyle? paragraphStyle = null;
        for (int index = 0; index < rawRuns.Count; index++) {
            IntrinsicTextRun run = rawRuns[index];
            if (run.IsParagraphStart) {
                firstLetterWidth = run.FirstLetterContainingWidth;
                paragraphStyle = run.Style;
                firstLetterOwner = run.FirstLetterOwner != null
                    && TryResolveFirstLetterStyle(run.FirstLetterOwner, firstLetterWidth, run.Style, out _)
                    ? run.FirstLetterOwner
                    : null;
                prepared.Add(run);
                continue;
            }
            // The first letter is still the first one after a float.
            if (run.IsInlineInset || run.IsFloat) {
                prepared.Add(run);
                continue;
            }
            if (run.IsForcedBreak || run.IsReplaced) {
                firstLetterOwner = null;
                prepared.Add(run);
                continue;
            }

            string text = transformRuns != null ? transformRuns[index].Text : run.Text;
            // Font small caps select their features on the transformed run's style.
            HtmlRenderBoxStyle textStyle = transformRuns != null ? transformRuns[index].Style : run.Style;
            bool firstLineBlocked = false;
            if (firstLetterOwner == null
                || !TryFindFirstLetterBounds(text, run.Style.PreserveWhitespace, out int start, out int end,
                    out firstLineBlocked)) {
                if (firstLineBlocked) firstLetterOwner = null;
                prepared.Add(new IntrinsicTextRun(text, textStyle, textTransformPending: false));
                continue;
            }
            // Intrinsic runs keep their full size for synthesized small caps, but the letter paints from the reduced one.
            HtmlRenderBoxStyle letterText = ReferenceEquals(textStyle, run.Style) && run.TextTransformPending && run.Style.ApproximateSmallCaps
                && start < run.Text.Length && OfficeOpenTypeSmallCaps.IsSmallCapital(run.Text[start], IsAllSmallCaps(run.Style))
                ? CreateSyntheticSmallCapsStyle(run.Style)
                : textStyle;
            if (TryResolveFirstLetterStyle(firstLetterOwner, firstLetterWidth,
                    ResolveFirstLetterParentStyle(firstLetterOwner, firstLetterWidth, paragraphStyle ?? run.Style, letterText),
                    out HtmlRenderBoxStyle letterStyle)) {
                if (start > 0) prepared.Add(new IntrinsicTextRun(text.Substring(0, start), textStyle, textTransformPending: false));
                string firstLetter = text.Substring(start, end - start);
                if (IsFloatedFirstLetter(letterStyle)) {
                    double letterWidth = ResolveFirstLetterFloatWidth(firstLetter, letterStyle, firstLetterWidth);
                    prepared.Add(IntrinsicTextRun.Float(letterWidth, letterWidth, letterStyle));
                } else {
                    prepared.Add(new IntrinsicTextRun(firstLetter, letterStyle, textTransformPending: false));
                }
                if (end < text.Length) prepared.Add(new IntrinsicTextRun(text.Substring(end), textStyle, textTransformPending: false));
            } else {
                prepared.Add(new IntrinsicTextRun(text, textStyle, textTransformPending: false));
            }
            // A genuine zero-font first letter still owns selection. Do not style
            // a later visible descendant when this fragment remains suppressed.
            firstLetterOwner = null;
        }
        return prepared;
    }
}
