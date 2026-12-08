using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static class PdfTextDirectionAnalysis {
    internal static T[] RestoreLogicalFragmentOrder<T>(IReadOnlyList<T> visualFragments,
        Func<T, string> getText, PdfReadingDirection direction, System.Threading.CancellationToken token = default) {
        if (direction != PdfReadingDirection.RightToLeft && !HasRightToLeftFragment(visualFragments, getText, token)) {
            // A left-to-right base with no right-to-left fragment resolves every fragment left to right,
            // which keeps the visual order; skip the bidi resolution and its buffers.
            var ordered = new T[visualFragments.Count];
            for (int index = 0; index < ordered.Length; index++) ordered[index] = visualFragments[index];
            return ordered;
        }
        return OfficeBidiTextResolver.RestoreLogicalFragmentOrder(visualFragments, getText,
            direction == PdfReadingDirection.RightToLeft ? OfficeTextDirection.RightToLeft : OfficeTextDirection.LeftToRight, token);
    }

    internal static bool HasRightToLeftFragment<T>(IReadOnlyList<T> fragments, Func<T, string> getText,
        System.Threading.CancellationToken token) {
        for (int index = 0; index < fragments.Count; index++) {
            if ((index & 255) == 0) token.ThrowIfCancellationRequested();
            string text = getText(fragments[index]);
            if (text is "\u061C" or "\u200F" ||
                OfficeTextElements.ResolveBaseDirection(text) == OfficeTextDirection.RightToLeft) return true;
        }
        return false;
    }

    internal static PdfReadingDirection Resolve(
        PdfReadingDirection requested,
        IEnumerable<string> textInSourceOrder) {
        if (requested != PdfReadingDirection.Auto) return requested;
        foreach (string text in textInSourceOrder) {
            OfficeTextDirection direction = OfficeTextElements.ResolveBaseDirection(text);
            if (direction == OfficeTextDirection.RightToLeft) return PdfReadingDirection.RightToLeft;
            if (direction == OfficeTextDirection.LeftToRight) return PdfReadingDirection.LeftToRight;
        }
        return PdfReadingDirection.LeftToRight;
    }

    /// <summary>
    /// Resolves the direction of the first strongly directional span in source order
    /// (content order, then paint order, then list position) without sorting the spans.
    /// </summary>
    internal static PdfReadingDirection ResolveInSourceOrder(
        PdfReadingDirection requested,
        IReadOnlyList<PdfTextSpan> spans) {
        if (requested != PdfReadingDirection.Auto) return requested;
        PdfTextSpan? first = null;
        OfficeTextDirection firstDirection = OfficeTextDirection.Auto;
        FindFirstStrongInSourceOrder(spans, ref first, ref firstDirection);
        return ToReadingDirection(firstDirection);
    }

    /// <summary>
    /// <see cref="ResolveInSourceOrder(PdfReadingDirection, IReadOnlyList{PdfTextSpan})"/> for the spans of several
    /// lists read one after another, without joining them.
    /// </summary>
    internal static PdfReadingDirection ResolveInSourceOrder<TSource>(IReadOnlyList<TSource> sources,
        Func<TSource, IReadOnlyList<PdfTextSpan>> spans) {
        PdfTextSpan? first = null;
        OfficeTextDirection firstDirection = OfficeTextDirection.Auto;
        for (int index = 0; index < sources.Count; index++) {
            FindFirstStrongInSourceOrder(spans(sources[index]), ref first, ref firstDirection);
        }
        return ToReadingDirection(firstDirection);
    }

    private static void FindFirstStrongInSourceOrder(IReadOnlyList<PdfTextSpan> spans,
        ref PdfTextSpan? first, ref OfficeTextDirection firstDirection) {
        for (int index = 0; index < spans.Count; index++) {
            PdfTextSpan span = spans[index];
            if (first != null && CompareSourceOrder(span, first) >= 0) continue;
            OfficeTextDirection direction = OfficeTextElements.ResolveBaseDirection(span.Text);
            if (direction is not (OfficeTextDirection.RightToLeft or OfficeTextDirection.LeftToRight)) continue;
            first = span;
            firstDirection = direction;
        }
    }

    private static PdfReadingDirection ToReadingDirection(OfficeTextDirection direction) =>
        direction == OfficeTextDirection.RightToLeft
            ? PdfReadingDirection.RightToLeft
            : PdfReadingDirection.LeftToRight;

    /// <summary>Orders spans by content order key (missing keys first), then paint order.</summary>
    internal static int CompareSourceOrder(PdfTextSpan left, PdfTextSpan right) {
        int key = Comparer<PdfContentOrderKey?>.Default.Compare(left.ContentOrderKey, right.ContentOrderKey);
        return key != 0 ? key : left.PaintOrder.CompareTo(right.PaintOrder);
    }

    internal static string RestoreLogicalOrderFromGlyphPaintSequence(
        string text,
        bool glyphSequenceProgressesLeftToRight) {
        if (!glyphSequenceProgressesLeftToRight || text.Length < 2) return text;
        // The first element is never interior, so a run can reverse only when it starts right-to-left.
        int firstScalar = char.IsSurrogatePair(text, 0) ? char.ConvertToUtf32(text, 0) : text[0];
        if (OfficeUnicodeTextData.GetBidiClass(firstScalar) is not (OfficeBidiClass.R or OfficeBidiClass.AL)) return text;

        IReadOnlyList<string> elements = OfficeTextElements.Split(text);
        if (elements.Count < 2) return text;
        // Right-to-left words separated by spaces or punctuation reverse as a whole. Left-to-right
        // letters and digits, and neutrals at either edge (which may belong to the surrounding
        // context), make the logical order ambiguous, so such runs are left unchanged.
        for (int index = 0; index < elements.Count; index++) {
            string element = elements[index];
            if (element.Length == 0) return text;
            int scalar = char.IsSurrogatePair(element, 0) ? char.ConvertToUtf32(element, 0) : element[0];
            OfficeBidiClass bidiClass = OfficeUnicodeTextData.GetBidiClass(scalar);
            if (bidiClass is OfficeBidiClass.R or OfficeBidiClass.AL) continue;
            bool interior = index > 0 && index < elements.Count - 1;
            if (!interior || bidiClass is not (OfficeBidiClass.WS or OfficeBidiClass.CS or OfficeBidiClass.ON or OfficeBidiClass.ES or OfficeBidiClass.ET or OfficeBidiClass.NSM or OfficeBidiClass.BN)) return text;
        }

        return string.Concat(elements.Reverse());
    }
}
