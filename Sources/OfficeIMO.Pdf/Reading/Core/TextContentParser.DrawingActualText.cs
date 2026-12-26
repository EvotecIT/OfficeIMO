namespace OfficeIMO.Pdf;

internal static partial class TextContentParser {
    /// <summary>A range of paint operations, ordered with the paint interpreted from the same stream.</summary>
    internal abstract class DrawingScope {
        protected DrawingScope(PdfContentOrderKey start, PdfContentOrderKey end) {
            Start = start; End = end;
        }

        internal PdfContentOrderKey Start { get; }
        internal PdfContentOrderKey End { get; }
    }

    /// <summary>A locally closed replacement scope.</summary>
    internal sealed class DrawingActualTextScope : DrawingScope {
        internal DrawingActualTextScope(MarkedContentState owner, string text, PdfContentOrderKey start,
            PdfContentOrderKey end) : base(start, end) {
            Owner = owner; Text = text;
        }

        internal MarkedContentState Owner { get; }
        internal string Text { get; }
    }

    /// <summary>
    /// The paint clipped by the glyphs a text object added to the clipping path: everything between its ET
    /// operator and the restore, or the end of the stream, that drops the clip.
    /// </summary>
    internal sealed class DrawingTextClipScope : DrawingScope {
        internal DrawingTextClipScope(PdfContentOrderKey textObject, PdfPageClipPath textFrames,
            PdfContentOrderKey start, PdfContentOrderKey end) : base(start, end) {
            TextObject = textObject; TextFrames = textFrames;
        }

        /// <summary>The BT operator of the clipping text object, which its spans carry too.</summary>
        internal PdfContentOrderKey TextObject { get; }

        /// <summary>The frames of the clipping runs, used when their glyph outlines are unavailable.</summary>
        internal PdfPageClipPath TextFrames { get; }

        /// <summary>Whether the text object has a glyph that is not drawn because no font names it.</summary>
        internal bool HasUnnamedGlyph { get; set; }
    }

    internal sealed partial class MarkedContentState {

        internal bool HasVisibleDrawingText => _layout?.HasVisibleDrawingText ?? false;
        internal double DrawingAnchorX => _layout?.DrawingAnchorX ?? 0D;
        internal double DrawingAnchorY => _layout?.DrawingAnchorY ?? 0D;

        /// <summary>Shares one decoded replacement and charge between logical emission and drawing metadata.</summary>
        internal string ReadAndChargeActualText(TextOutputBudget budget) {
            L._decodedActualText ??= DecodeActualText(budget);
            if (!L._actualTextCharged) {
                budget.ChargeActualText(L._decodedActualText.Length);
                L._actualTextCharged = true;
            }
            return L._decodedActualText;
        }

        internal void BeginDrawingScope(PdfContentOrderKey? start, MarkedContentState? parent,
            bool hidden, double anchorX, double anchorY) {
            L._drawingStart = start; L._drawingParent = parent;
            L._drawingHidden = hidden || parent?.L._drawingHidden == true;
            L.DrawingAnchorX = anchorX; L.DrawingAnchorY = anchorY;
        }

        internal void ObserveDrawingPaint() {
            for (MarkedContentState? owner = this; owner != null; owner = owner.L._drawingParent)
                owner.L._hasDrawingPaint = true;
        }

        internal void ObserveDrawingText(bool visible, string paintedText, bool semanticAnchor, double x, double y) {
            bool rightToLeft = visible && PdfExternalTextShaper.ContainsRightToLeftCharacter(paintedText);
            // Only the innermost scope keeps the text, so nesting does not multiply it.
            if (visible && HasActualText) (L._drawingText ??= new System.Text.StringBuilder()).Append(paintedText);
            for (MarkedContentState? owner = this; owner != null; owner = owner.L._drawingParent) {
                owner.L.HasVisibleDrawingText |= visible;
                owner.L._hasRightToLeftDrawingText |= rightToLeft;
                if (semanticAnchor && !owner.L._hasDrawingAnchor) {
                    owner.L._hasDrawingAnchor = true;
                    owner.L.DrawingAnchorX = x; owner.L.DrawingAnchorY = y;
                }
            }
        }

        internal void CompleteDrawingScope(PdfContentOrderKey? end, TextOutputBudget budget,
            Action<DrawingScope>? completed) {
            if (_layout is null) return;
            if (completed == null || !HasActualText || L._drawingHidden || !(L._hasDrawingPaint || HasVisibleDrawingText) ||
                L._drawingStart == null || end == null) return;
            // Painted text describes itself unless its glyphs are not in reading order.
            if (HasVisibleDrawingText && !L._hasRightToLeftDrawingText) {
                string painted = L._drawingText?.ToString() ?? string.Empty;
                // The painted text is already charged and bounds this comparison; a longer replacement is not a reordering.
                if (_actualText!.Value.DecodeUpTo(painted.Length * 2) is not string source || !IsReordered(painted, source)) return;
            }
            string text = ReadAndChargeActualText(budget);
            // Every retained scope consumes at least one character of the operation's existing budget.
            if (text.Length > 0) completed(new DrawingActualTextScope(this, text, L._drawingStart, end));
        }

        // The same characters in another order. White space may be painted as a gap, and a replacement with other characters is not a reordering.
        private static bool IsReordered(string painted, string source) {
            int[] left = ReadScalars(painted), right = ReadScalars(source);
            if (left.Length != right.Length || left.SequenceEqual(right)) return false;
            Array.Sort(left);
            Array.Sort(right);
            return left.SequenceEqual(right);
        }

        private static int[] ReadScalars(string text) {
            var scalars = new List<int>(text.Length);
            for (int index = 0; index < text.Length; index++) {
                if (char.IsWhiteSpace(text[index])) continue;
                bool pair = index + 1 < text.Length && char.IsSurrogatePair(text[index], text[index + 1]);
                scalars.Add(pair ? char.ConvertToUtf32(text[index], text[++index]) : text[index]);
            }
            return scalars.ToArray();
        }
    }

    private static bool IsDrawingPaintOperator(string name) => name is
        "S" or "s" or "f" or "F" or "f*" or "B" or "B*" or "b" or "b*" or "Do" or "sh" or "BI";
}
