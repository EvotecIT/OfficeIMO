using System.Globalization;
using OfficeIMO.OpenDocument;
using OfficeIMO.Word;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    private static void ApplyWordParagraphFormatting(WordParagraphInfo source, OdfStyle style) {
        if (source.Alignment != null && TryMapWordAlignment(source, out string alignment)) {
            style.TextAlign = alignment;
        }
        if (source.IndentStart.HasValue) style.MarginLeft = OdfLength.Points(source.IndentStart.Value.ToPoints());
        if (source.IndentEnd.HasValue) style.MarginRight = OdfLength.Points(source.IndentEnd.Value.ToPoints());
        if (source.FirstLineIndent.HasValue) style.TextIndent = OdfLength.Points(source.FirstLineIndent.Value.ToPoints());
        else if (source.HangingIndent.HasValue) style.TextIndent = OdfLength.Points(-source.HangingIndent.Value.ToPoints());
        if (source.SpaceAbove.HasValue) style.MarginTop = OdfLength.Points(source.SpaceAbove.Value.ToPoints());
        if (source.SpaceBelow.HasValue) style.MarginBottom = OdfLength.Points(source.SpaceBelow.Value.ToPoints());
        if (source.IsRightToLeft) style.WritingMode = "rl-tb";
        if (TryMapWordLineHeight(source, out OdfLength lineHeight)) style.LineHeight = lineHeight;
        if (OdfColor.TryParse(source.ParagraphFillColor?.ToRgbHex(), out OdfColor background)) style.BackgroundColor = background;
    }

    private static int ApplyOdtParagraphFormatting(OdtParagraph source, WordParagraph target) {
        int unsupported = 0;
        switch (source.Alignment) {
            case OfficeAlignment.Start: target.Alignment = OfficeAlignment.Start; break;
            case OfficeAlignment.Left: target.Alignment = OfficeAlignment.Left; break;
            case OfficeAlignment.Center: target.Alignment = OfficeAlignment.Center; break;
            case OfficeAlignment.Right: target.Alignment = OfficeAlignment.Right; break;
            case OfficeAlignment.End: target.Alignment = OfficeAlignment.End; break;
            case OfficeAlignment.Justify: target.Alignment = OfficeAlignment.Justify; break;
            case OfficeAlignment.Distribute: target.Alignment = OfficeAlignment.Distribute; break;
        }
        target.RightToLeft = source.IsRightToLeft;
        if (source.IndentStart.HasValue) {
            if (source.IndentStart.Value.TryToPoints(out double points)) target.IndentStart = global::OfficeIMO.OfficeLength.Points(points); else unsupported++;
        }
        if (source.IndentEnd.HasValue) {
            if (source.IndentEnd.Value.TryToPoints(out double points)) target.IndentEnd = global::OfficeIMO.OfficeLength.Points(points); else unsupported++;
        }
        if (source.FirstLineIndent.HasValue) {
            if (source.FirstLineIndent.Value.TryToPoints(out double points)) target.FirstLineIndent = global::OfficeIMO.OfficeLength.Points(points); else unsupported++;
        }
        if (source.SpaceAbove.HasValue) {
            if (source.SpaceAbove.Value.TryToPoints(out double points)) target.SpacingBefore = global::OfficeIMO.OfficeLength.Points(points); else unsupported++;
        }
        if (source.SpaceBelow.HasValue) {
            if (source.SpaceBelow.Value.TryToPoints(out double points)) target.SpacingAfter = global::OfficeIMO.OfficeLength.Points(points); else unsupported++;
        }
        unsupported += ApplyOdtLineHeight(source.LineHeight, target);
        if (source.BackgroundColor.HasValue) target.ShadingFillValue = source.BackgroundColor.Value.ToString();
        return unsupported;
    }

    private static int ApplyOdtLineHeight(OdfLength? lineHeight, WordParagraph target) {
        if (!lineHeight.HasValue) return 0;
        string lexical = lineHeight.Value.ToString();
        if (string.Equals(lexical, "normal", StringComparison.OrdinalIgnoreCase)) return 0;
        if (lexical.EndsWith("%", StringComparison.Ordinal)
            && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(lexical.Substring(0, lexical.Length - 1), NumberStyles.Float, CultureInfo.InvariantCulture, out double percentage)
            && percentage > 0D && percentage <= int.MaxValue * 100D / 240D) {
            target.LineSpacing = OfficeLineSpacing.Multiple(percentage / 100D);
            return 0;
        }
        if (lineHeight.Value.TryToPoints(out double points) && points >= 0D) {
            target.LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(points));
            return 0;
        }
        return 1;
    }

    private static bool TryMapWordLineHeight(WordParagraphInfo source, out OdfLength lineHeight) {
        lineHeight = default;
        if (source.LineSpacing is not OfficeLineSpacing spacing) return false;
        if (spacing.MultipleValue is double multiple) {
            lineHeight = OdfLength.Parse((multiple * 100D).ToString("0.###", CultureInfo.InvariantCulture) + "%");
            return true;
        }
        if (spacing.Rule == OfficeLineSpacingRule.Exact && spacing.Height.HasValue) {
            lineHeight = OdfLength.Points(spacing.Height.Value.ToPoints());
            return true;
        }
        return false;
    }
}
