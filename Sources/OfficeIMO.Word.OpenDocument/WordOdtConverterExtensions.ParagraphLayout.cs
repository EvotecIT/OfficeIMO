using System.Globalization;
using OfficeIMO.OpenDocument;
using OfficeIMO.Word;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    private static void ApplyWordParagraphFormatting(WordParagraphInfo source, OdfStyle style) {
        if (source.Alignment != null && TryMapWordAlignment(source, out string alignment)) {
            style.TextAlign = alignment;
        }
        if (source.IndentStart.HasValue) style.IndentStart = source.IndentStart.Value;
        if (source.IndentEnd.HasValue) style.IndentEnd = source.IndentEnd.Value;
        if (source.FirstLineIndent.HasValue) style.FirstLineIndent = source.FirstLineIndent.Value;
        else if (source.HangingIndent.HasValue) style.FirstLineIndent = global::OfficeIMO.OfficeLength.Points(-source.HangingIndent.Value.ToPoints());
        if (source.SpaceAbove.HasValue) style.SpacingBefore = source.SpaceAbove.Value;
        if (source.SpaceBelow.HasValue) style.SpacingAfter = source.SpaceBelow.Value;
        if (source.IsRightToLeft) style.WritingMode = "rl-tb";
        if (TryMapWordLineSpacing(source, out OfficeLineSpacing lineSpacing)) style.LineSpacing = lineSpacing;
        if (OdfColor.TryParse(source.ParagraphFillColor?.ToRgbHex(), out OdfColor background)) style.BackgroundColor = (OfficeColor)background;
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
        target.RightToLeft = source.RightToLeft;
        if (source.IndentStartValue.HasValue) {
            if (source.IndentStartValue.Value.TryToPoints(out double points)) target.IndentStart = global::OfficeIMO.OfficeLength.Points(points); else unsupported++;
        }
        if (source.IndentEndValue.HasValue) {
            if (source.IndentEndValue.Value.TryToPoints(out double points)) target.IndentEnd = global::OfficeIMO.OfficeLength.Points(points); else unsupported++;
        }
        if (source.FirstLineIndentValue.HasValue) {
            if (source.FirstLineIndentValue.Value.TryToPoints(out double points)) target.FirstLineIndent = global::OfficeIMO.OfficeLength.Points(points); else unsupported++;
        }
        if (source.SpacingBeforeValue.HasValue) {
            if (source.SpacingBeforeValue.Value.TryToPoints(out double points)) target.SpacingBefore = global::OfficeIMO.OfficeLength.Points(points); else unsupported++;
        }
        if (source.SpacingAfterValue.HasValue) {
            if (source.SpacingAfterValue.Value.TryToPoints(out double points)) target.SpacingAfter = global::OfficeIMO.OfficeLength.Points(points); else unsupported++;
        }
        unsupported += ApplyOdtLineSpacing(source.LineSpacing, target);
        if (source.BackgroundColor.HasValue) target.ShadingFillValue = source.BackgroundColor.Value.ToString();
        return unsupported;
    }

    private static int ApplyOdtLineSpacing(OfficeLineSpacing? lineSpacing, WordParagraph target) {
        if (lineSpacing is not OfficeLineSpacing spacing) return 0;
        switch (spacing.Rule) {
            case OfficeLineSpacingRule.Multiple:
                double multiple = spacing.MultipleValue!.Value;
                if (multiple <= 0D || multiple > int.MaxValue / 240D) return 1;
                target.LineSpacing = OfficeLineSpacing.Multiple(multiple);
                return 0;
            case var _ when !TryPoints(spacing.Height!.Value, out _):
                return 1;
            case OfficeLineSpacingRule.Exact:
                target.LineSpacing = OfficeLineSpacing.Exact(spacing.Height!.Value);
                return 0;
            default:
                target.LineSpacing = OfficeLineSpacing.AtLeast(spacing.Height!.Value);
                return 0;
        }
    }

    private static bool TryMapWordLineSpacing(WordParagraphInfo source, out OfficeLineSpacing lineSpacing) {
        lineSpacing = default;
        if (source.LineSpacing is not OfficeLineSpacing spacing) return false;
        if (spacing.MultipleValue is double multiple) {
            lineSpacing = OfficeLineSpacing.Multiple(multiple);
            return true;
        }
        if (spacing.Height.HasValue) {
            lineSpacing = spacing.Rule == OfficeLineSpacingRule.AtLeast
                ? OfficeLineSpacing.AtLeast(spacing.Height.Value)
                : OfficeLineSpacing.Exact(spacing.Height.Value);
            return true;
        }
        return false;
    }
}
