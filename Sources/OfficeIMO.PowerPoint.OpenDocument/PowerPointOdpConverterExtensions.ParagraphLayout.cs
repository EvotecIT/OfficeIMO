using System.Globalization;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    private static int ApplyOdpParagraphLayout(
        OdpParagraph source,
        PowerPointParagraph target,
        ref int unsupportedWritingModes,
        ref int approximatedParagraphAlignments) {
        int unsupportedMeasurements = 0;
        string? writingMode = source.WritingMode;
        if (string.Equals(writingMode, "rl", StringComparison.OrdinalIgnoreCase)
            || string.Equals(writingMode, "rl-tb", StringComparison.OrdinalIgnoreCase)) {
            target.RightToLeft = true;
        } else if (string.Equals(writingMode, "lr", StringComparison.OrdinalIgnoreCase)
            || string.Equals(writingMode, "lr-tb", StringComparison.OrdinalIgnoreCase)) {
            target.RightToLeft = false;
        } else if (!string.IsNullOrWhiteSpace(writingMode)) {
            unsupportedWritingModes++;
        }

        switch (source.Alignment) {
            case OfficeAlignment.Start:
                approximatedParagraphAlignments++;
                target.Alignment = source.RightToLeft
                    ? OfficeAlignment.Right
                    : OfficeAlignment.Left;
                break;
            case OfficeAlignment.End:
                approximatedParagraphAlignments++;
                target.Alignment = source.RightToLeft
                    ? OfficeAlignment.Left
                    : OfficeAlignment.Right;
                break;
            case OfficeAlignment.Left:
                target.Alignment = OfficeAlignment.Left;
                break;
            case OfficeAlignment.Center:
                target.Alignment = OfficeAlignment.Center;
                break;
            case OfficeAlignment.Right:
                target.Alignment = OfficeAlignment.Right;
                break;
            case OfficeAlignment.Justify:
                target.Alignment = OfficeAlignment.Justify;
                break;
            case OfficeAlignment.Distribute:
                target.Alignment = OfficeAlignment.Distribute;
                break;
        }

        if (source.LineSpacing is OfficeLineSpacing spacing) {
            if (spacing.Rule == OfficeLineSpacingRule.Multiple && spacing.MultipleValue > 0D) {
                target.LineSpacing = spacing;
            } else if (spacing.Rule == OfficeLineSpacingRule.Exact && spacing.Height is { } height && height.ToPoints() <= int.MaxValue / 100D) {
                target.LineSpacing = spacing;
            } else {
                unsupportedMeasurements++;
            }
        }
        return unsupportedMeasurements;
    }

    private static bool ApplyPowerPointParagraphLayout(PowerPointParagraph source, PowerPointEffectiveParagraphStyle layout, OdpParagraph target, double lineReduction) {
        bool approximatedAlignment = false;
        OdfStyle? style = null;
        if (source.RightToLeft == true) {
            style = target.EnsureStyle();
            style.WritingMode = "rl-tb";
        }
        string? alignment = null;
        switch (layout.Alignment) {
            case OfficeAlignment.Left:
                alignment = "left";
                break;
            case OfficeAlignment.Center:
                alignment = "center";
                break;
            case OfficeAlignment.Right:
                alignment = "right";
                break;
            case OfficeAlignment.Justify:
                alignment = "justify";
                break;
            case OfficeAlignment.Distribute:
                alignment = "justify";
                approximatedAlignment = true;
                break;
        }
        if (alignment != null) {
            style ??= target.EnsureStyle();
            style.TextAlign = alignment;
        }
        double multiple = Math.Round(Math.Max(0.01D, layout.LineHeightFactor / PowerPointEffectiveParagraphStyle.SingleLineFactor - lineReduction), 5);
        if (layout.ExactLineSpacingPoints is { } exact) {
            style ??= target.EnsureStyle();
            style.LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(exact));
        } else if (multiple != 1D || source.LineSpacingMultiple != null) {
            style ??= target.EnsureStyle();
            style.LineSpacing = OfficeLineSpacing.Multiple(multiple);
        }
        return approximatedAlignment;
    }
}
