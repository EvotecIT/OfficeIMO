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
                target.Alignment = source.IsRightToLeft
                    ? OfficeAlignment.Right
                    : OfficeAlignment.Left;
                break;
            case OfficeAlignment.End:
                approximatedParagraphAlignments++;
                target.Alignment = source.IsRightToLeft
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

        if (source.LineHeight.HasValue) {
            string lexical = source.LineHeight.Value.ToString();
            if (string.Equals(lexical, "normal", StringComparison.OrdinalIgnoreCase)) {
                // PowerPoint's absent line-spacing element carries the normal producer default.
            } else if (lexical.EndsWith("%", StringComparison.Ordinal)
                && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(lexical.Substring(0, lexical.Length - 1), NumberStyles.Float, CultureInfo.InvariantCulture, out double percentage)
                && percentage > 0D) {
                target.LineSpacing = OfficeLineSpacing.Multiple(percentage / 100D);
            } else if (source.LineHeight.Value.TryToPoints(out double points) && points >= 0D) {
                target.LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(points));
            } else {
                unsupportedMeasurements++;
            }
        }
        return unsupportedMeasurements;
    }

    private static bool ApplyPowerPointParagraphLayout(PowerPointParagraph source, OdpParagraph target) {
        bool approximatedAlignment = false;
        OdfStyle? style = null;
        if (source.RightToLeft == true) {
            style = target.EnsureStyle();
            style.WritingMode = "rl-tb";
        }
        string? alignment = null;
        switch (source.Alignment) {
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
        if (source.LineSpacingMultiple is { } multiple) {
            style ??= target.EnsureStyle();
            style.LineHeight = OdfLength.Parse(
                (multiple * 100D).ToString("0.###", CultureInfo.InvariantCulture) + "%");
        } else if (source.ExactLineSpacing is { } exact) {
            style ??= target.EnsureStyle();
            style.LineHeight = OdfLength.Points(exact.ToPoints());
        }
        return approximatedAlignment;
    }
}
