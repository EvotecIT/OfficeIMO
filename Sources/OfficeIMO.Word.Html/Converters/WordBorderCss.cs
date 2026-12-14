using System.Globalization;

namespace OfficeIMO.Word.Html {
    /// <summary>
    /// Maps Word border styles to CSS border styles and widths, and back.
    /// <para>
    /// Word's <c>w:sz</c> is the width of one line of a border. A compound border (double, triple,
    /// the thin-thick families and the 3-D bevels) occupies its lines plus the gaps between them,
    /// while a CSS border width is the whole border. Converting the declared width alone draws a
    /// Word double border as a single hairline, because browsers draw <c>double</c> as one line
    /// below 3px.
    /// </para>
    /// </summary>
    internal static class WordBorderCss {
        // Word's thin line and gap for the small-gap and large-gap families, and the 3-D bevel flank.
        private const double HairPoints = 0.75;
        private const double TwoPoints = 1.5;
        private const double BevelFlankThreshold = 3;

        /// <summary>The CSS border style closest to a Word border style token.</summary>
        internal static string ToCssStyle(string token) {
            switch (token) {
                case "dotted":
                    return "dotted";
                case "dashed":
                case "dashSmallGap":
                case "dotDash":
                case "dotDotDash":
                case "dashDotStroked":
                    return "dashed";
                case "double":
                case "triple":
                case "doubleWave":
                case "thinThickSmallGap":
                case "thickThinSmallGap":
                case "thinThickThinSmallGap":
                case "thinThickMediumGap":
                case "thickThinMediumGap":
                case "thinThickThinMediumGap":
                case "thinThickLargeGap":
                case "thickThinLargeGap":
                case "thinThickThinLargeGap":
                    return "double";
                case "threeDEngrave":
                    return "groove";
                case "threeDEmboss":
                    return "ridge";
                case "inset":
                    return "inset";
                case "outset":
                    return "outset";
                default:
                    return "solid";
            }
        }

        /// <summary>
        /// The whole width, in points, of a Word border whose lines are <paramref name="linePoints"/>
        /// wide: every line and gap of the compound stack.
        /// </summary>
        internal static double ToCssWidthPoints(string token, double linePoints) {
            switch (token) {
                case "double":
                case "doubleWave":
                    return linePoints * 3;
                case "triple":
                    return linePoints * 5;
                case "thinThickSmallGap":
                case "thickThinSmallGap":
                    return linePoints + HairPoints * 2;
                case "thinThickThinSmallGap":
                    return linePoints + HairPoints * 4;
                case "thinThickMediumGap":
                case "thickThinMediumGap":
                    return linePoints * 2;
                case "thinThickThinMediumGap":
                    return linePoints * 3;
                case "thinThickLargeGap":
                case "thickThinLargeGap":
                    return linePoints + HairPoints + TwoPoints;
                case "thinThickThinLargeGap":
                    return linePoints * 2 + HairPoints * 2 + TwoPoints;
                case "threeDEngrave":
                case "threeDEmboss":
                    return linePoints + 2 * BevelFlank(linePoints);
                default:
                    return linePoints;
            }
        }

        /// <summary>Formats a border width in points for CSS.</summary>
        internal static string FormatPoints(double points) =>
            points.ToString("0.###", CultureInfo.InvariantCulture) + "pt";

        /// <summary>Maps a CSS border style keyword to the Word border style it represents.</summary>
        internal static bool TryParseCssStyle(string value, out WordBorderStyle style) {
            switch (value.Trim().ToLowerInvariant()) {
                case "solid":
                    style = WordBorderStyle.Single;
                    return true;
                case "dotted":
                    style = WordBorderStyle.Dotted;
                    return true;
                case "dashed":
                    style = WordBorderStyle.Dashed;
                    return true;
                case "double":
                    style = WordBorderStyle.Double;
                    return true;
                case "groove":
                    style = WordBorderStyle.ThreeDEngrave;
                    return true;
                case "ridge":
                    style = WordBorderStyle.ThreeDEmboss;
                    return true;
                case "inset":
                    style = WordBorderStyle.Inset;
                    return true;
                case "outset":
                    style = WordBorderStyle.Outset;
                    return true;
                case "none":
                    style = WordBorderStyle.None;
                    return true;
                default:
                    style = WordBorderStyle.Single;
                    return false;
            }
        }

        /// <summary>
        /// The Word line width, in eighths of a point, of a border whose whole CSS width is
        /// <paramref name="cssEighths"/>: the inverse of <see cref="ToCssWidthPoints"/>.
        /// </summary>
        internal static uint ToLineEighths(WordBorderStyle style, uint cssEighths) {
            if (cssEighths == 0) {
                return 0;
            }

            double cssPoints = cssEighths / 8D;
            double linePoints;
            switch (style) {
                case WordBorderStyle.Double:
                    linePoints = cssPoints / 3;
                    break;
                case WordBorderStyle.ThreeDEngrave:
                case WordBorderStyle.ThreeDEmboss:
                    linePoints = cssPoints - 2 * HairPoints;
                    if (linePoints >= BevelFlankThreshold) {
                        // Whole widths from 4.5pt to 6pt have no bevel of their own: the thin flanks stop at a
                        // 2.875pt core (4.375pt) and the two-point flanks start at a 3pt core (6pt). Take the nearer
                        // one so a wider CSS border never gives a narrower Word line.
                        double thickCore = cssPoints - 2 * TwoPoints;
                        double thinTop = BevelFlankThreshold - 0.125 + 2 * HairPoints;
                        double thickBottom = BevelFlankThreshold + 2 * TwoPoints;
                        linePoints = thickCore >= BevelFlankThreshold ? thickCore
                            : cssPoints - thinTop < thickBottom - cssPoints ? BevelFlankThreshold - 0.125 : BevelFlankThreshold;
                    }
                    break;
                default:
                    return cssEighths;
            }

            return (uint)Math.Max(1, Math.Round(linePoints * 8));
        }

        // A bevel's two flanks take Word's thin unit below a 3pt core and its two-point unit from there up.
        private static double BevelFlank(double linePoints) =>
            linePoints < BevelFlankThreshold ? HairPoints : TwoPoints;
    }
}
