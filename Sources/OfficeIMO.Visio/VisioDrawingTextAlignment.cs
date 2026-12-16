using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

internal static class VisioDrawingTextAlignment {
    internal static OfficeAlignment ToOfficeAlignment(OfficeAlignment? alignment) {
        switch (alignment) {
            case OfficeAlignment.Left:
            case OfficeAlignment.Start:
                return OfficeAlignment.Left;
            case OfficeAlignment.Right:
            case OfficeAlignment.End:
                return OfficeAlignment.Right;
            case OfficeAlignment.Justify:
            case OfficeAlignment.Distribute:
                return alignment.Value;
            default:
                return OfficeAlignment.Center;
        }
    }

    // Visio HorzAlign has no logical start/end values; shape text flows left to right, so Start and End write Left and Right.
    internal static int ToHorzAlignCell(OfficeAlignment alignment) => alignment switch {
        OfficeAlignment.Left or OfficeAlignment.Start => 0,
        OfficeAlignment.Center => 1,
        OfficeAlignment.Right or OfficeAlignment.End => 2,
        OfficeAlignment.Justify => 3,
        OfficeAlignment.Distribute => 4,
        _ => throw new ArgumentOutOfRangeException(nameof(alignment), alignment, "Unknown Visio text alignment.")
    };

    // Force-justify (4) is Distribute; other native values have no shared alignment and are not projected.
    internal static bool TryFromHorzAlignCell(int value, out OfficeAlignment alignment) {
        switch (value) {
            case 0: alignment = OfficeAlignment.Left; return true;
            case 1: alignment = OfficeAlignment.Center; return true;
            case 2: alignment = OfficeAlignment.Right; return true;
            case 3: alignment = OfficeAlignment.Justify; return true;
            case 4: alignment = OfficeAlignment.Distribute; return true;
            default: alignment = OfficeAlignment.Left; return false;
        }
    }

    internal static OfficeTextVerticalAlignment ToOfficeTextVerticalAlignment(OfficeTextVerticalAlignment? alignment) {
        switch (alignment) {
            case OfficeTextVerticalAlignment.Top:
                return OfficeTextVerticalAlignment.Top;
            case OfficeTextVerticalAlignment.Bottom:
                return OfficeTextVerticalAlignment.Bottom;
            default:
                return OfficeTextVerticalAlignment.Center;
        }
    }
}
