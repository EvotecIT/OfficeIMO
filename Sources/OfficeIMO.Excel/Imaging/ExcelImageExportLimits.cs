using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel {
    internal static class ExcelImageExportLimits {
        internal const int MaximumAnchorSpanCells = 10_000;
        internal const int MaximumAnchorOffsetPixels = 100_000;
        internal const int MaximumAnchorExtentPixels = 16_384;
        internal const double MaximumStrokeWidth = 64D;

        /// <summary>Whether a stored offset or size, in EMUs, is beyond the 32-bit range that Office keeps for drawings.</summary>
        internal static bool IsOutOfRange(long emus) => emus is > int.MaxValue or < -int.MaxValue;

        /// <summary>The same for the stored text, whose number can be longer than any integer. Text that is no number is in range.</summary>
        internal static bool IsOutOfRange(string? emus) =>
            double.TryParse(emus, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out double value) && Math.Abs(value) > int.MaxValue;

        internal static int ExtentPixels(OfficeLength value) {
            if (value <= OfficeLength.Zero) return 0;
            double pixels = Math.Max(1D, Math.Round(value.ToPixels()));
            return ClampExtentPixels(pixels >= int.MaxValue ? int.MaxValue : (int)pixels);
        }

        internal static int OffsetPixels(OfficeLength value) {
            double pixels = Math.Round(value.ToPixels());
            if (pixels <= -int.MaxValue) return -MaximumAnchorOffsetPixels;
            if (pixels >= int.MaxValue) return MaximumAnchorOffsetPixels;
            return ClampOffsetPixels((int)pixels);
        }

        internal static int ClampOffsetPixels(int value) =>
            Math.Max(-MaximumAnchorOffsetPixels, Math.Min(MaximumAnchorOffsetPixels, value));

        internal static int ClampAbsoluteOffsetPixels(int value) =>
            Math.Max(0, Math.Min(MaximumAnchorOffsetPixels, value));

        internal static int ClampExtentPixels(int value) =>
            Math.Max(0, Math.Min(MaximumAnchorExtentPixels, value));

        internal static int EmuOffsetDifferencePixels(long fromOffset, long toOffset) {
            double pixels = Math.Round(((double)toOffset - fromOffset) / 9525D);
            if (pixels <= -MaximumAnchorOffsetPixels) return -MaximumAnchorOffsetPixels;
            if (pixels >= MaximumAnchorOffsetPixels) return MaximumAnchorOffsetPixels;
            return (int)pixels;
        }

        internal static double ClampStrokeWidth(double value) =>
            Math.Max(0D, Math.Min(MaximumStrokeWidth, value));

        internal static int SaturatingAddExtent(int sizePixels, int offsetPixels) {
            long total = Math.Max(1, sizePixels) + Math.Max(0, (long)offsetPixels);
            return (int)Math.Min(MaximumAnchorExtentPixels, total);
        }

        internal static int SaturatingAddAbsoluteOffset(int offsetPixels, int extentPixels) {
            long total = Math.Max(0, (long)offsetPixels) + Math.Max(1, (long)extentPixels);
            return (int)Math.Min(MaximumAnchorOffsetPixels, total);
        }

        internal static bool IsValidMarkerSpan(int from, int to, int maximumMarker) =>
            from >= 0 &&
            to >= from &&
            from < maximumMarker &&
            to < maximumMarker &&
            to - from <= MaximumAnchorSpanCells;

        internal static bool TryReadSourceImageBytes(Stream source, out byte[] bytes) =>
            TryReadSourceImageBytes(source, ExcelImageExportOptions.DefaultMaxTotalSourceImageBytes, out bytes);

        internal static bool TryReadSourceImageBytes(Stream source, long remainingAggregateBytes, out byte[] bytes) {
            if (remainingAggregateBytes <= 0L) {
                bytes = Array.Empty<byte>();
                return false;
            }

            try {
                bytes = OfficeStreamReader.ReadAllBytes(source, remainingAggregateBytes);
                return bytes.Length > 0;
            } catch (InvalidDataException) {
                bytes = Array.Empty<byte>();
                return false;
            }
        }
    }
}
