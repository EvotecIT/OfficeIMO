using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    /// <summary>
    /// Helper methods for Visio document generation.
    /// </summary>
    internal static class VisioHelpers {
        /// <summary>
        /// Converts a OfficeIMO.OfficeColor to Visio RGB string format.
        /// </summary>
        /// <param name="color">The color to convert.</param>
        /// <returns>A string in the format "RGB(r,g,b)" where r, g, b are 0-255.</returns>
        public static string ToVisioRgb(this Color color) {
            return $"RGB({color.R},{color.G},{color.B})";
        }
        
        /// <summary>
        /// Converts a OfficeIMO.OfficeColor to hex format for Visio.
        /// </summary>
        /// <param name="color">The color to convert.</param>
        /// <returns>A string in the format "#RRGGBB".</returns>
        public static string ToVisioHex(this Color color) {
            return $"#{color.R:X2}{color.G:X2}{color.B:X2}";
        }

        // The colors Visio numbers 0 to 23. A document lists only the ones it adds or changes.
        private static readonly int[] Palette = {
            0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x800000, 0x008000, 0x000080, 0x808000,
            0x800080, 0x008080, 0xC0C0C0, 0xE6E6E6, 0xCDCDCD, 0xB3B3B3, 0x9A9A9A, 0x808080, 0x666666, 0x4D4D4D, 0x333333, 0x1A1A1A
        };

        internal static bool TryGetPaletteColor(int index, out Color color) {
            bool known = index >= 0 && index < Palette.Length;
            int rgb = known ? Palette[index] : 0;
            color = Color.FromRgb((byte)(rgb >> 16), (byte)(rgb >> 8), (byte)rgb);
            return known;
        }

        /// <summary>Reads a color cell that holds a color or the number of one in the document's palette.</summary>
        internal static bool TryResolveColor(string? value, VisioDocument? document, out Color color) {
            if (int.TryParse(value, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int index)) {
                // Shapes look colors up one at a time, so only a palette of the usual size is searched.
                string? own = document?.PreservedColorsElements.Take(256).FirstOrDefault(entry =>
                    int.TryParse((string?)entry.Attribute("IX"), out int number) && number == index)?.Attribute("RGB")?.Value;
                return own != null && Color.TryParse(own, out color) || TryGetPaletteColor(index, out color);
            }
            color = default;
            return value != null && Color.TryParse(value, out color);
        }

        /// <summary>
        /// Parses Visio color cell values like "#RRGGBB" or "RGB(r,g,b)" to a Color.
        /// Returns black for unrecognized formats.
        /// </summary>
        public static Color FromVisioColor(string value) {
            if (string.IsNullOrWhiteSpace(value)) return Color.Black;
            value = value.Trim();
            if (int.TryParse(value, out int paletteIndex)) {
                return TryGetPaletteColor(paletteIndex, out Color palette) ? palette : Color.Black;
            }
            if (value.StartsWith("#") && value.Length == 7
                && int.TryParse(value.Substring(1), System.Globalization.NumberStyles.AllowHexSpecifier, System.Globalization.CultureInfo.InvariantCulture, out int rgb)) {
                return Color.FromRgb((byte)(rgb >> 16), (byte)(rgb >> 8), (byte)rgb);
            }
            if (value.StartsWith("RGB(", StringComparison.OrdinalIgnoreCase) && value.EndsWith(")")) {
                var inner = value.Substring(4, value.Length - 5);
                var parts = inner.Split(',');
                if (parts.Length == 3 &&
                    byte.TryParse(parts[0], out var r) &&
                    byte.TryParse(parts[1], out var g) &&
                    byte.TryParse(parts[2], out var b)) {
                    return Color.FromRgb(r, g, b);
                }
            }
            return Color.Black;
        }
    }
}
