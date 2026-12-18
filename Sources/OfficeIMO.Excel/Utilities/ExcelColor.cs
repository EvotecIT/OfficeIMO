using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    internal static partial class ExcelColor {
        /// <summary>Projects rich-run colors, preserving unmodified native roles and interpreting native literals as ARGB.</summary>
        internal static OfficeColor? FromSpreadsheetColor(OfficeXmlNode color) =>
            FromSpreadsheetColor(color.UInt32Attribute("theme"), color.DoubleAttribute("tint"), color.Attribute("rgb"), resolvedArgb: null);

        internal static OfficeColor? FromSpreadsheetColor(uint? theme, double? tint, string? rgb, string? resolvedArgb) {
            if (theme is uint index && (tint ?? 0D) == 0D) {
                OfficeColor? role = index switch {
                    0U => OfficeColor.Background, 1U => OfficeColor.Text, 2U => OfficeColor.Background2, 3U => OfficeColor.TextMuted,
                    4U => OfficeColor.Accent1, 5U => OfficeColor.Accent2, 6U => OfficeColor.Accent3,
                    7U => OfficeColor.Accent4, 8U => OfficeColor.Accent5, 9U => OfficeColor.Accent6,
                    10U => OfficeColor.Hyperlink, 11U => OfficeColor.FollowedHyperlink, _ => null
                };
                if (role.HasValue) return role;
            }
            return FromArgb(resolvedArgb ?? rgb);
        }

        internal static OfficeColor? FromArgb(string? argb) {
            if (string.IsNullOrWhiteSpace(argb)) return null;
            argb = argb!.TrimStart('#');
            return OfficeColor.Parse(argb.Length == 8 ? argb.Substring(2) + argb.Substring(0, 2) : argb, OfficeColorSyntax.Hex);
        }

        /// <summary>Parses a native AARRGGBB or RRGGBB literal, returning null for missing or malformed values.</summary>
        internal static OfficeColor? TryFromArgb(string? argb) {
            if (string.IsNullOrWhiteSpace(argb)) return null;
            string value = argb!.Trim().TrimStart('#');
            if (value.Length == 8) value = value.Substring(2) + value.Substring(0, 2);
            return OfficeColor.TryParse(value, OfficeColorSyntax.Hex, out OfficeColor color) ? color : null;
        }

        /// <summary>Converts a literal color to native AARRGGBB, distinct from the Core RRGGBBAA projection.</summary>
        public static string ToArgbHex(OfficeColor color) => color.ToArgbHex();
    }
}
