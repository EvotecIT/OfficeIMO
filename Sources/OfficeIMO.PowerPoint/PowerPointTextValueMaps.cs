namespace OfficeIMO.PowerPoint {
    // Maps the shared alignment and underline enums to the DrawingML token sets. Reading folds the variants the shared
    // enums don't name (justLow, thaiDist) into their nearest member.
    internal static class PowerPointTextValueMaps {
        internal static OfficeAlignment ToOfficeAlignment(this PowerPointTextAlignment value) => value switch {
            PowerPointTextAlignment.Center => OfficeAlignment.Center,
            PowerPointTextAlignment.Right => OfficeAlignment.Right,
            PowerPointTextAlignment.Justified or PowerPointTextAlignment.JustifiedLow => OfficeAlignment.Justify,
            PowerPointTextAlignment.Distributed or PowerPointTextAlignment.ThaiDistributed => OfficeAlignment.Distribute,
            _ => OfficeAlignment.Left
        };

        internal static PowerPointTextAlignment ToNative(this OfficeAlignment value) => value switch {
            OfficeAlignment.Left or OfficeAlignment.Start => PowerPointTextAlignment.Left,
            OfficeAlignment.Center => PowerPointTextAlignment.Center,
            OfficeAlignment.Right or OfficeAlignment.End => PowerPointTextAlignment.Right,
            OfficeAlignment.Justify => PowerPointTextAlignment.Justified,
            OfficeAlignment.Distribute => PowerPointTextAlignment.Distributed,
            _ => throw new ArgumentOutOfRangeException(nameof(value), value, "Unsupported text alignment.")
        };

        internal static OfficeAlignment? ReadAlignment(string? token) =>
            token != null && PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out PowerPointTextAlignment native)
                ? native.ToOfficeAlignment() : null;

        internal static string? WriteAlignment(OfficeAlignment? value) => value?.ToNative().ToOpenXmlToken();

        internal static OfficeTextDecorationStyle ToOfficeStyle(this PowerPointUnderlineStyle value) => value switch {
            PowerPointUnderlineStyle.None => OfficeTextDecorationStyle.None,
            PowerPointUnderlineStyle.Words => OfficeTextDecorationStyle.Words,
            PowerPointUnderlineStyle.Single => OfficeTextDecorationStyle.Single,
            PowerPointUnderlineStyle.Double => OfficeTextDecorationStyle.Double,
            PowerPointUnderlineStyle.Heavy => OfficeTextDecorationStyle.Thick,
            PowerPointUnderlineStyle.Dotted => OfficeTextDecorationStyle.Dotted,
            PowerPointUnderlineStyle.HeavyDotted => OfficeTextDecorationStyle.DottedHeavy,
            PowerPointUnderlineStyle.Dash => OfficeTextDecorationStyle.Dashed,
            PowerPointUnderlineStyle.DashHeavy => OfficeTextDecorationStyle.DashedHeavy,
            PowerPointUnderlineStyle.DashLong => OfficeTextDecorationStyle.DashedLong,
            PowerPointUnderlineStyle.DashLongHeavy => OfficeTextDecorationStyle.DashedLongHeavy,
            PowerPointUnderlineStyle.DotDash => OfficeTextDecorationStyle.DotDash,
            PowerPointUnderlineStyle.DotDashHeavy => OfficeTextDecorationStyle.DotDashHeavy,
            PowerPointUnderlineStyle.DotDotDash => OfficeTextDecorationStyle.DotDotDash,
            PowerPointUnderlineStyle.DotDotDashHeavy => OfficeTextDecorationStyle.DotDotDashHeavy,
            PowerPointUnderlineStyle.Wavy => OfficeTextDecorationStyle.Wavy,
            PowerPointUnderlineStyle.WavyHeavy => OfficeTextDecorationStyle.WavyHeavy,
            PowerPointUnderlineStyle.WavyDouble => OfficeTextDecorationStyle.WavyDouble,
            _ => OfficeTextDecorationStyle.Single
        };

        // DrawingML has no accounting underline; it is written as a single underline.
        internal static PowerPointUnderlineStyle ToNative(this OfficeTextDecorationStyle value) => value switch {
            OfficeTextDecorationStyle.None => PowerPointUnderlineStyle.None,
            OfficeTextDecorationStyle.Words => PowerPointUnderlineStyle.Words,
            OfficeTextDecorationStyle.Single or OfficeTextDecorationStyle.SingleAccounting => PowerPointUnderlineStyle.Single,
            OfficeTextDecorationStyle.Double => PowerPointUnderlineStyle.Double,
            OfficeTextDecorationStyle.Thick => PowerPointUnderlineStyle.Heavy,
            OfficeTextDecorationStyle.Dotted => PowerPointUnderlineStyle.Dotted,
            OfficeTextDecorationStyle.DottedHeavy => PowerPointUnderlineStyle.HeavyDotted,
            OfficeTextDecorationStyle.Dashed => PowerPointUnderlineStyle.Dash,
            OfficeTextDecorationStyle.DashedHeavy => PowerPointUnderlineStyle.DashHeavy,
            OfficeTextDecorationStyle.DashedLong => PowerPointUnderlineStyle.DashLong,
            OfficeTextDecorationStyle.DashedLongHeavy => PowerPointUnderlineStyle.DashLongHeavy,
            OfficeTextDecorationStyle.DotDash => PowerPointUnderlineStyle.DotDash,
            OfficeTextDecorationStyle.DotDashHeavy => PowerPointUnderlineStyle.DotDashHeavy,
            OfficeTextDecorationStyle.DotDotDash => PowerPointUnderlineStyle.DotDotDash,
            OfficeTextDecorationStyle.DotDotDashHeavy => PowerPointUnderlineStyle.DotDotDashHeavy,
            OfficeTextDecorationStyle.Wavy => PowerPointUnderlineStyle.Wavy,
            OfficeTextDecorationStyle.WavyHeavy => PowerPointUnderlineStyle.WavyHeavy,
            OfficeTextDecorationStyle.WavyDouble => PowerPointUnderlineStyle.WavyDouble,
            _ => throw new ArgumentOutOfRangeException(nameof(value), value, "Unsupported underline style.")
        };

        internal static OfficeTextDecorationStyle? ReadUnderline(string? token) =>
            token != null && PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out PowerPointUnderlineStyle native)
                ? native.ToOfficeStyle() : null;

        internal static string? WriteStrikethrough(OfficeTextDecorationStyle? value) => value switch {
            null => null,
            OfficeTextDecorationStyle.None => "noStrike",
            OfficeTextDecorationStyle.Single => "sngStrike",
            OfficeTextDecorationStyle.Double => "dblStrike",
            _ => throw new ArgumentOutOfRangeException(nameof(value))
        };

        internal static string? WriteUnderline(OfficeTextDecorationStyle? value) => value?.ToNative().ToOpenXmlToken();

        internal static OfficeColorRole ToRole(this PowerPointThemeColor value) => value switch {
            PowerPointThemeColor.Dark1 => OfficeColorRole.Text,
            PowerPointThemeColor.Light1 => OfficeColorRole.Background,
            PowerPointThemeColor.Dark2 => OfficeColorRole.TextMuted,
            PowerPointThemeColor.Light2 => OfficeColorRole.Background2,
            PowerPointThemeColor.Accent1 => OfficeColorRole.Accent1,
            PowerPointThemeColor.Accent2 => OfficeColorRole.Accent2,
            PowerPointThemeColor.Accent3 => OfficeColorRole.Accent3,
            PowerPointThemeColor.Accent4 => OfficeColorRole.Accent4,
            PowerPointThemeColor.Accent5 => OfficeColorRole.Accent5,
            PowerPointThemeColor.Accent6 => OfficeColorRole.Accent6,
            PowerPointThemeColor.Hyperlink => OfficeColorRole.Hyperlink,
            _ => OfficeColorRole.FollowedHyperlink
        };

        // Only roles with a theme slot; status roles are literals and have none.
        internal static PowerPointThemeColor ToThemeSlot(this OfficeColorRole role) => role switch {
            OfficeColorRole.Text => PowerPointThemeColor.Dark1,
            OfficeColorRole.Background => PowerPointThemeColor.Light1,
            OfficeColorRole.TextMuted => PowerPointThemeColor.Dark2,
            OfficeColorRole.Background2 => PowerPointThemeColor.Light2,
            OfficeColorRole.Accent1 => PowerPointThemeColor.Accent1,
            OfficeColorRole.Accent2 => PowerPointThemeColor.Accent2,
            OfficeColorRole.Accent3 => PowerPointThemeColor.Accent3,
            OfficeColorRole.Accent4 => PowerPointThemeColor.Accent4,
            OfficeColorRole.Accent5 => PowerPointThemeColor.Accent5,
            OfficeColorRole.Accent6 => PowerPointThemeColor.Accent6,
            OfficeColorRole.Hyperlink => PowerPointThemeColor.Hyperlink,
            OfficeColorRole.FollowedHyperlink => PowerPointThemeColor.FollowedHyperlink,
            _ => throw new ArgumentOutOfRangeException(nameof(role), role, "This color role has no theme slot.")
        };

        internal static IReadOnlyDictionary<OfficeColorRole, OfficeColor> ToRoleColors(IReadOnlyDictionary<PowerPointThemeColor, string> colors) {
            var result = new Dictionary<OfficeColorRole, OfficeColor>();
            foreach (KeyValuePair<PowerPointThemeColor, string> pair in colors) {
                if (OfficeColor.TryParse(pair.Value, out OfficeColor color)) result[pair.Key.ToRole()] = color;
            }
            return result;
        }
    }
}
