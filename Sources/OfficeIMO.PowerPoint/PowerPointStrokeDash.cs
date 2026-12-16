
namespace OfficeIMO.PowerPoint {
    /// <summary>Maps stroke dash styles to and from DrawingML <c>a:prstDash</c> presets.</summary>
    internal static class PowerPointStrokeDash {
        internal static string ToToken(OfficeStrokeDashStyle style) => style switch {
            OfficeStrokeDashStyle.Solid => "solid",
            OfficeStrokeDashStyle.Dash => "dash",
            OfficeStrokeDashStyle.Dot => "dot",
            OfficeStrokeDashStyle.DashDot => "dashDot",
            // DrawingML has no plain dash-dot-dot preset; the long one is the closest.
            OfficeStrokeDashStyle.DashDotDot => "lgDashDotDot",
            OfficeStrokeDashStyle.LongDash => "lgDash",
            OfficeStrokeDashStyle.LongDashDot => "lgDashDot",
            OfficeStrokeDashStyle.LongDashDotDot => "lgDashDotDot",
            OfficeStrokeDashStyle.SystemDash => "sysDash",
            OfficeStrokeDashStyle.SystemDot => "sysDot",
            OfficeStrokeDashStyle.SystemDashDot => "sysDashDot",
            OfficeStrokeDashStyle.SystemDashDotDot => "sysDashDotDot",
            _ => throw new ArgumentOutOfRangeException(nameof(style), style, "Unsupported dash style.")
        };

        internal static OfficeStrokeDashStyle? Parse(string? token) => token switch {
            "solid" => OfficeStrokeDashStyle.Solid,
            "dash" => OfficeStrokeDashStyle.Dash,
            "dot" => OfficeStrokeDashStyle.Dot,
            "dashDot" => OfficeStrokeDashStyle.DashDot,
            "lgDash" => OfficeStrokeDashStyle.LongDash,
            "lgDashDot" => OfficeStrokeDashStyle.LongDashDot,
            "lgDashDotDot" => OfficeStrokeDashStyle.LongDashDotDot,
            "sysDash" => OfficeStrokeDashStyle.SystemDash,
            "sysDot" => OfficeStrokeDashStyle.SystemDot,
            "sysDashDot" => OfficeStrokeDashStyle.SystemDashDot,
            "sysDashDotDot" => OfficeStrokeDashStyle.SystemDashDotDot,
            _ => null
        };
    }
}
