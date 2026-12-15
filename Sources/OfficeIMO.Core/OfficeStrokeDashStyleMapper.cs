namespace OfficeIMO.Drawing;

/// <summary>
/// Maps Office document dash and line-pattern vocabularies to the shared renderer stroke dash style.
/// </summary>
internal static class OfficeStrokeDashStyleMapper {
    /// <summary>
    /// Maps a Visio <c>LinePattern</c> cell value to the shared stroke dash style.
    /// </summary>
    /// <param name="linePattern">Visio line-pattern integer value.</param>
    /// <returns>The closest shared dash style supported by OfficeIMO.Drawing renderers.</returns>
    public static OfficeStrokeDashStyle FromVisioLinePattern(int linePattern) {
        switch (linePattern) {
            case 3:
                return OfficeStrokeDashStyle.Dot;
            case 4:
                return OfficeStrokeDashStyle.DashDot;
            case 5:
                return OfficeStrokeDashStyle.DashDotDot;
            case 0:
            case 1:
                return OfficeStrokeDashStyle.Solid;
            default:
                return OfficeStrokeDashStyle.Dash;
        }
    }

    /// <summary>
    /// Maps a shared stroke dash style to the closest native Visio <c>LinePattern</c> value.
    /// </summary>
    /// <param name="dashStyle">Shared stroke dash style.</param>
    /// <returns>The native Visio line-pattern integer value.</returns>
    public static int ToVisioLinePattern(OfficeStrokeDashStyle dashStyle) {
        switch (dashStyle) {
            case OfficeStrokeDashStyle.Dot:
            case OfficeStrokeDashStyle.SystemDot:
                return 3;
            case OfficeStrokeDashStyle.DashDot:
            case OfficeStrokeDashStyle.LongDashDot:
            case OfficeStrokeDashStyle.SystemDashDot:
                return 4;
            case OfficeStrokeDashStyle.DashDotDot:
            case OfficeStrokeDashStyle.LongDashDotDot:
            case OfficeStrokeDashStyle.SystemDashDotDot:
                return 5;
            case OfficeStrokeDashStyle.Dash:
            case OfficeStrokeDashStyle.LongDash:
            case OfficeStrokeDashStyle.SystemDash:
                return 2;
            default:
                return 1;
        }
    }

    /// <summary>
    /// Maps an Office preset dash value name to the shared stroke dash style.
    /// </summary>
    /// <param name="presetDash">Preset dash value as an enum name or serialized token.</param>
    /// <param name="dashStyle">Resolved shared stroke dash style.</param>
    /// <returns><c>true</c> when the preset represents a non-solid supported dash style.</returns>
    public static bool TryMapOfficePresetDash(string? presetDash, out OfficeStrokeDashStyle dashStyle) {
        dashStyle = OfficeStrokeDashStyle.Solid;
        string value = NormalizePresetDash(presetDash);
        switch (value) {
            case "dash":
                dashStyle = OfficeStrokeDashStyle.Dash;
                return true;
            case "dot":
                dashStyle = OfficeStrokeDashStyle.Dot;
                return true;
            case "dashdot":
                dashStyle = OfficeStrokeDashStyle.DashDot;
                return true;
            case "dashdotdot":
                dashStyle = OfficeStrokeDashStyle.DashDotDot;
                return true;
            case "largedash":
            case "lgdash":
            case "longdash":
                dashStyle = OfficeStrokeDashStyle.LongDash;
                return true;
            case "largedashdot":
            case "lgdashdot":
            case "longdashdot":
                dashStyle = OfficeStrokeDashStyle.LongDashDot;
                return true;
            case "largedashdotdot":
            case "lgdashdotdot":
            case "longdashdotdot":
                dashStyle = OfficeStrokeDashStyle.LongDashDotDot;
                return true;
            case "systemdash":
            case "sysdash":
                dashStyle = OfficeStrokeDashStyle.SystemDash;
                return true;
            case "systemdot":
            case "sysdot":
                dashStyle = OfficeStrokeDashStyle.SystemDot;
                return true;
            case "systemdashdot":
            case "sysdashdot":
                dashStyle = OfficeStrokeDashStyle.SystemDashDot;
                return true;
            case "systemdashdotdot":
            case "sysdashdotdot":
                dashStyle = OfficeStrokeDashStyle.SystemDashDotDot;
                return true;
            default:
                return false;
        }
    }

    private static string NormalizePresetDash(string? value) {
        if (string.IsNullOrWhiteSpace(value)) {
            return string.Empty;
        }

        return value!
            .Replace("-", string.Empty)
            .Replace("_", string.Empty)
            .Replace(" ", string.Empty)
            .Trim()
            .ToLowerInvariant();
    }
}
