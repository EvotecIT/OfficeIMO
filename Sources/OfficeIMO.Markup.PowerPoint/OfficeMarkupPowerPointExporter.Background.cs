using System.Diagnostics;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.Markup.PowerPoint;

internal sealed partial class OfficeMarkupPowerPointExporter {
    private static IReadOnlyList<OfficeMarkupDiagnostic> ApplyBackground(PowerPointSlide slide, OfficeMarkupSlideBlock source, PowerPointDesignTheme theme, MarkupPowerPointExportOptions options, SlideCanvasMetrics metrics) {
        var spec = ParseBackground(source.Background, theme, options);
        if (!string.IsNullOrWhiteSpace(spec.GradientStartColor) && !string.IsNullOrWhiteSpace(spec.GradientEndColor)) {
            slide.BackgroundGradient(
                OfficeColor.Parse(spec.GradientStartColor!),
                OfficeColor.Parse(spec.GradientEndColor!),
                spec.GradientAngleDegrees ?? 135d);
        } else if (!string.IsNullOrWhiteSpace(spec.Color)) {
            slide.BackgroundColor = OfficeColor.Parse(spec.Color!);
        }

        if (!string.IsNullOrWhiteSpace(spec.ImagePath)) {
            slide.BackgroundImage(spec.ImagePath!);
        }

        if (!string.IsNullOrWhiteSpace(spec.OverlayColor)) {
            var overlay = slide.AddShape(
                OfficePresetShapeType.Rectangle,
                OfficeIMO.OfficeLength.Inches(0),
                OfficeIMO.OfficeLength.Inches(0),
                OfficeIMO.OfficeLength.Inches(metrics.Width),
                OfficeIMO.OfficeLength.Inches(metrics.Height),
                "OfficeIMO Markup Background Overlay");
            overlay.FillColor = OfficeColor.Parse(spec.OverlayColor!);
            overlay.FillOpacity = spec.OverlayTransparency is int transparency ? (100D - transparency) / 100D : null;
            overlay.StrokeColor = OfficeColor.Parse(spec.OverlayColor!);
            overlay.StrokeWidth = global::OfficeIMO.OfficeLength.Points(0);
        }
        return spec.ImageRequested && string.IsNullOrWhiteSpace(spec.ImagePath)
            ? new[] { new OfficeMarkupDiagnostic(
                OfficeDiagnosticSeverity.Warning,
                "Background image is omitted because its source could not be resolved under the configured image path policy.",
                source,
                OfficeConversionLossKind.Omission) }
            : Array.Empty<OfficeMarkupDiagnostic>();
    }

    private static string? ParseBackgroundColor(string? background, PowerPointDesignTheme? theme) {
        var spec = ParseBackground(background, theme, null);
        return spec.Color ?? spec.GradientStartColor;
    }

    private static OfficeMarkupBackgroundSpec ParseBackground(string? background, PowerPointDesignTheme? theme, MarkupPowerPointExportOptions? options) {
        if (string.IsNullOrWhiteSpace(background)) {
            return new OfficeMarkupBackgroundSpec();
        }

        var value = background!.Trim();
        var solid = TryExtractFunctionArgument(value, "solid");
        var gradient = TryExtractFunctionArgument(value, "gradient");
        var image = TryExtractFunctionArgument(value, "image");
        var angle = TryExtractNamedValue(value, "angle");
        var overlay = TryExtractNamedValue(value, "overlay");

        string? resolvedImage = null;
        if (!string.IsNullOrWhiteSpace(image)) {
            var candidate = image!.Trim().Trim('"', '\'');
            if (TryResolveFilePath(options, candidate, out var resolved) && File.Exists(resolved)) {
                resolvedImage = resolved;
            }
        }

        TryParseGradient(gradient, theme, out var gradientStartColor, out var gradientEndColor);
        var spec = new OfficeMarkupBackgroundSpec {
            Color = !string.IsNullOrWhiteSpace(solid) ? ResolveThemeColor(solid, theme) : ResolveThemeColor(value, theme),
            GradientStartColor = gradientStartColor,
            GradientEndColor = gradientEndColor,
            GradientAngleDegrees = TryParseGradientAngle(angle, out var gradientAngleDegrees) ? gradientAngleDegrees : null,
            ImageRequested = image != null,
            ImagePath = resolvedImage
        };

        if (TryParseOverlay(overlay, out var overlayColor, out var overlayTransparency)) {
            spec.OverlayColor = overlayColor;
            spec.OverlayTransparency = overlayTransparency;
        }

        return spec;
    }

    private static string? TryExtractFunctionArgument(string value, string functionName) {
        var prefix = functionName + "(";
        var start = value.IndexOf(prefix, StringComparison.OrdinalIgnoreCase);
        if (start < 0) {
            return null;
        }

        start += prefix.Length;
        var end = value.IndexOf(')', start);
        if (end < 0) {
            return null;
        }

        return value.Substring(start, end - start).Trim();
    }

    private static string? TryExtractNamedValue(string value, string attributeName) {
        var start = value.IndexOf(attributeName + "=", StringComparison.OrdinalIgnoreCase);
        if (start < 0) {
            return null;
        }

        start += attributeName.Length + 1;
        if (start >= value.Length) {
            return null;
        }

        var remaining = value.Substring(start);
        if (remaining.StartsWith("rgba(", StringComparison.OrdinalIgnoreCase)) {
            var end = value.IndexOf(')', start);
            return end >= start ? value.Substring(start, end - start + 1).Trim() : null;
        }

        var nextSpace = value.IndexOf(' ', start);
        return (nextSpace >= 0 ? value.Substring(start, nextSpace - start) : value.Substring(start)).Trim();
    }

    private static bool TryParseOverlay(string? value, out string color, out int transparency) {
        color = string.Empty;
        transparency = 0;
        if (string.IsNullOrWhiteSpace(value)) {
            return false;
        }

        var normalized = value!.Trim();
        if (normalized.StartsWith("rgba(", StringComparison.OrdinalIgnoreCase) && normalized.EndsWith(")", StringComparison.Ordinal)) {
            var parts = normalized.Substring(5, normalized.Length - 6).Split(',');
            if (parts.Length == 4
                && int.TryParse(parts[0].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var red)
                && int.TryParse(parts[1].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var green)
                && int.TryParse(parts[2].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var blue)
                && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(parts[3].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out double alpha)) {
                red = Math.Max(0, Math.Min(255, red));
                green = Math.Max(0, Math.Min(255, green));
                blue = Math.Max(0, Math.Min(255, blue));
                alpha = Math.Max(0, Math.Min(1, alpha));
                color = $"{red:X2}{green:X2}{blue:X2}";
                transparency = (int)Math.Round((1 - alpha) * 100);
                return true;
            }
        }

        var hex = ToPowerPointColor(normalized);
        if (!string.IsNullOrWhiteSpace(hex)) {
            color = hex!;
            transparency = 0;
            return true;
        }

        return false;
    }

    private static bool TryParseGradient(
        string? value,
        PowerPointDesignTheme? theme,
        out string? startColor,
        out string? endColor) {
        startColor = null;
        endColor = null;
        if (string.IsNullOrWhiteSpace(value)) {
            return false;
        }

        var parts = value!.Split(',')
            .Select(part => ResolveThemeColor(part.Trim(), theme))
            .Where(color => !string.IsNullOrWhiteSpace(color))
            .Cast<string>()
            .ToList();
        if (parts.Count < 2) {
            return false;
        }

        startColor = parts[0];
        endColor = parts[1];
        return true;
    }

    private static bool TryParseGradientAngle(string? value, out double angleDegrees) {
        angleDegrees = 0;
        if (string.IsNullOrWhiteSpace(value)) {
            return false;
        }

        var normalized = value!.Trim();
        if (normalized.EndsWith("deg", StringComparison.OrdinalIgnoreCase)) {
            normalized = normalized.Substring(0, normalized.Length - 3).Trim();
        }

        return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(normalized, NumberStyles.Float, CultureInfo.InvariantCulture, out angleDegrees);
    }

    private static string? ResolveThemeColor(string? value, PowerPointDesignTheme? theme) {
        if (string.IsNullOrWhiteSpace(value)) {
            return null;
        }

        var hex = ToPowerPointColor(value);
        if (!string.IsNullOrWhiteSpace(hex)) {
            return hex;
        }

        if (theme == null) {
            return null;
        }

        switch (Normalize(value!)) {
            case "primary":
                return theme.AccentDarkColor.ToString();
            case "accent":
            case "accent1":
            case "brand":
                return theme.AccentColor.ToString();
            case "accentdark":
                return theme.AccentDarkColor.ToString();
            case "accentlight":
                return theme.AccentLightColor.ToString();
            case "accent2":
            case "secondary":
                return theme.Accent2Color.ToString();
            case "accent3":
            case "tertiary":
                return theme.Accent3Color.ToString();
            case "warning":
                return theme.WarningColor.ToString();
            case "background":
            case "background1":
            case "bg1":
                return theme.BackgroundColor.ToString();
            case "surface":
            case "background2":
            case "bg2":
                return theme.SurfaceColor.ToString();
            case "panel":
                return theme.PanelColor.ToString();
            case "panelborder":
            case "border":
                return theme.PanelBorderColor.ToString();
            case "text":
            case "text1":
            case "foreground":
                return theme.PrimaryTextColor.ToString();
            case "text2":
            case "secondarytext":
                return theme.SecondaryTextColor.ToString();
            case "muted":
            case "mutedtext":
                return theme.MutedTextColor.ToString();
            case "white":
                return "FFFFFF";
            case "black":
                return "000000";
            default:
                return null;
        }
    }

    private sealed class OfficeMarkupBackgroundSpec {
        public string? Color { get; set; }
        public string? GradientStartColor { get; set; }
        public string? GradientEndColor { get; set; }
        public double? GradientAngleDegrees { get; set; }
        public bool ImageRequested { get; set; }
        public string? ImagePath { get; set; }
        public string? OverlayColor { get; set; }
        public int? OverlayTransparency { get; set; }
    }
}
