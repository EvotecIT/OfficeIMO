using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>Output-density presets. Vector geometry remains resolution independent; raster detail is rendered at the selected density.</summary>
public enum OfficeImageExportQuality {
    /// <summary>96 DPI for small previews.</summary>
    Preview,
    /// <summary>192 DPI for high-density screens.</summary>
    Screen,
    /// <summary>300 DPI for detailed reports and printing.</summary>
    Print
}

/// <summary>Consistent density presets for all document image-export options.</summary>
public static class OfficeImageExportQualityExtensions {
    /// <summary>Sets <see cref="OfficeImageExportOptions.Scale"/> for the preset density without changing fonts, format, layout, or safety limits.</summary>
    public static T Quality<T>(this T options, OfficeImageExportQuality quality) where T : OfficeImageExportOptions {
        ArgumentNullException.ThrowIfNull(options);
        options.Scale = quality switch {
            OfficeImageExportQuality.Preview => 1D,
            OfficeImageExportQuality.Screen => 2D,
            OfficeImageExportQuality.Print => 300D / 96D,
            _ => throw new ArgumentOutOfRangeException(nameof(quality))
        };
        return options;
    }
}
