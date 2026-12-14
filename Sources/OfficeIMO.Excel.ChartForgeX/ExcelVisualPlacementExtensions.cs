using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.ChartForgeX;
using OfficeIMO.Drawing;
using static OfficeIMO.ChartForgeX.OfficeVisualPlacement;

namespace OfficeIMO.Excel.ChartForgeX;

/// <summary>Places converted ChartForgeX artifacts on Excel worksheets.</summary>
public static class ExcelVisualPlacementExtensions {
    /// <summary>Inserts a converted ChartForgeX artifact using its selected SVG or PNG payload anchored to an Excel cell.</summary>
    public static ExcelImage AddVisualArtifact(
        this ExcelSheet sheet,
        int row,
        int column,
        OfficeVisualConversionResult conversion,
        OfficeLength offsetX = default,
        OfficeLength offsetY = default) {
        ArgumentNullException.ThrowIfNull(sheet);
        ArgumentNullException.ThrowIfNull(conversion);
        ExcelImage image = sheet.AddImage(row, column, conversion.GetPlacementBytes(), new OfficeIMO.Excel.ExcelImageOptions {
            ContentType = conversion.PlacementMediaType,
            Width = conversion.Width,
            Height = conversion.Height,
            OffsetX = offsetX,
            OffsetY = offsetY,
            Name = null,
            Description = conversion.AlternativeText,
            LockAspectRatio = true
        });
        if (!conversion.IsDecorative) image.Title = ResolveTitle(conversion);
        return image;
    }

    /// <summary>Inserts a visual anchored to a worksheet cell.</summary>
    public static ExcelImage AddVisualArtifact(this ExcelSheet sheet, int row, int column, VisualArtifact artifact,
        OfficeVisualConversionOptions? options = null, OfficeLength offsetX = default, OfficeLength offsetY = default) =>
        Place(artifact, options, conversion => sheet.AddVisualArtifact(row, column, conversion, offsetX, offsetY));

    /// <summary>Inserts a visual proportionally inside an authored worksheet range.</summary>
    public static ExcelImage AddVisualArtifact(this ExcelSheet sheet, string range, VisualArtifact artifact,
        OfficeVisualConversionOptions? options = null) =>
        Place(artifact, options, conversion => sheet.AddVisualArtifact(range, conversion, options?.Fit ?? OfficeImageFit.Contain));

    /// <summary>Places a reusable conversion inside a worksheet range without rendering it again.</summary>
    public static ExcelImage AddVisualArtifact(this ExcelSheet sheet, string range, OfficeVisualConversionResult conversion,
        OfficeImageFit fit = OfficeImageFit.Contain) {
        ArgumentNullException.ThrowIfNull(sheet);
        ArgumentNullException.ThrowIfNull(conversion);
        var bounds = sheet.GetRangeBounds(range);
        var size = sheet.GetRangeSize(range);
        var fitted = conversion.WithSize(size.Width, size.Height, fit);
        return PlaceInRange(sheet, bounds.r1, bounds.c1, size.Width, size.Height, fitted);
    }

    private static ExcelImage PlaceInRange(ExcelSheet sheet, int row, int column, OfficeLength width, OfficeLength height,
        OfficeVisualConversionResult fitted) {
        OfficeLength offsetX = OfficeLength.Emus(Math.Max(0L, (width - fitted.Width).ToEmus() / 2));
        OfficeLength offsetY = OfficeLength.Emus(Math.Max(0L, (height - fitted.Height).ToEmus() / 2));
        return sheet.AddVisualArtifact(row, column, fitted, offsetX, offsetY);
    }
}
