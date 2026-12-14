using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.ChartForgeX;

public static partial class OfficeVisualPlacementExtensions {
    /// <summary>Inserts a visual proportionally inside a slide layout box.</summary>
    public static PowerPointImage AddVisualArtifact(this PowerPointSlide slide, VisualArtifact artifact,
        PowerPointLayoutBox box, OfficeVisualConversionOptions? options = null) =>
        Place(artifact, options, conversion => slide.AddVisualArtifact(conversion, box, options?.Fit ?? OfficeImageFit.Contain));

    /// <summary>Places a reusable conversion inside a slide layout box without rendering it again.</summary>
    public static PowerPointImage AddVisualArtifact(this PowerPointSlide slide, OfficeVisualConversionResult conversion,
        PowerPointLayoutBox box, OfficeImageFit fit = OfficeImageFit.Contain) {
        ArgumentNullException.ThrowIfNull(slide);
        ArgumentNullException.ThrowIfNull(conversion);
        var fitted = conversion.WithSize(box.Width.ToPoints(), box.Height.ToPoints(), fit);
        return PlaceInSlideBox(slide, fitted, box);
    }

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
        var fitted = conversion.WithSize(size.Width.ToPoints(), size.Height.ToPoints(), fit);
        return PlaceInRange(sheet, bounds.r1, bounds.c1, size.Width, size.Height, fitted);
    }

    private static PowerPointImage PlaceInSlideBox(PowerPointSlide slide, OfficeVisualConversionResult fitted, PowerPointLayoutBox box) =>
        slide.AddVisualArtifact(fitted, box.Left.ToPoints() + (box.Width.ToPoints() - fitted.WidthPoints) / 2D,
            box.Top.ToPoints() + (box.Height.ToPoints() - fitted.HeightPoints) / 2D);

    private static ExcelImage PlaceInRange(ExcelSheet sheet, int row, int column, OfficeLength width, OfficeLength height,
        OfficeVisualConversionResult fitted) {
        OfficeLength offsetX = OfficeLength.Emus(Math.Max(0L, (width - OfficeLength.Points(fitted.WidthPoints)).ToEmus() / 2));
        OfficeLength offsetY = OfficeLength.Emus(Math.Max(0L, (height - OfficeLength.Points(fitted.HeightPoints)).ToEmus() / 2));
        return sheet.AddVisualArtifact(row, column, fitted, offsetX, offsetY);
    }
}
