using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static string? EnsureShapeFillGradient(
        System.Collections.Generic.IList<PageShading> shadings,
        OfficeShape shape, double xShape, double bottomY, bool localCoordinates, bool isOpacityData = false) {
        if (shape.Kind == OfficeShapeKind.Line) return null;
        if (shape.FillRadialGradient != null) {
            string radialName = EnsureRadialShading(shadings, shape.FillRadialGradient, isOpacityData);
            RegisterGradientAlphaBounds(shadings, radialName, shape, xShape, bottomY, localCoordinates);
            return radialName;
        }
        OfficeLinearGradient? gradient = shape.FillGradient;
        if (gradient == null) return null;

        double originX = localCoordinates ? 0D : xShape;
        double originY = localCoordinates ? 0D : bottomY;
        OfficeLinearGradient projected = gradient.TransformCoordinates(
            new OfficeTransform(shape.Width, 0D, 0D, localCoordinates ? shape.Height : -shape.Height,
                originX, localCoordinates ? 0D : originY + shape.Height));
        string name = EnsureAxialShading(shadings, gradient,
            projected.StartX, projected.StartY, projected.EndX, projected.EndY, isOpacityData);
        RegisterGradientAlphaBounds(shadings, name, shape, xShape, bottomY, localCoordinates);
        return name;
    }

    private static string EnsureAxialShading(
        System.Collections.Generic.IList<PageShading> shadings,
        OfficeLinearGradient gradient,
        double x0,
        double y0,
        double x1,
        double y1,
        bool isOpacityData) {
        IReadOnlyList<OfficeGradientStop> stops = PdfThemeColors.Literal(gradient.Stops);
        for (int index = 0; index < shadings.Count; index++) {
            PageShading existing = shadings[index];
            if (existing.IsOpacityData == isOpacityData && existing.InterpolateAlphaSeparately == gradient.InterpolateAlphaSeparately && existing.ColorInterpolation == gradient.ColorInterpolation && existing.MatchesAxial(x0, y0, x1, y1, stops)) return existing.Name;
        }

        string name = "SH" + (shadings.Count + 1).ToString(CultureInfo.InvariantCulture);
        shadings.Add(new PageShading {
            Name = name,
            IsOpacityData = isOpacityData,
            Stops = new System.Collections.Generic.List<OfficeGradientStop>(stops),
            ColorInterpolation = gradient.ColorInterpolation,
            InterpolateAlphaSeparately = gradient.InterpolateAlphaSeparately,
            X0 = x0,
            Y0 = y0,
            X1 = x1,
            Y1 = y1
        });
        return name;
    }

    private static string EnsureRadialShading(
        System.Collections.Generic.IList<PageShading> shadings,
        OfficeRadialGradient gradient,
        bool isOpacityData) {
        IReadOnlyList<OfficeGradientStop> stops = PdfThemeColors.Literal(gradient.Stops);
        OfficeColor? outsideColor = gradient.OutsideColor is { } outside ? PdfThemeColors.Literal(outside) : null;
        bool elliptical = !gradient.EndRadiusX.Equals(gradient.EndRadiusY);
        // Put the end focus at the coordinate origin. Large native brush maps
        // otherwise subtract nearly equal numbers in a consumer's float matrix,
        // erasing a small painted region even when the PDF numbers are precise.
        double x0 = elliptical ? (gradient.StartX - gradient.EndX) / gradient.EndRadiusX : gradient.StartX - gradient.EndX;
        double y0 = elliptical ? (gradient.EndY - gradient.StartY) / gradient.EndRadiusY : gradient.EndY - gradient.StartY;
        double r0 = elliptical ? gradient.StartRadiusX / gradient.EndRadiusX : gradient.StartRadius;
        double x1 = 0D;
        double y1 = 0D;
        double r1 = elliptical ? 1D : gradient.EndRadius;
        for (int index = 0; index < shadings.Count; index++) {
            PageShading existing = shadings[index];
            if (existing.IsOpacityData == isOpacityData && existing.InterpolateAlphaSeparately == gradient.InterpolateAlphaSeparately && existing.SpreadMode == gradient.SpreadMode && existing.ColorInterpolation == gradient.ColorInterpolation && existing.MatchesRadial(x0, y0, r0, x1, y1, r1, stops, outsideColor)) return existing.Name;
        }

        string name = "SH" + (shadings.Count + 1).ToString(CultureInfo.InvariantCulture);
        shadings.Add(new PageShading {
            Name = name,
            IsOpacityData = isOpacityData,
            IsRadial = true,
            SpreadMode = gradient.SpreadMode,
            OutsideColor = outsideColor,
            Stops = new System.Collections.Generic.List<OfficeGradientStop>(stops),
            ColorInterpolation = gradient.ColorInterpolation,
            InterpolateAlphaSeparately = gradient.InterpolateAlphaSeparately,
            X0 = x0,
            Y0 = y0,
            R0 = r0,
            X1 = x1,
            Y1 = y1,
            R1 = r1
        });
        return name;
    }

    private static void ApplyRadialGradientTransform(
        ContentStreamBuilder content,
        OfficeIMO.Drawing.OfficeShape shape,
        double x,
        double y,
        bool localCoordinates = false) {
        var transform = RadialShadingTransform(shape, x, y, localCoordinates);
        content.TransformMatrix(transform.M11, transform.M12, transform.M21, transform.M22, transform.OffsetX, transform.OffsetY, preciseCoordinates: true);
    }

    private static OfficeTransform RadialShadingTransform(OfficeShape shape, double x, double y, bool localCoordinates) {
        OfficeRadialGradient gradient = shape.FillRadialGradient!;
        var coordinates = gradient.EndRadiusX.Equals(gradient.EndRadiusY)
            ? new OfficeTransform(1D, 0D, 0D, -1D, gradient.EndX, gradient.EndY)
            : new OfficeTransform(gradient.EndRadiusX, 0D, 0D, -gradient.EndRadiusY, gradient.EndX, gradient.EndY);
        return coordinates.Then(gradient.CoordinateTransform).Then(new OfficeTransform(
            shape.Width, 0D, 0D, localCoordinates ? shape.Height : -shape.Height,
            x, localCoordinates ? 0D : y + shape.Height));
    }
}
