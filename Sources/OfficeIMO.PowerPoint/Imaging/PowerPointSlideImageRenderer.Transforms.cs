using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

internal static partial class PowerPointSlideImageRenderer {
    private static void AddGroupShape(OfficeDrawing drawing, PowerPointGroupShape groupShape,
        List<OfficeDiagnostic> diagnostics, PowerPointShapeBoundsMapping mapping,
        OfficeXmlNode colorScheme, PowerPointImageExportOptions options,
        PowerPointEmbeddedImageReadBudget imageBudget, int groupDepth, CancellationToken token = default) {
        if (options.MaxGroupShapeDepth is int maxDepth && groupDepth >= maxDepth) {
            diagnostics.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Warning,
                OfficeDiagnosticCodes.GroupDepthLimit, "Skipped nested PowerPoint group content because MaxGroupShapeDepth was reached.",
                DescribeShape(groupShape), OfficeConversionLossKind.Omission));
            return;
        }
        if (groupShape.OwnerSlide == null) {
            AddUnsupportedShapeDiagnostic(diagnostics, groupShape, "Skipped a PowerPoint group shape because its owning slide context could not be resolved.");
            return;
        }

        OfficeXmlNode transform = PowerPointGroupGeometry.FindTransform(groupShape.XmlElement);
        OfficeImageFrameTransform frameTransform = PowerPointGroupGeometry.CreateFrameTransform(transform, 0D, 0D, 0D, 0D);
        if (TryGetBounds(groupShape, drawing, diagnostics, mapping, out double left, out double top, out double width, out double height)) {
            var groupDrawing = new OfficeDrawing(Math.Max(1D, drawing.Width - left), Math.Max(1D, drawing.Height - top));
            groupDrawing.Fonts.AddRange(drawing.Fonts);
            groupDrawing.TextShapingProvider = drawing.TextShapingProvider;
            groupDrawing.TextShapingLanguage = drawing.TextShapingLanguage;
            PowerPointShapeBoundsMapping localChildMapping = CreateGroupLocalChildMapping(transform, mapping, frameTransform.HasTransform, left, top);
            AddSlideContent(groupShape.OwnerSlide.GetGroupChildren(groupShape, shown: true), groupDrawing, diagnostics,
                localChildMapping, colorScheme, options, imageBudget, groupDepth + 1, token);

            OfficeXmlNode effects = groupShape.XmlElement.Child(Pml, "grpSpPr").Child(D, "effectLst");
            OfficeImageFrameTransform turn = PowerPointGroupGeometry.CreateFrameTransform(transform, 0D, 0D, width, height);
            if (effects.IsNone || effects.FirstChild.IsNone) {
                drawing.AddDrawingForClippedRendering(groupDrawing, left, top, PowerPointGroupGeometry.CreateFrameTransform(transform, left, top, width, height));
                return;
            }
            var turned = new OfficeDrawing(width, height);
            turned.AddDrawingForClippedRendering(groupDrawing, 0D, 0D, turn);
            var result = new OfficeDrawing(width, height);
            AddDrawingEffects(result, turned, null, effects, default, groupShape, width, height, turn.RotationDegrees,
                CreatePaintContext(left, top, diagnostics, mapping, imageBudget, token));
            drawing.AddDrawingForClippedRendering(result, left, top, null);
            return;
        }

        PowerPointShapeBoundsMapping childMapping = CreateGroupChildMapping(transform, mapping);
        AddSlideContent(groupShape.OwnerSlide.GetGroupChildren(groupShape, shown: true), drawing, diagnostics,
            childMapping, colorScheme, options, imageBudget, groupDepth + 1, token);
    }

    private static bool TryGetBounds(PowerPointShape shape, OfficeDrawing drawing, List<OfficeDiagnostic> diagnostics, PowerPointShapeBoundsMapping mapping, out double left, out double top, out double width, out double height, bool allowLine = false) {
        if (!shape.TryGetExportBoundsPoints(out left, out top, out width, out height)) {
            diagnostics.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Warning,
                OfficeDiagnosticCodes.InvalidShapeBounds,
                "Skipped a PowerPoint shape because its bounds are outside the slide drawing canvas.",
                DescribeShape(shape), OfficeConversionLossKind.Omission));
            return false;
        }

        left = mapping.MapX(left);
        top = mapping.MapY(top);
        width = mapping.MapWidth(width);
        height = mapping.MapHeight(height);
        // Converting lengths to points can move a shape that touches the slide edge just outside it.
        const double Rounding = 0.01D;
        if (left < 0D && left > -Rounding) left = 0D;
        if (top < 0D && top > -Rounding) top = 0D;
        if (left + width > drawing.Width && left + width < drawing.Width + Rounding) width = drawing.Width - left;
        if (top + height > drawing.Height && top + height < drawing.Height + Rounding) height = drawing.Height - top;

        if (width < 0D || height < 0D ||
            (allowLine ? width == 0D && height == 0D : width == 0D || height == 0D) ||
            left < 0D ||
            top < 0D ||
            left + width > drawing.Width ||
            top + height > drawing.Height) {
            diagnostics.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Warning,
                OfficeDiagnosticCodes.InvalidShapeBounds,
                "Skipped a PowerPoint shape because its bounds are outside the slide drawing canvas.",
                DescribeShape(shape), OfficeConversionLossKind.Omission));
            return false;
        }

        return true;
    }

    private static PowerPointShapeBoundsMapping CreateGroupChildMapping(OfficeXmlNode transform, PowerPointShapeBoundsMapping parentMapping) {
        if (!PowerPointGroupGeometry.TryGetOrigin(transform, out double left, out double top)
            || !PowerPointGroupGeometry.TryGetChildMapping(transform, out var child)) {
            return parentMapping;
        }

        PowerPointShapeBoundsMapping groupMapping = new PowerPointShapeBoundsMapping(
            left + child.OffsetX, top + child.OffsetY, child.ScaleX, child.ScaleY);
        return parentMapping.Compose(groupMapping);
    }

    private static PowerPointShapeBoundsMapping CreateGroupLocalChildMapping(OfficeXmlNode transform,
        PowerPointShapeBoundsMapping parentMapping, bool hasTransform, double left, double top) {
        bool hasTransformedAncestor = parentMapping.HasTransformedAncestor || hasTransform;
        if (!PowerPointGroupGeometry.TryGetChildMapping(transform, out var child)) {
            return parentMapping.WithTransformedAncestor(hasTransformedAncestor);
        }

        return new PowerPointShapeBoundsMapping(
            parentMapping.MapWidth(child.OffsetX),
            parentMapping.MapHeight(child.OffsetY),
            parentMapping.MapWidth(child.ScaleX),
            parentMapping.MapHeight(child.ScaleY),
            hasTransformedAncestor, parentMapping.OriginX + left, parentMapping.OriginY + top);
    }

    private static bool HasUnsupportedTransform(PowerPointShape shape) {
        double rotation = shape.Rotation ?? 0D;
        return Math.Abs(rotation) > 0.000001D || shape.HorizontalFlip == true || shape.VerticalFlip == true;
    }
}
