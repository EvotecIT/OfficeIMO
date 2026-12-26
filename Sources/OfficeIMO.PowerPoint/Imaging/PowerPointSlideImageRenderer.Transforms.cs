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
        if (frameTransform.HasTransform) {
            if (!TryGetBounds(groupShape, drawing, diagnostics, mapping, out double left, out double top, out double width, out double height)) {
                return;
            }

            var groupDrawing = new OfficeDrawing(Math.Max(1D, drawing.Width - left), Math.Max(1D, drawing.Height - top));
            groupDrawing.Fonts.AddRange(drawing.Fonts);
            PowerPointShapeBoundsMapping localChildMapping = CreateGroupLocalChildMapping(transform, mapping, hasTransform: true);
            AddSlideContent(groupShape.OwnerSlide.GetGroupChildren(groupShape, shown: true), groupDrawing, diagnostics,
                localChildMapping, colorScheme, options, imageBudget, groupDepth + 1, token);

            try {
                OfficeImageFrameTransform groupFrameTransform = PowerPointGroupGeometry.CreateFrameTransform(transform, left, top, width, height);
                if (RequiresGroupClip(groupDrawing, width, height)) {
                    drawing.AddClippedDrawing(groupDrawing, left, top, OfficeClipPath.Rectangle(width, height), groupFrameTransform);
                } else {
                    drawing.AddDrawing(groupDrawing, left, top, groupFrameTransform);
                }
            } catch (ArgumentOutOfRangeException) {
                AddUnsupportedShapeDiagnostic(diagnostics, groupShape, "Skipped a PowerPoint group shape because its transformed Drawing content would exceed the slide canvas.");
            }

            return;
        }

        if (TryGetBounds(groupShape, drawing, diagnostics, mapping, out double clipLeft, out double clipTop, out double clipWidth, out double clipHeight)) {
            var groupDrawing = new OfficeDrawing(Math.Max(1D, drawing.Width - clipLeft), Math.Max(1D, drawing.Height - clipTop));
            groupDrawing.Fonts.AddRange(drawing.Fonts);
            PowerPointShapeBoundsMapping localChildMapping = CreateGroupLocalChildMapping(transform, mapping, hasTransform: false);
            AddSlideContent(groupShape.OwnerSlide.GetGroupChildren(groupShape, shown: true), groupDrawing, diagnostics,
                localChildMapping, colorScheme, options, imageBudget, groupDepth + 1, token);
            if (RequiresGroupClip(groupDrawing, clipWidth, clipHeight)) {
                drawing.AddClippedDrawing(groupDrawing, clipLeft, clipTop, OfficeClipPath.Rectangle(clipWidth, clipHeight));
            } else {
                drawing.AddDrawing(groupDrawing, clipLeft, clipTop);
            }
            return;
        }

        PowerPointShapeBoundsMapping childMapping = CreateGroupChildMapping(transform, mapping);
        AddSlideContent(groupShape.OwnerSlide.GetGroupChildren(groupShape, shown: true), drawing, diagnostics,
            childMapping, colorScheme, options, imageBudget, groupDepth + 1, token);
    }

    private static bool RequiresGroupClip(OfficeDrawing groupDrawing, double width, double height) {
        for (int i = 0; i < groupDrawing.Elements.Count; i++) {
            OfficeDrawingElement element = groupDrawing.Elements[i];
            if (element is OfficeDrawingShape shape) {
                if (shape.X < 0D || shape.Y < 0D || shape.X + shape.Shape.Width > width || shape.Y + shape.Shape.Height > height) {
                    return true;
                }
            } else if (element is OfficeDrawingText text) {
                if (text.X < 0D || text.Y < 0D || text.X + text.Width > width || text.Y + text.Height > height) {
                    return true;
                }
            } else if (element is OfficeDrawingRichText richText) {
                if (richText.X < 0D || richText.Y < 0D || richText.X + richText.Width > width || richText.Y + richText.Height > height) {
                    return true;
                }
            } else if (element is OfficeDrawingImage image) {
                (double left, double top, double right, double bottom) = image.Projection.GetDestinationBounds();
                if (left < 0D || top < 0D || right > width || bottom > height) {
                    return true;
                }
            } else if (element is OfficeDrawingGroup group) {
                if (group.X < 0D || group.Y < 0D || group.X + group.ClipPath.Width > width || group.Y + group.ClipPath.Height > height) {
                    return true;
                }
            }
        }

        return false;
    }

    private static void ApplyShapeTransform(OfficeShape target, PowerPointShape source, double width, double height) {
        double rotation = source.Rotation ?? 0D;
        bool flipHorizontal = source.HorizontalFlip == true;
        bool flipVertical = source.VerticalFlip == true;
        var transform = new OfficeImageFrameTransform(
            rotation,
            width / 2D,
            height / 2D,
            flipHorizontal,
            flipVertical);
        if (transform.HasTransform) {
            target.Transform = transform.CreateDestinationTransform();
        }
    }

    private static bool TryGetBounds(PowerPointShape shape, OfficeDrawing drawing, List<OfficeDiagnostic> diagnostics, PowerPointShapeBoundsMapping mapping, out double left, out double top, out double width, out double height) {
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

        if (width <= 0D ||
            height <= 0D ||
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
        PowerPointShapeBoundsMapping parentMapping, bool hasTransform) {
        bool hasTransformedAncestor = parentMapping.HasTransformedAncestor || hasTransform;
        if (!PowerPointGroupGeometry.TryGetChildMapping(transform, out var child)) {
            return parentMapping.WithTransformedAncestor(hasTransformedAncestor);
        }

        return new PowerPointShapeBoundsMapping(
            parentMapping.MapWidth(child.OffsetX),
            parentMapping.MapHeight(child.OffsetY),
            parentMapping.MapWidth(child.ScaleX),
            parentMapping.MapHeight(child.ScaleY),
            hasTransformedAncestor);
    }

    private static bool HasUnsupportedTransform(PowerPointShape shape) {
        double rotation = shape.Rotation ?? 0D;
        return Math.Abs(rotation) > 0.000001D || shape.HorizontalFlip == true || shape.VerticalFlip == true;
    }
}
