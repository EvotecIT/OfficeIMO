using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

internal static partial class PowerPointSlideImageRenderer {
    private static void AddAutoShape(OfficeDrawing drawing, PowerPointShape shape, List<OfficeDiagnostic> diagnostics, PowerPointShapeBoundsMapping mapping,
        PowerPointEmbeddedImageReadBudget imageBudget, CancellationToken token) {
        if (!TryGetBounds(shape, drawing, diagnostics, mapping, out double left, out double top, out double width, out double height, allowLine: IsLineShape(shape))) {
            return;
        }

        PowerPointShapePaintContext context = CreatePaintContext(left, top, diagnostics, mapping, imageBudget, token);
        if (CreateShapeDrawing(shape, width, height, context, out string? reason) is { } content) drawing.AddDrawingForClippedRendering(content, left, top, null);
        else AddUnsupportedShapeDiagnostic(diagnostics, shape, "Skipped a PowerPoint shape because " + reason + ".");
    }

    private static PowerPointShapePaintContext CreatePaintContext(double left, double top, List<OfficeDiagnostic> diagnostics, PowerPointShapeBoundsMapping mapping,
        PowerPointEmbeddedImageReadBudget imageBudget, CancellationToken token) =>
        new(diagnostics, imageBudget.Read, imageBudget.Recolor) {
            X = mapping.OriginX + left, Y = mapping.OriginY + top, ScaleX = mapping.MapHorizontalLength(1D), ScaleY = mapping.MapVerticalLength(1D),
            HasTransformedAncestor = mapping.HasTransformedAncestor, ImageCodec = imageBudget.ImageCodec, CancellationToken = token
        };

    /// <summary>The surroundings of a shape for an export that places it itself, with the stretch and turn of its groups.</summary>
    internal static PowerPointShapePaintContext CreatePaintContext(PowerPointShape shape, double left, double top, List<OfficeDiagnostic> diagnostics,
        Func<PowerPointPartRef, byte[]?> readImage, CancellationToken token, Func<byte[], OfficePictureColorEffects, CancellationToken, byte[]?>? recolor = null) {
        var context = new PowerPointShapePaintContext(diagnostics, readImage, recolor) { X = left, Y = top, CancellationToken = token };
        for (OfficeXmlNode group = shape.XmlElement.Parent; !group.IsNone; group = group.Parent) {
            if (!group.Is(Pml, "grpSp")) continue;
            OfficeXmlNode transform = PowerPointGroupGeometry.FindTransform(group);
            context.HasTransformedAncestor |= PowerPointGroupGeometry.CreateFrameTransform(transform, 0D, 0D, 0D, 0D).HasTransform;
            if (!PowerPointGroupGeometry.TryGetChildMapping(transform, out var map) || !(map.ScaleX > 0D && map.ScaleY > 0D)) continue;
            context.ScaleX *= map.ScaleX;
            context.ScaleY *= map.ScaleY;
        }
        return context;
    }

    /// <summary>
    /// Draws the shadow and glow of a group, which lie below its content, for an export that draws the content itself, or the whole group.
    /// Null when the group has none.
    /// </summary>
    internal static OfficeDrawing? CreateGroupEffectsDrawing(PowerPointGroupShape group, double width, double height, PowerPointShapePaintContext context,
        PowerPointImageExportOptions options, PowerPointEmbeddedImageReadBudget imageBudget, int groupDepth, PowerPointDrawnPart drawn = PowerPointDrawnPart.EffectsBelow) {
        OfficeXmlNode effects = group.XmlElement.Child(Pml, "grpSpPr").Child(D, "effectLst");
        if (effects.IsNone || effects.FirstChild.IsNone || group.OwnerSlide == null) return null;
        OfficeXmlNode transform = PowerPointGroupGeometry.FindTransform(group.XmlElement);
        OfficeImageFrameTransform turn = PowerPointGroupGeometry.CreateFrameTransform(transform, 0D, 0D, width, height);
        var mapping = PowerPointGroupGeometry.TryGetChildMapping(transform, out var child) && child.Width > 0D && child.Height > 0D
            ? new PowerPointShapeBoundsMapping(child.OffsetX * width / child.Width, child.OffsetY * height / child.Height,
                child.ScaleX * width / child.Width, child.ScaleY * height / child.Height, turn.HasTransform || context.HasTransformedAncestor, context.X, context.Y)
            : PowerPointShapeBoundsMapping.Identity;
        // The content reports its own gaps when it is drawn, but a picture that takes the place of the group must not have any.
        var gaps = new List<OfficeDiagnostic>();
        var content = new OfficeDrawing(width, height);
        AddSlideContent(group.OwnerSlide.GetGroupChildren(group, shown: true), content, gaps, mapping,
            GetSlideColorScheme(group.OwnerSlide), options, imageBudget, groupDepth + 1, context.CancellationToken);
        if (drawn == PowerPointDrawnPart.All && gaps.Any(static gap => gap.LossKind == OfficeConversionLossKind.Omission)) return null;
        var turned = new OfficeDrawing(width, height).AddDrawingForClippedRendering(content, 0D, 0D, turn);
        var result = new OfficeDrawing(width, height);
        AddDrawingEffects(result, turned, null, effects, default, group, width, height, turn.RotationDegrees, context, drawn);
        return result.Elements.Count == 0 ? null : result;
    }

    /// <summary>Whether a shape is a line, which has no height or no width when it is straight.</summary>
    internal static bool IsLineShape(PowerPointShape shape) =>
        shape is PowerPointConnector || GetAutoShapePresetName(shape) is "line" or "lineInv" or "straightConnector1"
            or "bentConnector2" or "bentConnector3" or "bentConnector4" or "bentConnector5"
            or "curvedConnector2" or "curvedConnector3" or "curvedConnector4" or "curvedConnector5";

    /// <summary>The preset outline the shape shows, its own or that of the placeholder it follows.</summary>
    internal static string? GetAutoShapePresetName(PowerPointShape shape) =>
        shape.GeometryPropertiesForExport().Child(D, "prstGeom").Attribute("prst");
}
