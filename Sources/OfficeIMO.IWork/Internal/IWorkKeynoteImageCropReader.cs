using OfficeIMO.Drawing;

namespace OfficeIMO.IWork.Internal;

internal static class IWorkKeynoteImageCropReader {
    private const uint MaskArchive = 3006;
    private const uint MediaStyleArchive = 3016;
    private const ulong UnflippedGeometryFlags = 3;

    internal static bool TryRead(IWorkObjectIndex index, IWorkArchiveRecord imageRecord,
        IWorkWireMessage image, IWorkWireMessage imageDrawable, IWorkGeometry imageFrame,
        int pixelWidth, int pixelHeight, out IWorkGeometry? visibleFrame, out OfficeImageSourceCrop crop) {
        visibleFrame = null;
        crop = default;
        if (!IsUntransformed(imageDrawable, imageFrame) || !IsPlainRaster(index, image, imageDrawable,
                pixelWidth, pixelHeight)
            || index.Dereference(image, 5) is not { MessageType: MaskArchive } maskRecord) {
            return false;
        }

        IWorkWireMessage mask;
        try {
            mask = index.Message(maskRecord);
        } catch (InvalidDataException exception) when (!IWorkProtobuf.IsLimitException(exception)) {
            return false;
        }
        IWorkWireMessage? drawable = IWorkObjectIndex.TryGetMessage(mask, 1);
        if (drawable == null || mask.TotalFieldCount != 2
            || !HasOnlyFields(drawable, 1, 2, 3, 5, 7, 12, 13)
            || index.Dereference(drawable, 2)?.Identifier != imageRecord.Identifier) {
            return false;
        }
        IWorkGeometry? viewport = IWorkDrawingReader.ReadGeometry(drawable, out bool complete, requirePositiveSize: true);
        if (!complete || viewport == null || !IsUntransformed(drawable, viewport)
            || !IsRectanglePathSource(IWorkObjectIndex.TryGetMessage(mask, 2), viewport.WidthPoints, viewport.HeightPoints)) {
            return false;
        }

        // The mask offset is relative to the uncropped image frame, which can extend off the slide.
        double left = viewport.LeftPoints;
        double top = viewport.TopPoints;
        double right = imageFrame.WidthPoints - left - viewport.WidthPoints;
        double bottom = imageFrame.HeightPoints - top - viewport.HeightPoints;
        if (left < 0 || top < 0 || right < 0 || bottom < 0
            || viewport.WidthPoints / imageFrame.WidthPoints < OfficeImageSourceCrop.MinimumVisibleRatio
            || viewport.HeightPoints / imageFrame.HeightPoints < OfficeImageSourceCrop.MinimumVisibleRatio) {
            return false;
        }
        crop = OfficeImageSourceCrop.FromStrictFractions(left / imageFrame.WidthPoints,
            top / imageFrame.HeightPoints, right / imageFrame.WidthPoints, bottom / imageFrame.HeightPoints);
        visibleFrame = new IWorkGeometry(imageFrame.LeftPoints + left, imageFrame.TopPoints + top,
            viewport.WidthPoints, viewport.HeightPoints, 0);
        return true;
    }

    internal static bool IsUntransformed(IWorkWireMessage drawable, IWorkGeometry frame, bool allowAutoHeight = false) {
        IWorkWireMessage? geometry = IWorkObjectIndex.TryGetMessage(drawable, 1);
        ulong expectedFlags = allowAutoHeight && frame.HeightPoints == 0 ? 1UL : UnflippedGeometryFlags;
        return frame.RotationDegrees == 0 && geometry != null
            && HasOnlyFields(geometry, 1, 2, 3, 4)
            && IWorkStrokeReader.ValidScalar(geometry, 3, IWorkWireKind.Varint)
            && geometry.GetUnsigned(3) == expectedFlags
            && ReadPoint(IWorkObjectIndex.TryGetMessage(geometry, 1), frame.LeftPoints, frame.TopPoints)
            && ReadPoint(IWorkObjectIndex.TryGetMessage(geometry, 2), frame.WidthPoints, frame.HeightPoints);
    }

    internal static bool IsRectanglePathSource(IWorkWireMessage? pathSource, double? frameWidth = null, double? frameHeight = null) {
        if (pathSource == null || !HasOnlyFields(pathSource, 1, 2, 5)
            || !IsZeroFlag(pathSource, 1) || !IsZeroFlag(pathSource, 2)) {
            return false;
        }
        IWorkWireMessage? bezier = IWorkObjectIndex.TryGetMessage(pathSource, 5);
        IWorkWireMessage? size = bezier == null ? null : IWorkObjectIndex.TryGetMessage(bezier, 2);
        double width = size?.GetFloat(1) ?? 0;
        double height = size?.GetFloat(2) ?? 0;
        return bezier != null && HasOnlyFields(bezier, 2, 3) && ReadPoint(size, width, height)
            && width > 0 && height > 0 && !double.IsInfinity(width) && !double.IsInfinity(height)
            && (!frameWidth.HasValue || width == frameWidth.Value) && (!frameHeight.HasValue || height == frameHeight.Value)
            && IsRectanglePath(IWorkObjectIndex.TryGetMessage(bezier, 3), frameWidth, frameHeight);
    }

    private static bool IsRectanglePath(IWorkWireMessage? path, double? expectedWidth, double? expectedHeight) {
        if (path == null || path.TotalFieldCount is not (5 or 6)
            || path.TotalFieldCount != path.FieldCount(1)) {
            return false;
        }
        IReadOnlyList<IWorkWireMessage> elements = IWorkObjectIndex.TryGetMessages(path, 1);
        if (elements.Count != path.TotalFieldCount) return false;
        // Text boxes can use a normalized rectangular path with a separate native frame size.
        IWorkWireMessage? corner = IWorkObjectIndex.TryGetMessage(elements[2], 2);
        double width = expectedWidth ?? corner?.GetFloat(1) ?? 0;
        double height = expectedHeight ?? corner?.GetFloat(2) ?? 0;
        return width > 0 && height > 0 && !double.IsInfinity(width) && !double.IsInfinity(height)
            && IsPathPoint(elements[0], 1, 0, 0) // move
            && IsPathPoint(elements[1], 2, width, 0) // lines
            && IsPathPoint(elements[2], 2, width, height)
            && IsPathPoint(elements[3], 2, 0, height)
            && elements[4].TotalFieldCount == 1 && elements[4].GetUnsigned(1) == 5 // close
            && (elements.Count == 5 || IsPathPoint(elements[5], 1, 0, 0));
    }

    private static bool IsPathPoint(IWorkWireMessage element, ulong command, double x, double y) =>
        element.TotalFieldCount == 2 && element.FieldCount(1) == 1 && element.GetUnsigned(1) == command
        && ReadPoint(IWorkObjectIndex.TryGetMessage(element, 2), x, y);

    private static bool ReadPoint(IWorkWireMessage? point, double x, double y) =>
        point != null && point.TotalFieldCount == 2 && point.FieldCount(1) == 1 && point.FieldCount(2) == 1
        && point.GetFloat(1) == x && point.GetFloat(2) == y;

    internal static bool IsPlainRaster(IWorkObjectIndex index, IWorkWireMessage image,
        IWorkWireMessage drawable, int pixelWidth, int pixelHeight) {
        // Exclude alternate media, image adjustments, Instant Alpha, background removal, and pencil annotations.
        if (!HasOnlyFields(image, 1, 3, 4, 5, 7, 9, 11, 12, 18, 19, 20)
            || !IsZeroFlag(image, 7) || !IsZeroFlag(image, 18)
            || !IWorkDrawingReader.HasPlainDrawableMetadata(index, drawable)
            || !ReadPoint(IWorkObjectIndex.TryGetMessage(image, 9), pixelWidth, pixelHeight)
            || image.HasField(19) && !IsRectanglePath(IWorkObjectIndex.TryGetMessage(image, 19), pixelWidth, pixelHeight)) {
            return false;
        }
        if (!image.HasField(3)) return true;
        if (index.Dereference(image, 3) is not { MessageType: MediaStyleArchive } styleRecord) return false;
        IWorkWireMessage style;
        try {
            style = index.Message(styleRecord);
        } catch (InvalidDataException exception) when (!IWorkProtobuf.IsLimitException(exception)) {
            return false;
        }
        IWorkWireMessage? metadata = IWorkObjectIndex.TryGetMessage(style, 1);
        IWorkWireMessage? properties = IWorkObjectIndex.TryGetMessage(style, 11);
        if (metadata == null || !HasOnlyFields(metadata, 1, 2, 5)
            || !HasOnlyFields(style, 1, 10, 11) || properties == null || !HasOnlyFields(properties, 1, 2, 3, 4)
            || !IWorkStrokeReader.ValidScalar(properties, 2, IWorkWireKind.Fixed32)
            || properties.GetFloat(2) != 1) {
            return false;
        }
        return IWorkObjectIndex.TryGetMessage(properties, 1) is { } stroke && IWorkStrokeReader.IsInvisible(stroke)
            && IWorkObjectIndex.TryGetMessage(properties, 3) is { } shadow
            && IWorkStrokeReader.ValidScalar(shadow, 6, IWorkWireKind.Varint) && shadow.GetUnsigned(6) == 0
            && IWorkObjectIndex.TryGetMessage(properties, 4) is { TotalFieldCount: 0 };
    }

    private static bool HasOnlyFields(IWorkWireMessage message, params int[] fields) =>
        message.TotalFieldCount == fields.Sum(message.FieldCount);

    private static bool IsZeroFlag(IWorkWireMessage message, int field) =>
        IWorkStrokeReader.ValidScalar(message, field, IWorkWireKind.Varint) && message.GetUnsigned(field).GetValueOrDefault() == 0;
}
