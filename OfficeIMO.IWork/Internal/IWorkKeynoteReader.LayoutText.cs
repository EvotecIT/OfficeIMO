using OfficeIMO.IWork.Internal;

namespace OfficeIMO.IWork;

internal static partial class IWorkKeynoteReader {
    private static bool IsPlainLayoutTextBox(IWorkObjectIndex index, IWorkArchiveRecord record,
        IWorkWireMessage drawable) {
        IWorkWireMessage info = index.Message(record);
        IWorkWireMessage? shape = IWorkObjectIndex.TryGetMessage(info, 1);
        IWorkGeometry? frame = IWorkDrawingReader.ReadGeometry(drawable, out bool geometryComplete);
        if (info.TotalFieldCount != info.FieldCount(1) + info.FieldCount(2) + info.FieldCount(4) + info.FieldCount(6)
            || info.FieldCount(6) != 1 || info.GetUnsigned(6) != 1
            || !IWorkStrokeReader.ValidScalar(info, 2, IWorkWireKind.Bytes)
            || !IWorkStrokeReader.ValidScalar(info, 4, IWorkWireKind.Bytes)
            || !geometryComplete || frame is not { WidthPoints: > 0 }
            || !IWorkKeynoteImageCropReader.IsUntransformed(drawable, frame, allowAutoHeight: true)
            || !IWorkDrawingReader.HasPlainDrawableMetadata(index, drawable)
            || shape == null || shape.TotalFieldCount != shape.FieldCount(1) + shape.FieldCount(2)
                + shape.FieldCount(3) + shape.FieldCount(6)
            || !IWorkStrokeReader.ValidScalar(shape, 6, IWorkWireKind.Fixed32)
            || shape.GetFloat(6).GetValueOrDefault() != 0
            || !IWorkKeynoteImageCropReader.IsRectanglePathSource(IWorkObjectIndex.TryGetMessage(shape, 3))
            || ReferenceIdentifier(IWorkObjectIndex.TryGetMessage(shape, 2)) is not ulong styleId
            || index.Find(styleId) is not { MessageType: 2025 } styleRecord) {
            return false;
        }

        IWorkWireMessage style;
        try {
            style = index.Message(styleRecord);
        } catch (InvalidDataException exception) when (!IWorkProtobuf.IsLimitException(exception)) {
            return false;
        }
        IWorkWireMessage? shapeStyle = IWorkObjectIndex.TryGetMessage(style, 1);
        IWorkWireMessage? styleMetadata = shapeStyle == null ? null : IWorkObjectIndex.TryGetMessage(shapeStyle, 1);
        IWorkWireMessage? appearance = shapeStyle == null ? null : IWorkObjectIndex.TryGetMessage(shapeStyle, 11);
        if (!IsPlainStyleEnvelope(style) || shapeStyle == null || !IsPlainStyleEnvelope(shapeStyle)
            || styleMetadata == null || styleMetadata.TotalFieldCount != styleMetadata.FieldCount(1)
                + styleMetadata.FieldCount(2) + styleMetadata.FieldCount(5)
            || appearance == null
            || appearance.TotalFieldCount != Enumerable.Range(1, 7).Sum(appearance.FieldCount)
            || !IsEmptyAppearance(appearance, 1) || !IsEmptyAppearance(appearance, 5)
            || !IsEmptyAppearance(appearance, 6) || !IsEmptyAppearance(appearance, 7)
            || !IWorkStrokeReader.ValidScalar(appearance, 3, IWorkWireKind.Fixed32)
            || appearance.GetFloat(3) != 1
            || IWorkObjectIndex.TryGetMessage(appearance, 2) is not { } stroke
            || !IWorkStrokeReader.IsInvisible(stroke)) {
            return false;
        }
        return !appearance.HasField(4) || IWorkObjectIndex.TryGetMessage(appearance, 4) is { } shadow
            && IWorkStrokeReader.ValidScalar(shadow, 6, IWorkWireKind.Varint) && shadow.GetUnsigned(6) == 0;
    }

    private static bool IsEmptyAppearance(IWorkWireMessage properties, int field) =>
        !properties.HasField(field) || IWorkObjectIndex.TryGetMessage(properties, field) is { TotalFieldCount: 0 };

    private static bool IsPlainStyleEnvelope(IWorkWireMessage style) =>
        style.TotalFieldCount == style.FieldCount(1) + style.FieldCount(10) + style.FieldCount(11)
        && IWorkStrokeReader.ValidScalar(style, 10, IWorkWireKind.Varint);
}
