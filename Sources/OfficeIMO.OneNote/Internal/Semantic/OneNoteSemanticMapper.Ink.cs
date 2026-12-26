using OfficeIMO.Drawing;

namespace OfficeIMO.OneNote;

internal static partial class OneNoteSemanticMapper {
    private sealed class InkRecognitionValue {
        internal InkRecognitionValue(IReadOnlyList<string> alternatives, uint? languageId) {
            Alternatives = alternatives;
            LanguageId = languageId;
        }
        internal IReadOnlyList<string> Alternatives { get; }
        internal uint? LanguageId { get; }
    }

    private static OneNoteInk BuildInk(
        OneNoteMaterializedObjectSpace space,
        OneNoteRevisionStoreObject container,
        OneNoteLoadOptions options,
        int depth,
        PlacedObjects placed,
        bool nested = false) {
        var ink = new OneNoteInk { Id = container.Id, Layout = ReadLayout(container) };
        OneNoteExtendedGuid? inkDataId = GetReferences(container, OneNoteSchema.InkData).FirstOrDefault();
        if (inkDataId != null) {
            ink.InkDataObjectId = inkDataId;
            OneNoteRevisionStoreObject? inkData = space.GetObject(inkDataId);
            if (inkData != null && inkData.Jcid.Value == OneNoteSchema.JcidInkDataNode) {
                byte[]? boundingBox = ReadData(inkData, OneNoteSchema.InkBoundingBox);
                ink.PreservedInkBoundingBox = boundingBox == null ? null : (byte[])boundingBox.Clone();
                double scaleX = ReadFloat(container, OneNoteSchema.InkScalingX) ?? 1D;
                double scaleY = ReadFloat(container, OneNoteSchema.InkScalingY) ?? 1D;
                ink.PreservedInkScaleX = scaleX;
                ink.PreservedInkScaleY = scaleY;
                foreach (OneNoteExtendedGuid strokeId in GetReferences(inkData, OneNoteSchema.InkStrokes)) {
                    if (!placed.TryPlace(strokeId)) continue;
                    OneNoteRevisionStoreObject? strokeObject = space.GetObject(strokeId);
                    if (strokeObject == null || strokeObject.Jcid.Value != OneNoteSchema.JcidInkStrokeNode) {
                        ink.PreservedStrokeObjectIds.Add(strokeId);
                        continue;
                    }
                    OfficeInkStroke? stroke = DecodeInkStroke(
                        space,
                        strokeObject,
                        scaleX,
                        scaleY,
                        options,
                        out bool dimensionsContainUnsupportedPackets);
                    if (stroke == null) {
                        ink.PreservedStrokeObjectIds.Add(strokeId);
                        continue;
                    }
                    ink.Ink.Add(stroke);
                    ink.StrokeObjectIds[stroke] = strokeId;
                    if (dimensionsContainUnsupportedPackets) ink.PreservedNativeStrokeSnapshots[stroke] = stroke.Clone();
                    OneNoteExtendedGuid? propertyId = GetReferences(strokeObject, OneNoteSchema.InkStrokeProperties).FirstOrDefault();
                    if (propertyId != null) ink.StrokePropertyObjectIds[stroke] = propertyId;
                }
            }
            return ink;
        }

        if (depth + 1 >= options.MaxPropertySetDepth) return ink;
        foreach (OneNoteExtendedGuid childId in GetReferences(container, OneNoteSchema.ContentChildNodes)) {
            OneNoteRevisionStoreObject? childObject = space.GetObject(childId);
            if (childObject == null || childObject.Jcid.Value != OneNoteSchema.JcidInkContainer || !placed.TryPlace(childId)) continue;
            ink.PreservedChildContainerIds.Add(childId);
            // The child container is only a carrier here, so its strokes move up instead of being copied per level.
            OneNoteInk child = BuildInk(space, childObject, options, depth + 1, placed, nested: true);
            OfficeTransform translation = OfficeTransform.Translate(child.Layout?.XHalfInches ?? 0D, child.Layout?.YHalfInches ?? 0D);
            foreach (OfficeInkStroke stroke in child.Strokes) {
                stroke.Transform = stroke.Transform.HasValue ? stroke.Transform.Value.Then(translation) : translation;
                ink.Ink.Add(stroke);
                if (!nested) ink.PreservedNestedStrokeSnapshots[stroke] = stroke.Clone();
                if (child.StrokeObjectIds.TryGetValue(stroke, out OneNoteExtendedGuid? strokeId)) ink.StrokeObjectIds[stroke] = strokeId;
                if (child.StrokePropertyObjectIds.TryGetValue(stroke, out OneNoteExtendedGuid? propertyId)) ink.StrokePropertyObjectIds[stroke] = propertyId;
            }
            foreach (OneNoteExtendedGuid preservedId in child.PreservedStrokeObjectIds) ink.PreservedStrokeObjectIds.Add(preservedId);
        }
        return ink;
    }

    private static OfficeInkStroke? DecodeInkStroke(
        OneNoteMaterializedObjectSpace space,
        OneNoteRevisionStoreObject source,
        double scaleX,
        double scaleY,
        OneNoteLoadOptions options,
        out bool dimensionsContainUnsupportedPackets) {
        dimensionsContainUnsupportedPackets = false;
        OneNoteExtendedGuid? propertiesId = GetReferences(source, OneNoteSchema.InkStrokeProperties).FirstOrDefault();
        OneNoteRevisionStoreObject? properties = propertiesId == null ? null : space.GetObject(propertiesId);
        if (properties == null || properties.Jcid.Value != OneNoteSchema.JcidStrokePropertiesNode) return null;
        byte[]? pathData = ReadData(source, OneNoteSchema.InkPath);
        if (pathData == null) return null;
        IReadOnlyList<OneNoteInkCodec.Dimension> dimensions = OneNoteInkCodec.DecodeDimensions(ReadData(properties, OneNoteSchema.InkDimensions));
        int xIndex = IndexOfDimension(dimensions, OneNoteInkCodec.XDimension);
        int yIndex = IndexOfDimension(dimensions, OneNoteInkCodec.YDimension);
        if (xIndex < 0 || yIndex < 0 || dimensions.Count == 0) return null;
        int maximumPathValues = Math.Min(options.MaxInkPathValues, pathData.Length);
        maximumPathValues = Math.Min(maximumPathValues, (int)Math.Min(int.MaxValue, options.MaxInputBytes));
        IReadOnlyList<long> values = OneNoteInkCodec.DecodeSignedVector(pathData, maximumPathValues);
        if (values.Count == 0 || values.Count % dimensions.Count != 0) return null;
        int pointCount = values.Count / dimensions.Count;
        int pressureIndex = IndexOfDimension(dimensions, OneNoteInkCodec.PressureDimension);
        dimensionsContainUnsupportedPackets = dimensions.Any(dimension =>
            dimension.Id != OneNoteInkCodec.XDimension &&
            dimension.Id != OneNoteInkCodec.YDimension &&
            dimension.Id != OneNoteInkCodec.PressureDimension);
        IReadOnlyList<long> xPackets = OneNoteInkCodec.DecodePacketValues(values, xIndex * pointCount, pointCount);
        IReadOnlyList<long> yPackets = OneNoteInkCodec.DecodePacketValues(values, yIndex * pointCount, pointCount);
        IReadOnlyList<long>? pressurePackets = pressureIndex < 0
            ? null
            : OneNoteInkCodec.DecodePacketValues(values, pressureIndex * pointCount, pointCount);
        var stroke = new OfficeInkStroke {
            Color = OneNoteInkCodec.DecodeColor(ReadUInt32(properties, OneNoteSchema.InkColor)),
            Width = Math.Max(0.000001D, (ReadFloat(properties, OneNoteSchema.InkWidth) ?? 1D) * Math.Abs(scaleX) / OneNoteInkCodec.NativeUnitsPerHalfInch),
            Height = Math.Max(0.000001D, (ReadFloat(properties, OneNoteSchema.InkHeight) ?? 1D) * Math.Abs(scaleY) / OneNoteInkCodec.NativeUnitsPerHalfInch),
            Opacity = 1D - (ReadByte(properties, OneNoteSchema.InkTransparency) ?? 0) / (double)byte.MaxValue,
            TipShape = (ReadByte(properties, OneNoteSchema.InkPenTip) ?? 0) == 0 ? OfficeInkTipShape.Ellipse : OfficeInkTipShape.Rectangle,
            FitToCurve = ReadBoolean(properties, OneNoteSchema.InkFitToCurve) ?? false,
            IgnorePressure = ReadBoolean(properties, OneNoteSchema.InkIgnorePressure) ?? false,
            Bias = DecodeInkBias(ReadByte(source, OneNoteSchema.InkBias)),
            LanguageId = ReadUInt16Value(source, OneNoteSchema.InkLanguageId)
        };
        for (int index = 0; index < pointCount; index++) {
            double x = xPackets[index] * scaleX / OneNoteInkCodec.NativeUnitsPerHalfInch;
            double y = yPackets[index] * scaleY / OneNoteInkCodec.NativeUnitsPerHalfInch;
            double? pressure = null;
            if (pressureIndex >= 0 && pressurePackets != null) {
                OneNoteInkCodec.Dimension pressureDimension = dimensions[pressureIndex];
                long raw = pressurePackets[index];
                long range = (long)pressureDimension.Upper - pressureDimension.Lower;
                if (range > 0) pressure = Math.Max(0D, Math.Min(1D, (raw - pressureDimension.Lower) / (double)range));
            }
            stroke.AddPoint(x, y, pressure);
        }
        return stroke;
    }

    private static IDictionary<OneNoteExtendedGuid, InkRecognitionValue> ReadInkRecognition(
        OneNoteMaterializedObjectSpace space,
        OneNoteRevisionStoreObject pageNode) {
        var map = new Dictionary<OneNoteExtendedGuid, InkRecognitionValue>();
        OneNoteExtendedGuid? rootId = GetReferences(pageNode, OneNoteSchema.PageRecognizedTextContainer).FirstOrDefault();
        if (rootId == null) return map;
        // Level by level, so that an object first named deep in one branch is still read when a shorter path names it.
        var visited = new HashSet<OneNoteExtendedGuid> { rootId };
        var level = new List<OneNoteExtendedGuid> { rootId };
        for (int depth = 0; depth <= 8 && level.Count > 0; depth++) {
            var next = new List<OneNoteExtendedGuid>();
            foreach (OneNoteExtendedGuid id in level) ReadInkRecognitionNode(space, id, map, visited, next);
            level = next;
        }
        return map;
    }

    private static void ReadInkRecognitionNode(
        OneNoteMaterializedObjectSpace space,
        OneNoteExtendedGuid id,
        IDictionary<OneNoteExtendedGuid, InkRecognitionValue> map,
        HashSet<OneNoteExtendedGuid> visited,
        List<OneNoteExtendedGuid> children) {
        OneNoteRevisionStoreObject? item = space.GetObject(id);
        if (item == null) return;
        if (item.Jcid.Value == OneNoteSchema.JcidRecognizedTextWord) {
            IReadOnlyList<string> alternatives = DecodeRecognitionAlternatives(ReadData(item, OneNoteSchema.RecognizedText));
            var value = new InkRecognitionValue(alternatives, ReadUInt16Value(item, OneNoteSchema.RecognizedTextLanguageId));
            byte[]? references = ReadData(item, OneNoteSchema.RecognizedTextStrokeReferences);
            if (references != null) {
                for (int offset = 0; offset + 20 <= references.Length; offset += 20) {
                    uint allocation = OneNoteBinary.ReadUInt32(references, offset + 16);
                    // The leading GUID identifies the recognizer batch, not the ink object.
                    // Stroke allocations are resolved in the word node's object namespace.
                    map[new OneNoteExtendedGuid(id.Identifier, allocation, 17)] = value;
                }
            }
            return;
        }
        foreach (OneNoteExtendedGuid childId in GetReferences(item, OneNoteSchema.RecognizedTextChildNodes)) {
            if (visited.Add(childId)) children.Add(childId);
        }
    }

    private static void ApplyInkRecognition(OneNotePage page, IDictionary<OneNoteExtendedGuid, InkRecognitionValue> recognition) {
        if (recognition.Count == 0) return;
        foreach (OneNoteElement element in OneNoteElementTraversal.Enumerate(page)) {
            if (!(element is OneNoteInk ink)) continue;
            foreach (OfficeInkStroke stroke in ink.Strokes) {
                if (!ink.StrokeObjectIds.TryGetValue(stroke, out OneNoteExtendedGuid? id) || !recognition.TryGetValue(id, out InkRecognitionValue? value)) continue;
                stroke.RecognizedText = value.Alternatives.FirstOrDefault();
                stroke.RecognitionAlternatives = value.Alternatives.ToArray();
                if (value.LanguageId.HasValue) stroke.LanguageId = value.LanguageId.Value;
                if (ink.PreservedNativeStrokeSnapshots.ContainsKey(stroke)) {
                    ink.PreservedNativeStrokeSnapshots[stroke] = stroke.Clone();
                }
                if (ink.PreservedNestedStrokeSnapshots.ContainsKey(stroke)) {
                    ink.PreservedNestedStrokeSnapshots[stroke] = stroke.Clone();
                }
            }
        }
    }

    private static IReadOnlyList<string> DecodeRecognitionAlternatives(byte[]? data) {
        if (data == null || data.Length < 2) return Array.Empty<string>();
        string text = System.Text.Encoding.Unicode.GetString(data, 0, data.Length - data.Length % 2);
        // Every stroke of the word keeps the list. The recognizer stores about ten.
        return text.Split(new[] { '\0' }, StringSplitOptions.RemoveEmptyEntries).Take(1000).ToArray();
    }

    private static int IndexOfDimension(IReadOnlyList<OneNoteInkCodec.Dimension> dimensions, Guid id) {
        for (int index = 0; index < dimensions.Count; index++) if (dimensions[index].Id == id) return index;
        return -1;
    }

    private static ushort? ReadUInt16Value(OneNoteRevisionStoreObject? item, uint propertyId) {
        ulong? value = FindProperty(item?.PropertySet, propertyId)?.ScalarValue;
        return value.HasValue ? (ushort)value.Value : null;
    }

    private static OfficeInkBias DecodeInkBias(byte? value) {
        switch (value) {
            case 0: return OfficeInkBias.Handwriting;
            case 1: return OfficeInkBias.Drawing;
            default: return OfficeInkBias.Both;
        }
    }
}
