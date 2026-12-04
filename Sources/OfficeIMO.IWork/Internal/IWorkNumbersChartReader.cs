namespace OfficeIMO.IWork.Internal;

internal static partial class IWorkNumbersChartReader {
    internal const uint DrawableArchive = 5021;
    private const uint MediatorArchive = 12006;
    private const int ChartPayloadField = 10000;
    private const uint ChartNonStyleArchive = 5023;
    private const uint AxisNonStyleArchive = 5027;
    private const uint SeriesNonStyleArchive = 5029;
    private const uint CaptionArchive = 3097;

    internal static IWorkNumbersChart? Read(IWorkSourceDocument source, IWorkArchiveRecord record,
        IWorkObjectIdentity sheet, IWorkTable table, IWorkProjectionBudget budget,
        IWorkSourceReferenceIssueCollector references, out string unsupported) {
        unsupported = "Only direct, unrotated, linked 2D column charts are supported.";
        IWorkObjectIndex index = source.Index;
        var drawable = ReadMessage(index, record, references);
        var geometry = drawable == null ? null : IWorkObjectIndex.TryGetMessage(drawable, 1);
        var model = drawable == null ? null : IWorkObjectIndex.TryGetMessage(drawable, ChartPayloadField);
        if (drawable == null || drawable.TotalFieldCount != 2 || geometry == null || model == null
            || references.ReadOne(record, geometry, 2, "1/2")?.Identifier != sheet.RecordIdentifier
            || model.FieldCount(1) != 1 || model.GetUnsigned(1) != 1
            || !IWorkStrokeReader.ValidScalar(model, 5, IWorkWireKind.Varint) || model.GetUnsigned(5) != 1
            || !ReadFlag(model, 6, false, out bool defaultData) || defaultData
            || !ReadFlag(model, 22, false, out bool deferred) || deferred
            || !IWorkStrokeReader.ValidScalar(model, 21, IWorkWireKind.Varint)
            || model.GetUnsigned(21).GetValueOrDefault() != 0
            || !HasSimpleDrawableMetadata(index, record, geometry, references)) return null;

        IWorkGeometry? frame = IWorkDrawingReader.ReadGeometry(geometry, out bool frameComplete, requirePositiveSize: true);
        IWorkWireMessage? nativeFrame = IWorkObjectIndex.TryGetMessage(geometry, 1);
        if (!frameComplete || frame is not { RotationDegrees: 0, WidthPoints: >= 1 and <= 4096,
                HeightPoints: >= 1 and <= 4096 }
            || nativeFrame == null || !IWorkStrokeReader.ValidScalar(nativeFrame, 3, IWorkWireKind.Varint)
            || nativeFrame.GetUnsigned(3) != 3
            || nativeFrame.TotalFieldCount != Enumerable.Range(1, 4).Sum(nativeFrame.FieldCount)) return null;

        unsupported = "The Numbers chart does not contain a complete supported binding to fixed categories and numeric series in one table.";
        var mediator = references.ReadOne(record, model, 8, "10000/8", allowedType: type => type == MediatorArchive);
        var mediatorMessage = mediator is { MessageType: MediatorArchive } ? ReadMessage(index, mediator, references) : null;
        var formulas = mediatorMessage == null ? null : IWorkObjectIndex.TryGetMessage(mediatorMessage, 3);
        var grid = IWorkObjectIndex.TryGetMessage(model, 7);
        if (formulas == null || grid == null || formulas.FieldCount(5) != 1 || formulas.GetUnsigned(5) != 2
            || !IWorkStrokeReader.ValidScalar(formulas, 10, IWorkWireKind.Varint)
            || formulas.GetUnsigned(10).GetValueOrDefault() != 0 || table.SourceIdentity == null
            || !TryReadChartData(source, table, formulas, grid, budget, out var selection)) return null;

        unsupported = "The Numbers chart contains labels or other visible chart features outside the supported chart profile.";
        if (!TryReadAppearance(index, record, model, selection.LastSeriesColumn - selection.CategoryColumn,
                budget, references, out var appearance)) return null;

        return new IWorkNumbersChart(new IWorkObjectIdentity(record), table.SourceIdentity,
            selection.HeaderRow, selection.LastDataRow, selection.CategoryColumn, selection.LastSeriesColumn,
            appearance.Title, appearance.Legend, appearance.CategoryLabels, appearance.ValueLabels,
            frame);
    }

    private static bool HasSimpleDrawableMetadata(IWorkObjectIndex index, IWorkArchiveRecord record,
        IWorkWireMessage drawable, IWorkSourceReferenceIssueCollector references) {
        if (drawable.HasField(4) || drawable.HasField(6) || drawable.HasField(9)) return false;
        foreach (int field in new[] { 10, 11 }) {
            if (!ReadFlag(drawable, field + 2, false, out bool hidden)) return false;
            if (hidden || !drawable.HasField(field)) continue;
            string path = field == 10 ? "1/10" : "1/11";
            var caption = references.ReadOne(record, drawable, field, path, allowedType: type => type == CaptionArchive);
            if (caption is not { MessageType: CaptionArchive }
                || ReadMessage(index, caption, references) is not { TotalFieldCount: 0 }) return false;
        }
        return true;
    }

    private static IWorkWireMessage? ReadMessage(IWorkObjectIndex index, IWorkArchiveRecord record,
        IWorkSourceReferenceIssueCollector references) {
        try {
            return index.Message(record);
        } catch (InvalidDataException exception) when (!IWorkProtobuf.IsLimitException(exception)) {
            references.Declarations.Record(record, "$", null);
            return null;
        }
    }

    private static bool ReadFlag(IWorkWireMessage message, int field, bool fallback, out bool value) {
        ulong? raw = message.GetUnsigned(field);
        value = raw.HasValue ? raw == 1 : fallback;
        return IWorkStrokeReader.ValidScalar(message, field, IWorkWireKind.Varint) && raw.GetValueOrDefault() <= 1;
    }
}
