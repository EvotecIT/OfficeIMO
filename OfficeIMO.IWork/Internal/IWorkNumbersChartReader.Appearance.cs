namespace OfficeIMO.IWork.Internal;

internal static partial class IWorkNumbersChartReader {
    private static bool TryReadAppearance(IWorkObjectIndex index, IWorkArchiveRecord chart, IWorkWireMessage model,
        int seriesCount, IWorkProjectionBudget budget, IWorkSourceReferenceIssueCollector references,
        out (string? Title, bool Legend, bool CategoryLabels, bool ValueLabels) appearance) {
        appearance = default;
        IWorkWireMessage? options = ReadChartProperty(index, chart, model, 10, ChartNonStyleArchive, references);
        if (options == null || !ReadFlag(options, 20, false, out bool legend)
            || !ReadFlag(options, 21, false, out bool showTitle)
            || !ReadFlag(options, 30, false, out bool summaryLabels) || summaryLabels
            || legend && !HasBottomLegend(model)) return false;

        string? title = options.GetString(23, out bool titleComplete);
        if (!titleComplete || showTitle && (string.IsNullOrWhiteSpace(title)
                || title!.Length > 255 || title.Any(char.IsControl))) return false;
        if (showTitle) budget.AddTextCharacters(title!.Length);

        IWorkWireMessage? lines = IWorkObjectIndex.TryGetMessage(model, 10005);
        if (model.HasField(10005) && (lines == null || lines.FieldCount(3) != lines.TotalFieldCount)) return false;

        IWorkWireMessage? values = ReadAxisProperties(index, chart, model, 14, AxisNonStyleArchive, references);
        IWorkWireMessage? categories = ReadAxisProperties(index, chart, model, 16, AxisNonStyleArchive, references);
        if (values == null || categories == null
            || !ReadFlag(values, 11, true, out bool valueLabels)
            || !ReadFlag(categories, 9, true, out bool categoryLabels)
            || !ReadFlag(values, 14, false, out bool valueTitle) || valueTitle
            || !ReadFlag(categories, 13, false, out bool categoryTitle) || categoryTitle
            || values.HasField(8) || values.HasField(17) || values.HasField(18)
            || !HasSimpleSeries(index, chart, model, seriesCount, references)) return false;

        appearance = (showTitle ? title : null, legend, categoryLabels, valueLabels);
        return true;
    }

    private static bool HasBottomLegend(IWorkWireMessage model) {
        var rect = IWorkObjectIndex.TryGetMessage(model, 3);
        var origin = rect == null ? null : IWorkObjectIndex.TryGetMessage(rect, 1);
        var size = rect == null ? null : IWorkObjectIndex.TryGetMessage(rect, 2);
        return origin?.GetFloat(1) is float x && origin.GetFloat(2) is > 0 and < float.PositiveInfinity
            && size?.GetFloat(1) is > 0 and < float.PositiveInfinity and float width
            && Math.Abs(x + width / 2d) <= 0.1d;
    }

    private static IWorkWireMessage? ReadChartProperty(IWorkObjectIndex index, IWorkArchiveRecord chart,
        IWorkWireMessage model, int field, uint type, IWorkSourceReferenceIssueCollector references) {
        var record = references.ReadOne(chart, model, field, "10000/" + field.ToString(System.Globalization.CultureInfo.InvariantCulture),
            allowedType: candidate => candidate == type);
        return record?.MessageType == type ? ReadProperties(index, record, references) : null;
    }

    private static IWorkWireMessage? ReadAxisProperties(IWorkObjectIndex index, IWorkArchiveRecord chart,
        IWorkWireMessage model, int field, uint type, IWorkSourceReferenceIssueCollector references) {
        if (model.FieldCount(field) is < 1 or > 2) return null;
        var records = references.ReadAll(chart, model, field, out int unresolved,
            "10000/" + field.ToString(System.Globalization.CultureInfo.InvariantCulture), allowedType: candidate => candidate == type);
        if (unresolved != 0 || records.Count == 0 || records.Any(record => record.MessageType != type)) return null;
        if (records.Skip(1).Any(record => ReadProperties(index, record, references) is not { TotalFieldCount: 0 })) return null;
        return ReadProperties(index, records[0], references);
    }

    private static IWorkWireMessage? ReadProperties(IWorkObjectIndex index, IWorkArchiveRecord record,
        IWorkSourceReferenceIssueCollector references) {
        var wrapper = ReadMessage(index, record, references);
        // Only direct, non-inheriting settings are covered by the native fixture.
        return wrapper != null && IWorkObjectIndex.TryGetMessage(wrapper, 1) is { TotalFieldCount: 0 }
            ? IWorkObjectIndex.TryGetMessage(wrapper, ChartPayloadField) : null;
    }

    private static bool HasSimpleSeries(IWorkObjectIndex index, IWorkArchiveRecord chart, IWorkWireMessage model,
        int seriesCount, IWorkSourceReferenceIssueCollector references) {
        var sparse = IWorkObjectIndex.TryGetMessage(model, 19);
        if (sparse == null || !IWorkStrokeReader.ValidScalar(sparse, 1, IWorkWireKind.Varint)
            || sparse.GetUnsigned(1) != (ulong)seriesCount
            || sparse.FieldCount(2) != seriesCount) return false;
        var entries = IWorkObjectIndex.TryGetMessages(sparse, 2, out bool malformed);
        if (malformed || entries.Count != seriesCount) return false;
        for (int series = 0; series < entries.Count; series++) {
            var entry = entries[series];
            if (entry.TotalFieldCount != 2 || !IWorkStrokeReader.ValidScalar(entry, 1, IWorkWireKind.Varint)
                || entry.GetUnsigned(1) != (ulong)series) return false;
            var style = references.ReadOne(chart, entry, 2,
                "10000/19/2[" + (series + 1).ToString(System.Globalization.CultureInfo.InvariantCulture) + "]/2",
                allowedType: type => type == SeriesNonStyleArchive);
            var props = style is { MessageType: SeriesNonStyleArchive } ? ReadProperties(index, style, references) : null;
            if (props == null || !ReadFlag(props, 27, false, out bool errorBars) || errorBars
                || !ReadFlag(props, 37, false, out bool trendline) || trendline
                || !ReadFlag(props, 39, false, out bool dataLabels) || dataLabels) return false;
        }
        return true;
    }
}
