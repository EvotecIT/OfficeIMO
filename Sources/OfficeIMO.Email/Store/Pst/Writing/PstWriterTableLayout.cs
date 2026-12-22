using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Columns of a PST table and where each one sits in a row, including the row ID and version.</summary>
internal sealed class PstWriterTableLayout {
    internal static readonly uint RowIdTag = Tag(MapiKnownProperties.PidTag.LtpRowId);
    internal static readonly uint RowVersionTag = Tag(MapiKnownProperties.PidTag.LtpRowVer);
    private readonly HashSet<ushort> _requiredIds;
    private readonly HashSet<uint> _tags;

    internal PstWriterTableLayout(IReadOnlyCollection<MapiProperty> requiredColumns) {
        ArgumentNullException.ThrowIfNull(requiredColumns);
        RequiredColumns = requiredColumns;
        _requiredIds = new HashSet<ushort>(requiredColumns.Select(item => item.PropertyId));
        var types = new Dictionary<uint, MapiPropertyType> {
            [RowIdTag] = MapiKnownProperties.PidTag.LtpRowId.PreferredType,
            [RowVersionTag] = MapiKnownProperties.PidTag.LtpRowVer.PreferredType
        };
        foreach (MapiProperty property in requiredColumns) types[property.PropertyTag] = property.PropertyType;
        Column[] columns = types.OrderBy(item => item.Key)
            .Select(item => new Column(checked((ushort)(item.Key >> 16)), item.Value,
                GetTableWidth(item.Value))).ToArray();
        _tags = new HashSet<uint>(types.Keys);
        int nextBit = 2;
        foreach (Column column in columns) {
            column.BitIndex = column.PropertyTag == RowIdTag ? 0 : column.PropertyTag == RowVersionTag ? 1 : nextBit++;
        }

        Column rowId = columns.Single(item => item.PropertyId == MapiKnownProperties.PidTag.LtpRowId.PropertyId);
        Column rowVersion = columns.Single(item => item.PropertyId == MapiKnownProperties.PidTag.LtpRowVer.PropertyId);
        rowId.DataOffset = 0;
        rowVersion.DataOffset = 4;
        int cursor = 8;
        foreach (Column column in columns.Where(item => item != rowId && item != rowVersion && item.Size >= 4)
            .OrderByDescending(item => item.Size).ThenBy(item => item.PropertyId)) {
            int alignment = column.Size >= 8 ? 8 : 4;
            cursor = (cursor + alignment - 1) & ~(alignment - 1);
            column.DataOffset = cursor;
            cursor += column.Size;
        }
        DataEnd = cursor;
        foreach (Column column in columns.Where(item => item.Size == 2).OrderBy(item => item.PropertyId)) {
            cursor = (cursor + 1) & ~1;
            column.DataOffset = cursor;
            cursor += 2;
        }
        TwoByteEnd = cursor;
        foreach (Column column in columns.Where(item => item.Size == 1).OrderBy(item => item.PropertyId)) {
            column.DataOffset = cursor++;
        }
        OneByteEnd = cursor;
        Columns = columns;
        RowSize = checked(OneByteEnd + (columns.Length + 7) / 8);
    }

    internal IReadOnlyCollection<MapiProperty> RequiredColumns { get; }
    /// <summary>The required columns, the row ID and the row version, in the order of their property tags.</summary>
    internal Column[] Columns { get; }
    /// <summary>End of the four- and eight-byte cells.</summary>
    internal int DataEnd { get; }
    internal int TwoByteEnd { get; }
    /// <summary>End of all cells, where the bitmap of present cells starts.</summary>
    internal int OneByteEnd { get; }
    internal int RowSize { get; }

    internal bool HasColumn(uint propertyTag) => _tags.Contains(propertyTag);

    /// <summary>Whether a required column holds this property, whatever its type.</summary>
    internal bool Requires(ushort propertyId) => _requiredIds.Contains(propertyId);

    private static uint Tag(MapiPropertyKey key) => ((uint)key.PropertyId!.Value << 16) | (ushort)key.PreferredType;

    private static int GetTableWidth(MapiPropertyType type) {
        switch (type) {
            case MapiPropertyType.Boolean: return 1;
            case MapiPropertyType.Integer16: return 2;
            case MapiPropertyType.Integer32:
            case MapiPropertyType.ErrorCode:
            case MapiPropertyType.Floating32: return 4;
            case MapiPropertyType.Integer64:
            case MapiPropertyType.Currency:
            case MapiPropertyType.Floating64:
            case MapiPropertyType.FloatingTime:
            case MapiPropertyType.Time: return 8;
            default: return 4;
        }
    }

    internal sealed class Column {
        internal Column(ushort propertyId, MapiPropertyType propertyType, int size) {
            PropertyId = propertyId;
            PropertyType = propertyType;
            Size = size;
        }
        internal ushort PropertyId { get; }
        internal MapiPropertyType PropertyType { get; }
        internal uint PropertyTag => ((uint)PropertyId << 16) | (ushort)PropertyType;
        internal int Size { get; }
        internal int DataOffset { get; set; }
        internal int BitIndex { get; set; }
    }
}
