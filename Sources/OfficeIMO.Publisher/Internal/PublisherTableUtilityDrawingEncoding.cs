using OfficeIMO.Drawing;

namespace OfficeIMO.Publisher.Internal;

/// <summary>Encodes rectangular table utilities for fresh or existing OfficeArt drawings.</summary>
internal static class PublisherTableUtilityDrawingEncoding {
    internal static PublisherTableUtilityDrawing? Write(uint drawingId, IReadOnlyList<PublisherTableUtilityInput> tables,
        int maximumShapes, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (drawingId is 0 or > 4095 || tables.Count == 0) return null;
        return Write(PublisherEscherDrawingAllocation.Fresh(drawingId, token), drawingId, tables, maximumShapes, token);
    }

    internal static PublisherTableUtilityDrawing? Write(PublisherEscherDrawingAllocation allocation, uint drawingId,
        IReadOnlyList<PublisherTableUtilityInput> tables, int maximumShapes, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (tables.Count == 0 || maximumShapes < 3 || !allocation.StartDrawing(drawingId, 0, token)
            || !allocation.Allocate(token, out uint root) || !allocation.Allocate(token, out uint cellDefault)
            || !allocation.Allocate(token, out uint borderDefault)) return null;
        var shapes = new List<byte[]> { Root(root) };
        shapes.Add(Utility(cellDefault, 1, Array.Empty<(ushort, uint)>(), new[] {
            ((ushort)0x0181, 0x00FFFFFFU), ((ushort)0x01BF, 0x001F000CU), ((ushort)0x01FF, 0x00080000U)
        }));
        shapes.Add(Utility(borderDefault, 20, new[] { ((ushort)0x2001, 1U) }, new[] {
            ((ushort)0x01BF, 0x00100000U), ((ushort)0x01CB, 0U), ((ushort)0x01FF, 0x00080000U)
        }));
        if (!AppendTables(shapes, allocation, tables, maximumShapes, token)) return null;
        return new(Drawing(drawingId, shapes, allocation.LastSpid, token), (uint)shapes.Count, allocation.LastSpid);
    }

    /// <summary>Encodes complete-table utilities and selected missing cells at the next free utility-drawing slot.</summary>
    internal static (byte[] Bytes, uint Count, uint LastSpid)? WriteCells(PublisherEscherDrawingAllocation allocation,
        IReadOnlyList<PublisherTableUtilityInput> tables, IReadOnlyList<PublisherTableCellUtilityInput> cells,
        int maximumShapes, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if ((tables.Count == 0 && cells.Count == 0) || maximumShapes < 1) return null;
        var shapes = new List<byte[]>();
        if (!AppendTables(shapes, allocation, tables, maximumShapes, token)) return null;
        var completeTables = new HashSet<uint>(tables.Select(table => table.Id));
        var owners = new HashSet<(uint, int)>();
        foreach (PublisherTableCellUtilityInput cell in cells) {
            token.ThrowIfCancellationRequested();
            if (shapes.Count >= maximumShapes || completeTables.Contains(cell.TableId) || !owners.Add((cell.TableId, cell.Index))
                || !allocation.Allocate(token, out uint id)) return null;
            byte[]? bytes = Cell(id, cell.TableId, cell.Index, cell.Fill);
            if (bytes == null) return null;
            shapes.Add(bytes);
        }
        return (Bytes(writer => { foreach (byte[] shape in shapes) { token.ThrowIfCancellationRequested(); writer.Write(shape); } }),
            (uint)shapes.Count, allocation.LastSpid);
    }

    private static bool AppendTables(List<byte[]> shapes, PublisherEscherDrawingAllocation allocation, IReadOnlyList<PublisherTableUtilityInput> tables,
        int limit, CancellationToken token) {
        var ids = new HashSet<uint>();
        foreach (PublisherTableUtilityInput table in tables) {
            token.ThrowIfCancellationRequested();
            if (table.Id == 0 || !ids.Add(table.Id) || table.Cells.Count != table.Fills.Count
                || !PublisherTableCellSlot.IsCompleteGrid(table.Cells, table.Rows, table.Columns, token)) return false;
            var mergedSides = PublisherTableCellSlot.FullMergedSides(table.Cells, token);
            for (int index = 0; index < table.Fills.Count; index++) {
                token.ThrowIfCancellationRequested();
                if (shapes.Count >= limit || !allocation.Allocate(token, out uint id)) return false;
                byte[]? bytes = Cell(id, table.Id, index, table.Fills[index]);
                if (bytes == null) return false;
                shapes.Add(bytes);
            }
            foreach (PublisherTableBorderSegment border in table.Borders) {
                bool horizontal = border.FirstRow == border.LastRow;
                if (border.FirstRow < 0 || border.FirstColumn < 0 || border.LastRow > table.Rows || border.LastColumn > table.Columns
                    || border.Side.Width.ToPoints() > (horizontal ? table.Height : table.Width)
                    || (horizontal ? border.LastColumn <= border.FirstColumn : border.LastRow <= border.FirstRow || border.LastColumn != border.FirstColumn)) return false;
                int start = horizontal ? border.FirstColumn : border.FirstRow, end = horizontal ? border.LastColumn : border.LastRow;
                int count = mergedSides.Contains((border.FirstRow, border.FirstColumn, border.LastRow, border.LastColumn)) ? 1 : end - start;
                for (int offset = 0; offset < count; offset++) {
                    token.ThrowIfCancellationRequested();
                    if (shapes.Count >= limit || !allocation.Allocate(token, out uint id)) return false;
                    int index = start + offset;
                    PublisherTableBorderSegment segment = count == 1 ? border : new(horizontal ? border.FirstRow : index, horizontal ? index : border.FirstColumn,
                        horizontal ? border.LastRow : index + 1, horizontal ? index + 1 : border.LastColumn, border.Side);
                    byte[]? encoded = PublisherTableBorderEncoding.Write(table.Id, id, segment);
                    if (encoded == null) return false;
                    shapes.Add(encoded);
                }
            }
        }
        return true;
    }

    private static byte[]? Cell(uint spid, uint tableId, int index, OfficeColor? fill) {
        if (tableId == 0 || index < 0 || fill is { A: not 255 }) return null;
        uint color = fill.HasValue ? (uint)(fill.Value.R | fill.Value.G << 8 | fill.Value.B << 16) : 0x00FFFFFF;
        return Utility(spid, 1, new[] { ((ushort)0x6802, tableId), ((ushort)0x2003, (uint)index) }, new[] {
            ((ushort)0x0181, color), ((ushort)0x0183, 0U),
            ((ushort)0x01BF, fill.HasValue ? 0x001F001CU : 0x001F000CU), ((ushort)0x01FF, 0x00080000U)
        });
    }

    internal static byte[] EmptyDrawing(uint id) => Drawing(id, new[] { Root(id << 10) }, id << 10);

    private static byte[] Root(uint spid) => Record(15, 0xF004, Bytes(writer => {
        writer.Write(Record(1, 0xF009, new byte[16]));
        writer.Write(Record(2, 0xF00A, Bytes(value => { value.Write(spid); value.Write(5U); })));
    }));

    private static byte[] Drawing(uint id, IEnumerable<byte[]> shapes, uint last, CancellationToken token = default) {
        byte[][] items = shapes.ToArray();
        return Record(15, 0xF002, Bytes(writer => {
            writer.Write(Record((ushort)(id << 4), 0xF008, Bytes(value => { value.Write((uint)items.Length); value.Write(last); })));
            writer.Write(Record(15, 0xF003, Bytes(value => {
                foreach (byte[] item in items) { token.ThrowIfCancellationRequested(); value.Write(item); }
            })));
        }));
    }

    private static byte[] Utility(uint id, int type, (ushort, uint)[] anchor, (ushort, uint)[] properties) =>
        Record(15, 0xF004, Bytes(writer => {
            writer.Write(Record((ushort)((type << 4) | 2), 0xF00A, Bytes(value => { value.Write(id); value.Write(0xA00U); })));
            writer.Write(Record((ushort)((properties.Length << 4) | 3), 0xF00B, Bytes(value => {
                foreach (var property in properties.OrderBy(item => item.Item1)) { value.Write(property.Item1); value.Write(property.Item2); }
            })));
            var selected = anchor.Where(item => item.Item2 != 0).ToArray();
            writer.Write(Record(0, 0xF010, Bytes(value => {
                value.Write(4 + selected.Length * 6);
                foreach (var item in selected) { value.Write(item.Item1); value.Write(item.Item2); }
            })));
        }));

    private static byte[] Record(ushort initial, ushort kind, byte[] body) => Bytes(writer => {
        writer.Write(initial); writer.Write(kind); writer.Write((uint)body.Length); writer.Write(body);
    });
    private static byte[] Bytes(Action<BinaryWriter> write) {
        using var stream = new MemoryStream();
        using (var writer = new BinaryWriter(stream, System.Text.Encoding.UTF8, leaveOpen: true)) write(writer);
        return stream.ToArray();
    }
}

internal sealed record PublisherTableUtilityInput(uint Id, int Rows, int Columns, double Width, double Height, IReadOnlyList<PublisherTableCellSlot> Cells,
    IReadOnlyList<OfficeColor?> Fills, IReadOnlyList<PublisherTableBorderSegment> Borders);
/// <summary>An explicit utility owner for one definition index; a null fill authors an invisible record.</summary>
internal sealed record PublisherTableCellUtilityInput(uint TableId, int Index, OfficeColor? Fill);
internal sealed record PublisherTableUtilityDrawing(byte[] Bytes, uint Count, uint LastSpid);
