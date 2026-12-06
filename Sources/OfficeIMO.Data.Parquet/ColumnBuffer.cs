namespace OfficeIMO.Data.Parquet;

/// <summary>
/// One column chunk waiting to be written: its level slots and its present values, held unboxed in an array of
/// the column's physical type.
/// </summary>
internal sealed class ColumnBuffer {
    private const int InitialCapacity = 1024;
    internal readonly SchemaNode Leaf;
    internal readonly int Physical;
    internal bool[]? Booleans;
    internal int[]? Int32s;
    internal long[]? Int64s;
    internal float[]? Singles;
    internal double[]? Doubles;
    internal byte[][]? Bytes;
    /// <summary>Definition level of each slot, kept only when the column has optional or repeated ancestors.</summary>
    internal int[]? Definitions;
    /// <summary>Repetition level of each slot, kept only for repeated columns.</summary>
    internal int[]? Repetitions;
    internal int Slots;
    internal int Count;
    /// <summary>Uncompressed PLAIN size of the buffered values, used to close row groups at their target size.</summary>
    internal long PlainBytes;

    internal ColumnBuffer(SchemaNode leaf) {
        Leaf = leaf;
        Physical = leaf.Field.Physical;
    }

    internal void Clear() {
        // Release the written byte arrays; only the row writer reuses a buffer, and it never adopts caller arrays.
        if (Bytes != null) Array.Clear(Bytes, 0, Count);
        Slots = 0;
        Count = 0;
        PlainBytes = 0;
    }

    /// <summary>Drops the slots and values added after a <see cref="Slots"/>, <see cref="Count"/> and <see cref="PlainBytes"/> mark.</summary>
    internal void Truncate(int slots, int count, long plainBytes) {
        if (Bytes != null && Count > count) Array.Clear(Bytes, count, Count - count);
        Slots = slots;
        Count = count;
        PlainBytes = plainBytes;
    }

    /// <summary>Converts a source value to the column's physical type and adds it, unboxing the common types directly.</summary>
    internal void AddValue(object value, int repetition = 0) {
        ParquetField field = Leaf.Field;
        switch (field.Type) {
            case ParquetType.Boolean: AddBoolean((bool)value, repetition); break;
            case ParquetType.Int32: AddInt32((int)value, repetition); break;
            case ParquetType.Int64: AddInt64((long)value, repetition); break;
            case ParquetType.Single: AddSingle((float)value, repetition); break;
            case ParquetType.Double: AddDouble((double)value, repetition); break;
            case ParquetType.String: AddBytes(Wire.Utf8.GetBytes((string)value), repetition); break;
            default: AddPhysical(Values.ToPhysical(field, value), repetition); break;
        }
    }

    /// <summary>Takes the levels and values that row decomposition produced for a nested column.</summary>
    internal void AddCells(List<Cell> cells) {
        foreach (Cell cell in cells) {
            if (cell.Value is object value) AddPhysical(value, cell.Repetition);
            else AddLevels(cell.Definition, cell.Repetition);
        }
    }

    /// <summary>Uses caller arrays as they are: the values hold only present entries, in order.</summary>
    internal void Adopt(Array values, int count, int[]? definitions, int slots) {
        switch (values) {
            case bool[] booleans: Booleans = booleans; break;
            case int[] ints: Int32s = ints; break;
            case long[] longs: Int64s = longs; break;
            case float[] singles: Singles = singles; break;
            case double[] doubles: Doubles = doubles; break;
            case byte[][] bytes: Bytes = bytes; break;
            default: throw new ArgumentException("Unsupported physical value array.", nameof(values));
        }
        Count = count;
        Definitions = definitions;
        Slots = slots;
        PlainBytes = Physical is 6 or 7 ? 0 : (long)count * Encodings.FixedWidth(Leaf.Field);
        if (Physical is 6 or 7) for (int i = 0; i < count; i++) PlainBytes += Bytes![i].Length + (Physical == 6 ? 4 : 0);
    }

    internal void AddNull() => AddLevels(Leaf.Definition - 1, 0);

    internal void AddBoolean(bool value, int repetition = 0) {
        AddLevels(Leaf.Definition, repetition);
        Grow(ref Booleans)[Count++] = value;
        PlainBytes++;
    }

    internal void AddInt32(int value, int repetition = 0) {
        AddLevels(Leaf.Definition, repetition);
        Grow(ref Int32s)[Count++] = value;
        PlainBytes += 4;
    }

    internal void AddInt64(long value, int repetition = 0) {
        AddLevels(Leaf.Definition, repetition);
        Grow(ref Int64s)[Count++] = value;
        PlainBytes += 8;
    }

    internal void AddSingle(float value, int repetition = 0) {
        AddLevels(Leaf.Definition, repetition);
        Grow(ref Singles)[Count++] = value;
        PlainBytes += 4;
    }

    internal void AddDouble(double value, int repetition = 0) {
        AddLevels(Leaf.Definition, repetition);
        Grow(ref Doubles)[Count++] = value;
        PlainBytes += 8;
    }

    internal void AddBytes(byte[] value, int repetition = 0) {
        if (Physical == 7 && value.Length != Leaf.Field.Length) throw new ArgumentException("Fixed-length value has the wrong width.");
        AddLevels(Leaf.Definition, repetition);
        Grow(ref Bytes)[Count++] = value;
        PlainBytes += value.Length + (Physical == 6 ? 4 : 0);
    }

    /// <summary>Adds a value already converted to the column's physical type.</summary>
    internal void AddPhysical(object value, int repetition = 0) {
        switch (Physical) {
            case 0: AddBoolean((bool)value, repetition); break;
            case 1: AddInt32((int)value, repetition); break;
            case 2: AddInt64((long)value, repetition); break;
            case 4: AddSingle((float)value, repetition); break;
            case 5: AddDouble((double)value, repetition); break;
            case 6:
            case 7: AddBytes((byte[])value, repetition); break;
            default: throw new NotSupportedException("Unsupported PLAIN value.");
        }
    }

    /// <summary>The value at a present index, boxed; used only for statistics and the footer.</summary>
    internal object Box(int index) => Physical switch {
        0 => Booleans![index],
        1 => Int32s![index],
        2 => Int64s![index],
        4 => Singles![index],
        5 => Doubles![index],
        _ => Bytes![index]
    };

    /// <summary>Whether a slot holds a value rather than a null or an empty repetition.</summary>
    internal bool IsPresent(int slot) => Definitions == null || Definitions[slot] == Leaf.Definition;

    private void AddLevels(int definition, int repetition) {
        if (Leaf.Definition > 0) Grow(ref Definitions, Slots)[Slots] = definition;
        if (Leaf.Repetition > 0) Grow(ref Repetitions, Slots)[Slots] = repetition;
        Slots++;
    }

    /// <summary>Sizes the arrays for a known number of slots, all of which may hold values.</summary>
    internal void Reserve(int slots) {
        if (Leaf.Definition > 0) Ensure(ref Definitions, slots);
        if (Leaf.Repetition > 0) Ensure(ref Repetitions, slots);
        switch (Physical) {
            case 0: Ensure(ref Booleans, slots); break;
            case 1: Ensure(ref Int32s, slots); break;
            case 2: Ensure(ref Int64s, slots); break;
            case 4: Ensure(ref Singles, slots); break;
            case 5: Ensure(ref Doubles, slots); break;
            default: Ensure(ref Bytes, slots); break;
        }
    }

    private static void Ensure<T>(ref T[]? items, int size) {
        if (items == null) items = new T[Math.Max(size, 1)];
        else if (items.Length < size) Array.Resize(ref items, size);
    }

    private T[] Grow<T>(ref T[]? items) => Grow(ref items, Count);

    private static T[] Grow<T>(ref T[]? items, int used) {
        if (items == null) items = new T[InitialCapacity];
        else if (used == items.Length) Array.Resize(ref items, checked(items.Length * 2));
        return items;
    }
}
