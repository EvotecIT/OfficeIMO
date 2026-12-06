namespace OfficeIMO.Data.Parquet;

/// <summary>Decoded values of one physical type, stored unboxed.</summary>
internal abstract class PhysicalValues {
    internal abstract int Count { get; }
    internal abstract object Box(int index);
    internal virtual bool Boolean(int index) => throw new InvalidCastException();
    internal virtual int Int32(int index) => throw new InvalidCastException();
    internal virtual long Int64(int index) => throw new InvalidCastException();
    internal virtual float Single(int index) => throw new InvalidCastException();
    internal virtual double Double(int index) => throw new InvalidCastException();
    internal virtual byte[] Bytes(int index) => throw new InvalidCastException();

    internal static PhysicalValues Create(int physical, int count) => physical switch {
        0 => new BooleanValues(new bool[count]),
        1 => new Int32Values(new int[count]),
        2 => new Int64Values(new long[count]),
        4 => new SingleValues(new float[count]),
        5 => new DoubleValues(new double[count]),
        3 or 6 or 7 => new BytesValues(new byte[count][]),
        _ => throw Wire.Invalid("Unsupported physical type.")
    };

    /// <summary>Copies one value from a store of the same physical type.</summary>
    internal abstract void Set(int index, PhysicalValues source, int sourceIndex);

    /// <summary>Joins page stores of one column chunk, keeping dictionary indices when every page shares one dictionary.</summary>
    internal static PhysicalValues Concat(List<PhysicalValues> pages, int physical) {
        if (pages.Count == 1) return pages[0];
        int total = 0;
        foreach (var page in pages) total = checked(total + page.Count);
        if (pages[0] is DictionaryValues first && pages.TrueForAll(page => page is DictionaryValues indexed && indexed.Dictionary == first.Dictionary)) {
            var indices = new int[total];
            int at = 0;
            foreach (DictionaryValues page in pages) {
                Array.Copy(page.Indices, 0, indices, at, page.Count);
                at += page.Count;
            }
            return new DictionaryValues(first.Dictionary, indices);
        }
        var result = Create(physical, total);
        int offset = 0;
        foreach (var page in pages)
            for (int i = 0; i < page.Count; i++) result.Set(offset++, page, i);
        return result;
    }
}

internal sealed class BooleanValues(bool[] items) : PhysicalValues {
    internal readonly bool[] Items = items;
    internal override int Count => Items.Length;
    internal override object Box(int index) => Items[index];
    internal override bool Boolean(int index) => Items[index];
    internal override void Set(int index, PhysicalValues source, int sourceIndex) => Items[index] = source.Boolean(sourceIndex);
}

internal sealed class Int32Values(int[] items) : PhysicalValues {
    internal readonly int[] Items = items;
    internal override int Count => Items.Length;
    internal override object Box(int index) => Items[index];
    internal override int Int32(int index) => Items[index];
    internal override void Set(int index, PhysicalValues source, int sourceIndex) => Items[index] = source.Int32(sourceIndex);
}

internal sealed class Int64Values(long[] items) : PhysicalValues {
    internal readonly long[] Items = items;
    internal override int Count => Items.Length;
    internal override object Box(int index) => Items[index];
    internal override long Int64(int index) => Items[index];
    internal override void Set(int index, PhysicalValues source, int sourceIndex) => Items[index] = source.Int64(sourceIndex);
}

internal sealed class SingleValues(float[] items) : PhysicalValues {
    internal readonly float[] Items = items;
    internal override int Count => Items.Length;
    internal override object Box(int index) => Items[index];
    internal override float Single(int index) => Items[index];
    internal override void Set(int index, PhysicalValues source, int sourceIndex) => Items[index] = source.Single(sourceIndex);
}

internal sealed class DoubleValues(double[] items) : PhysicalValues {
    internal readonly double[] Items = items;
    internal override int Count => Items.Length;
    internal override object Box(int index) => Items[index];
    internal override double Double(int index) => Items[index];
    internal override void Set(int index, PhysicalValues source, int sourceIndex) => Items[index] = source.Double(sourceIndex);
}

/// <summary>Byte arrays for INT96, BYTE_ARRAY and FIXED_LEN_BYTE_ARRAY values.</summary>
internal sealed class BytesValues(byte[][] items) : PhysicalValues {
    internal readonly byte[][] Items = items;
    internal override int Count => Items.Length;
    internal override object Box(int index) => Items[index];
    internal override byte[] Bytes(int index) => Items[index];
    internal override void Set(int index, PhysicalValues source, int sourceIndex) => Items[index] = source.Bytes(sourceIndex);
}

/// <summary>Dictionary-encoded values: each entry is an index into the column chunk's dictionary.</summary>
internal sealed class DictionaryValues(PhysicalValues dictionary, int[] indices) : PhysicalValues {
    internal readonly PhysicalValues Dictionary = dictionary;
    internal readonly int[] Indices = indices;
    internal override int Count => Indices.Length;
    internal override object Box(int index) => Dictionary.Box(Indices[index]);
    internal override bool Boolean(int index) => Dictionary.Boolean(Indices[index]);
    internal override int Int32(int index) => Dictionary.Int32(Indices[index]);
    internal override long Int64(int index) => Dictionary.Int64(Indices[index]);
    internal override float Single(int index) => Dictionary.Single(Indices[index]);
    internal override double Double(int index) => Dictionary.Double(Indices[index]);
    internal override byte[] Bytes(int index) => Dictionary.Bytes(Indices[index]);
    internal override void Set(int index, PhysicalValues source, int sourceIndex) => throw new InvalidOperationException();
}
