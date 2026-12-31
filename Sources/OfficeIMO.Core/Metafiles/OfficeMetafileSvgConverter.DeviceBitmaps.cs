namespace OfficeIMO.Drawing;

internal static partial class OfficeMetafileSvgConverter {
    // The colours Windows keeps in every palette: ten at the start and ten at the end.
    private static readonly int[] SystemColors = {
        0x000000, 0x000080, 0x008000, 0x008080, 0x800000, 0x800080, 0x808000, 0xC0C0C0, 0xC0DCC0, 0xF0CAA6,
        0xF0FBFF, 0xA4A0A0, 0x808080, 0x0000FF, 0x00FF00, 0x00FFFF, 0xFF0000, 0xFF00FF, 0xFFFF00, 0xFFFFFF
    };

    /// <summary>A logical palette. Changing its entries changes what every device context with it draws from then on.</summary>
    private sealed class MetafilePalette {
        internal int[] Colors { get; set; } = Array.Empty<int>();
    }

    /// <summary>A palette entry of a device context; without a palette of its own the system colours.</summary>
    private static int PaletteColor(DeviceContext state, int index, int count = 256) {
        if (state.Palette is { } palette) return index < palette.Colors.Length ? palette.Colors[index] : 0;
        if (count <= 16) return SystemColors[index < 8 ? index : index + 4];
        return index < 10 ? SystemColors[index] : index is >= 246 and < 256 ? SystemColors[index - 236] : 0;
    }

    /// <summary>Reads a colour, which can also be an index into the palette.</summary>
    private static int ReadColor(SvgCanvas canvas, byte[] data, int offset) {
        uint value = ReadUInt32(data, offset);
        return value >> 24 == 1 ? PaletteColor(canvas.State, (int)(value & 0xFFFF)) : (int)(value & 0xFFFFFF);
    }

    private static MetafilePalette ReadPalette(SvgCanvas canvas, byte[] data, int offset, int count, int end) {
        var palette = new MetafilePalette { Colors = new int[Math.Max(0, Math.Min(count, (end - offset) / 4))] };
        WritePaletteEntries(canvas, palette, data, offset, 0, palette.Colors.Length, end);
        return palette;
    }

    // An entry holds red, green, blue and flags, in this order.
    private static void WritePaletteEntries(SvgCanvas canvas, MetafilePalette palette, byte[] data, int offset, long start, long count, int end) {
        count = Math.Min(count, Math.Min(palette.Colors.Length - start, (end - offset) / 4));
        if (start < 0 || count <= 0 || !canvas.TryChargeBitmap(0, count)) return;
        for (int index = 0; index < count; index++) palette.Colors[start + index] = ReadInt32(data, offset + index * 4) & 0xFFFFFF;
    }

    private static void ResizePalette(SvgCanvas canvas, MetafilePalette palette, long count) {
        if (count is < 0 or > 65536 || !canvas.TryChargeBitmap(0, count)) return;
        int[] colors = palette.Colors;
        Array.Resize(ref colors, (int)count);
        palette.Colors = colors;
    }

    /// <summary>Gives a bitmap whose pixels stand for entries of the palette a colour table.</summary>
    /// <param name="canvas">The picture with the palette.</param>
    /// <param name="source">The bitmap.</param>
    /// <param name="usage">1 when its table holds palette indexes, 2 when the pixels are palette indexes themselves.</param>
    private static BitmapSource ResolvePalette(SvgCanvas canvas, BitmapSource source, int usage) {
        if (usage == 0 || !source.IsValid || ReadInt32(source.Data, source.InfoOffset) is not 40 || source.InfoSize < 40) return source;
        int bits = ReadUInt16(source.Data, source.InfoOffset + 14);
        // Bitmaps with colours in their pixels have no table.
        if (bits is not (1 or 4 or 8)) return source;
        int count = 1 << bits, info = 40 + count * 4;
        if (!canvas.TryChargeBitmap(0, source.BitsSize + (long)info)) return default;
        var data = new byte[info + source.BitsSize];
        Buffer.BlockCopy(source.Data, source.InfoOffset, data, 0, 40);
        WriteInt32(data, 32, count);
        for (int index = 0; index < count; index++) {
            int entry = 40 + index * 2;
            int from = usage == 1 ? entry + 2 <= source.InfoSize ? ReadUInt16(source.Data, source.InfoOffset + entry) : 0 : index;
            WriteTableColor(data, 40 + index * 4, PaletteColor(canvas.State, from));
        }
        Buffer.BlockCopy(source.Data, source.BitsOffset, data, info, source.BitsSize);
        return new BitmapSource(data, 0, info, info, source.BitsSize);
    }

    /// <summary>Reads a device-dependent bitmap (Bitmap16) as a device-independent one.</summary>
    /// <param name="canvas">The picture with the palette and the colours of monochrome bitmaps.</param>
    /// <param name="data">The metafile.</param>
    /// <param name="offset">The bitmap header.</param>
    /// <param name="bits">The first row.</param>
    /// <param name="end">The end of the record.</param>
    private static BitmapSource ReadDeviceBitmap(SvgCanvas canvas, byte[] data, int offset, int bits, int end) {
        if (bits > end) return default;
        int width = ReadInt16(data, offset + 2), height = ReadInt16(data, offset + 4), stride = ReadInt16(data, offset + 6);
        int planes = data[offset + 8], depth = data[offset + 9];
        if (width <= 0 || height <= 0 || planes != 1 || depth is not (1 or 4 or 8 or 16 or 24 or 32)) return default;
        int used = (width * depth + 7) / 8, target = (used + 3) / 4 * 4;
        int colors = depth <= 8 ? 1 << depth : 0, info = 40 + colors * 4;
        if (stride < used || (long)stride * (height - 1) + used > end - bits || !canvas.TryChargeBitmap(0, (long)target * height + info)) return default;
        var bitmap = new byte[info + target * height];
        WriteInt32(bitmap, 0, 40);
        WriteInt32(bitmap, 4, width);
        // The rows run from the top.
        WriteInt32(bitmap, 8, -height);
        bitmap[12] = 1;
        bitmap[14] = (byte)depth;
        for (int index = 0; index < colors; index++)
            WriteTableColor(bitmap, 40 + index * 4, depth == 1 ? index == 0 ? canvas.State.TextColor : canvas.State.BackgroundColor : PaletteColor(canvas.State, index, colors));
        for (int row = 0; row < height; row++) Buffer.BlockCopy(data, bits + row * stride, bitmap, info + row * target, used);
        return new BitmapSource(bitmap, 0, info, info, target * height);
    }

    private static void WriteTableColor(byte[] table, int offset, int color) {
        table[offset] = (byte)(color >> 16);
        table[offset + 1] = (byte)(color >> 8);
        table[offset + 2] = (byte)color;
    }
}
