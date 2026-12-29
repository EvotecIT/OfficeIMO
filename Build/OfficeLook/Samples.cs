using System.Buffers.Binary;
using System.IO.Compression;
using OfficeIMO.Drawing;

namespace OfficeIMO.OfficeLook;

/// <summary>Colors, pictures, sound and chart data shared by the three generators. Everything is made up here.</summary>
internal static class Samples {
    internal static readonly OfficeColor Navy = OfficeColor.Parse("1F3864");
    internal static readonly OfficeColor Blue = OfficeColor.Parse("2E75B6");
    internal static readonly OfficeColor Orange = OfficeColor.Parse("ED7D31");
    internal static readonly OfficeColor Green = OfficeColor.Parse("548235");
    internal static readonly OfficeColor Red = OfficeColor.Parse("C00000");
    internal static readonly OfficeColor Gold = OfficeColor.Parse("FFC000");
    internal static readonly OfficeColor Gray = OfficeColor.Parse("7F7F7F");
    internal static readonly OfficeColor White = OfficeColor.Parse("FFFFFF");
    internal static readonly OfficeColor Pale = OfficeColor.Parse("DDEBF7");

    internal const string PictureLook = "red top left, green top right, blue bottom left, yellow bottom right, white disc in the middle";

    internal static OfficeLength Cm(double value) => OfficeLength.Centimeters(value);
    internal static OfficeLength Pt(double value) => OfficeLength.Points(value);

    /// <summary>A picture whose four corners differ, so a wrong crop, flip or rotation is visible at once.</summary>
    internal static byte[] Picture(int width = 320, int height = 200) {
        byte[] rows = new byte[height * (width * 3 + 1)];
        int target = 0;
        for (int y = 0; y < height; y++) {
            rows[target++] = 0;
            for (int x = 0; x < width; x++) {
                bool left = x < width / 2, top = y < height / 2;
                (byte r, byte g, byte b) = (left, top) switch {
                    (true, true) => ((byte)200, (byte)30, (byte)30),
                    (false, true) => ((byte)30, (byte)150, (byte)60),
                    (true, false) => ((byte)30, (byte)80, (byte)190),
                    _ => ((byte)245, (byte)200, (byte)30)
                };
                double dx = x - width / 2d, dy = y - height / 2d;
                if (dx * dx + dy * dy < height * height / 25d) (r, g, b) = (255, 255, 255);
                rows[target++] = r; rows[target++] = g; rows[target++] = b;
            }
        }
        using var data = new MemoryStream();
        using (var zlib = new ZLibStream(data, CompressionLevel.Optimal, leaveOpen: true)) zlib.Write(rows);
        byte[] header = new byte[13];
        BinaryPrimitives.WriteInt32BigEndian(header, width);
        BinaryPrimitives.WriteInt32BigEndian(header.AsSpan(4), height);
        header[8] = 8; header[9] = 2;
        using var png = new MemoryStream();
        png.Write(new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A });
        WriteChunk(png, "IHDR", header);
        WriteChunk(png, "IDAT", data.ToArray());
        WriteChunk(png, "IEND", Array.Empty<byte>());
        return png.ToArray();
    }

    private static void WriteChunk(Stream target, string type, byte[] data) {
        byte[] body = new byte[4 + data.Length];
        for (int index = 0; index < 4; index++) body[index] = (byte)type[index];
        data.CopyTo(body, 4);
        Span<byte> number = stackalloc byte[4];
        BinaryPrimitives.WriteInt32BigEndian(number, data.Length);
        target.Write(number);
        target.Write(body);
        uint crc = 0xFFFFFFFF;
        foreach (byte value in body) {
            crc ^= value;
            for (int bit = 0; bit < 8; bit++) crc = (crc & 1) != 0 ? (crc >> 1) ^ 0xEDB88320 : crc >> 1;
        }
        BinaryPrimitives.WriteUInt32BigEndian(number, ~crc);
        target.Write(number);
    }

    /// <summary>One second of a quiet 440 Hz tone.</summary>
    internal static byte[] Tone() {
        const int rate = 8000;
        using var stream = new MemoryStream();
        using var writer = new BinaryWriter(stream);
        writer.Write("RIFF"u8); writer.Write(36 + rate); writer.Write("WAVEfmt "u8);
        writer.Write(16); writer.Write((short)1); writer.Write((short)1);
        writer.Write(rate); writer.Write(rate); writer.Write((short)1); writer.Write((short)8);
        writer.Write("data"u8); writer.Write(rate);
        for (int index = 0; index < rate; index++) writer.Write((byte)(128 + 30 * Math.Sin(index * 2 * Math.PI * 440 / rate)));
        return stream.ToArray();
    }

    internal static OfficeChartData Quarters() => new(
        new[] { "Q1", "Q2", "Q3", "Q4" },
        new[] {
            new OfficeSeries("North", new[] { 42d, 55, 61, 78 }),
            new OfficeSeries("South", new[] { 35d, 38, 52, 49 }),
            new OfficeSeries("West", new[] { 20d, 28, 25, 40 })
        });

    internal static OfficeChartData OneSeries() => new(
        new[] { "Rent", "Salaries", "Travel", "Software" },
        new[] { new OfficeSeries("Cost", new[] { 40d, 30, 20, 10 }) });

    /// <summary>Every chart type, data that suits it, and what a correct chart shows.</summary>
    internal static IReadOnlyList<ChartSample> Charts() {
        const string quarters = "Q1 to Q4 for North, South and West";
        const string colors = "three different series colors and a legend with three names";
        var list = new List<ChartSample>();
        void Add(OfficeChartType type, string name, OfficeChartData data, string expected) => list.Add(new ChartSample(type, name, data, expected));

        Add(OfficeChartType.ColumnClustered, "Clustered column", Quarters(), $"{quarters} as side-by-side columns, {colors}. The tallest column is North in Q4 (78).");
        Add(OfficeChartType.ColumnStacked, "Stacked column", Quarters(), $"{quarters}: one column per quarter with three stacked colors. Q4 is the tallest (167).");
        Add(OfficeChartType.ColumnStacked100, "100% stacked column", Quarters(), $"{quarters}: four columns of the same height with three colors, value axis from 0% to 100%.");
        Add(OfficeChartType.BarClustered, "Clustered bar", Quarters(), $"{quarters} as side-by-side horizontal bars, {colors}.");
        Add(OfficeChartType.BarStacked, "Stacked bar", Quarters(), $"{quarters}: one horizontal bar per quarter with three stacked colors.");
        Add(OfficeChartType.BarStacked100, "100% stacked bar", Quarters(), $"{quarters}: four horizontal bars of the same length, value axis from 0% to 100%.");
        Add(OfficeChartType.Line, "Line", Quarters(), $"{quarters} as three lines, {colors}. The lines are straight, not smoothed.");
        Add(OfficeChartType.LineStacked, "Stacked line", Quarters(), $"{quarters}: three lines on top of each other that never cross. The top line ends at 167.");
        Add(OfficeChartType.LineStacked100, "100% stacked line", Quarters(), $"{quarters}: three lines, the top one flat at 100%.");
        Add(OfficeChartType.Area, "Area", Quarters(), $"{quarters} as three filled areas, {colors}. Areas in front may cover those behind.");
        Add(OfficeChartType.AreaStacked, "Stacked area", Quarters(), $"{quarters}: three filled bands on top of each other, all visible. The top ends at 167.");
        Add(OfficeChartType.AreaStacked100, "100% stacked area", Quarters(), $"{quarters}: three filled bands that together fill the plot up to 100%.");
        Add(OfficeChartType.Pie, "Pie", OneSeries(), "Four slices in four different colors: Rent 40%, Salaries 30%, Travel 20%, Software 10%. The legend has four names.");
        Add(OfficeChartType.Doughnut, "Doughnut", OneSeries(), "A ring with four slices in four different colors (40%, 30%, 20%, 10%) and a legend with four names.");
        Add(OfficeChartType.Pie3D, "3-D pie", OneSeries(), "A tilted pie with thickness and four slices in four different colors.");
        var split = new OfficeChartData(new[] { "Rent", "Salaries", "Travel", "Software", "Post", "Phones" },
            new[] { new OfficeSeries("Cost", new[] { 40d, 30, 12, 8, 6, 4 }) });
        Add(OfficeChartType.PieOfPie, "Pie of pie", split, "A large pie, a smaller pie to its right with the smallest costs, and two lines that connect them.");
        Add(OfficeChartType.BarOfPie, "Bar of pie", split, "A large pie, a stacked column to its right with the smallest costs, and two lines that connect them.");
        Add(OfficeChartType.Radar, "Radar", new OfficeChartData(new[] { "Speed", "Price", "Support", "Design", "Safety" }, new[] {
            new OfficeSeries("Model A", new[] { 8d, 6, 7, 9, 5 }), new OfficeSeries("Model B", new[] { 5d, 9, 6, 4, 8 }) }),
            "A web with five corners (Speed, Price, Support, Design, Safety) and two closed lines in different colors.");
        Add(OfficeChartType.Scatter, "Scatter", new OfficeChartData(new[] { "1", "2", "4", "7", "9" }, new[] {
            new OfficeSeries("Trial 1", new[] { 3d, 5, 4, 8, 9 }) { XValues = new[] { 1d, 2, 4, 7, 9 }, ShowMarkers = true, ConnectLine = false },
            new OfficeSeries("Trial 2", new[] { 1d, 2, 6, 5, 7 }) { XValues = new[] { 1.5d, 3, 5, 6, 8 }, ShowMarkers = true, ConnectLine = false } }),
            "Two groups of five separate dots in different colors with no line between them. Trial 1 sits at 1, 2, 4, 7 and 9, Trial 2 at 1.5, 3, 5, 6 and 8.");
        Add(OfficeChartType.Bubble, "Bubble", new OfficeChartData(new[] { "1", "2", "3", "4" }, new[] {
            new OfficeSeries("Shops", new[] { 20d, 35, 25, 45 }) { XValues = new[] { 1d, 2, 3, 4 }, BubbleSizes = new[] { 5d, 20, 10, 40 } } }),
            "Four round bubbles of clearly different size, the largest at the top right (4, 45), the smallest at the bottom left.");
        foreach ((OfficeChartType type, string name, string look) in new[] {
            (OfficeChartType.Column3DClustered, "3-D clustered column", "side-by-side columns with depth"),
            (OfficeChartType.Column3DStacked, "3-D stacked column", "one column with depth per quarter, three stacked colors"),
            (OfficeChartType.Column3DStacked100, "3-D 100% stacked column", "four columns with depth and the same height, axis to 100%"),
            (OfficeChartType.Bar3DClustered, "3-D clustered bar", "side-by-side horizontal bars with depth"),
            (OfficeChartType.Bar3DStacked, "3-D stacked bar", "one horizontal bar with depth per quarter, three stacked colors"),
            (OfficeChartType.Bar3DStacked100, "3-D 100% stacked bar", "four horizontal bars with depth and the same length, axis to 100%"),
            (OfficeChartType.Line3D, "3-D line", "three ribbons, one behind the other"),
            (OfficeChartType.Area3D, "3-D area", "three filled walls, one behind the other"),
            (OfficeChartType.Area3DStacked, "3-D stacked area", "three bands with depth on top of each other"),
            (OfficeChartType.Area3DStacked100, "3-D 100% stacked area", "three bands with depth that fill the plot up to 100%") })
            Add(type, name, Quarters(), $"{quarters}: {look}, {colors}.");
        Add(OfficeChartType.Stock, "Stock", new OfficeChartData(new[] { "Mon", "Tue", "Wed", "Thu", "Fri" }, new[] {
            new OfficeSeries("Open", new[] { 20d, 24, 23, 27, 25 }), new OfficeSeries("High", new[] { 26d, 28, 29, 31, 30 }),
            new OfficeSeries("Low", new[] { 18d, 21, 20, 24, 22 }), new OfficeSeries("Close", new[] { 24d, 23, 27, 25, 29 }) }),
            "Five candles, Monday to Friday: a thin vertical line from low to high and a box between open and close. No four colored lines from left to right.");
        var grid = new OfficeChartData(new[] { "1", "2", "3", "4", "5", "6" }, new[] {
            new OfficeSeries("A", new[] { 2d, 4, 6, 6, 4, 2 }), new OfficeSeries("B", new[] { 4d, 8, 12, 12, 8, 4 }),
            new OfficeSeries("C", new[] { 6d, 12, 18, 18, 12, 6 }), new OfficeSeries("D", new[] { 4d, 8, 12, 12, 8, 4 }) });
        Add(OfficeChartType.Surface, "Surface", grid, "A 3-D hill with its top in the middle, colored in bands by height.");
        Add(OfficeChartType.SurfaceWireframe, "Wireframe surface", grid, "The same 3-D hill drawn with colored lines only, no filled bands.");
        Add(OfficeChartType.SurfaceContour, "Contour", grid, "The hill seen from above: filled color bands around a center.");
        Add(OfficeChartType.SurfaceContourWireframe, "Wireframe contour", grid, "The hill seen from above, drawn with colored lines only.");
        Add(OfficeChartType.Funnel, "Funnel", new OfficeChartData(new[] { "Visits", "Leads", "Offers", "Orders" },
            new[] { new OfficeSeries("Count", new[] { 500d, 300, 150, 60 }) }), "Four centered horizontal bars that get shorter from top (500) to bottom (60), each with its name.");
        Add(OfficeChartType.Waterfall, "Waterfall", new OfficeChartData(new[] { "Start", "Sales", "Refunds", "Costs", "End" },
            new[] { new OfficeSeries("Cash", new[] { 100d, 60, -20, -45, 95 }) { Totals = new[] { 0, 4 } } }),
            "Five floating steps: Start 100 from the axis, up 60, down 20, down 45, and End 95 standing on the axis again. Increase, decrease and total have different colors.");
        Add(OfficeChartType.BoxWhisker, "Box and whisker", new OfficeChartData(Enumerable.Repeat("Trips", 7).ToArray(), new[] {
            new OfficeSeries("Team A", new[] { 12d, 15, 18, 20, 22, 25, 40 }), new OfficeSeries("Team B", new[] { 8d, 14, 15, 16, 17, 18, 24 }) }),
            "Two boxes side by side in two colors, each with whiskers above and below, a line for the median and a cross for the average.");
        Add(OfficeChartType.Treemap, "Treemap", new OfficeChartData(new[] { "Fruit", "Bread", "Milk", "Fish", "Tea" },
            new[] { new OfficeSeries("Sales", new[] { 50d, 30, 25, 15, 10 }) }), "Rectangles that fill the whole plot, sized by value: Fruit is the largest, Tea the smallest. Names are visible.");
        Add(OfficeChartType.Sunburst, "Sunburst", new OfficeChartData(new[] { "Fruit", "Bread", "Milk", "Fish", "Tea" },
            new[] { new OfficeSeries("Sales", new[] { 50d, 30, 25, 15, 10 }) }), "A ring with five parts in different colors, Fruit the largest. Names are visible.");
        Add(OfficeChartType.Histogram, "Histogram", new OfficeChartData(Enumerable.Range(1, 16).Select(value => value.ToString()).ToArray(),
            new[] { new OfficeSeries("Minutes", new[] { 3d, 5, 6, 8, 9, 10, 11, 12, 12, 13, 14, 15, 17, 19, 22, 28 }) }),
            "Touching columns that count the values per range, tallest at the left and falling to the right. The axis shows ranges such as [3, 12].");
        Add(OfficeChartType.Pareto, "Pareto", new OfficeChartData(new[] { "Late", "Broken", "Wrong", "Lost", "Other" },
            new[] { new OfficeSeries("Complaints", new[] { 45d, 25, 15, 10, 5 }) }), "Columns from tallest (Late) to shortest (Other), and a line that climbs to 100% on a second axis at the right.");
        return list;
    }
}

internal sealed record ChartSample(OfficeChartType Type, string Name, OfficeChartData Data, string Expected) {
    /// <summary>Whether the chart belongs to the kinds that Office 2016 added, which have fewer options.</summary>
    internal bool IsOffice2016 => Type is OfficeChartType.Funnel or OfficeChartType.Waterfall or OfficeChartType.BoxWhisker or OfficeChartType.Treemap
        or OfficeChartType.Sunburst or OfficeChartType.Histogram or OfficeChartType.Pareto;
}
