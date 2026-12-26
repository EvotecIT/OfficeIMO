namespace OfficeIMO.Drawing;

/// <summary>Counts opaque colors and reduces them to a palette.</summary>
/// <remarks>
/// Colors are counted exactly up to a fixed number and grouped into bounded bins above it, so the memory does not grow with the image.
/// Reduction splits the group with the largest weighted squared error at its best cut until the palette is full, and then moves
/// every entry to the center of the colors nearest to it.
/// </remarks>
internal sealed class OfficeColorHistogram {
    private const int MaximumExactColors = 65536;
    // More colliding colors than this only occur in crafted images. They are counted in bins, which a full palette never needs.
    private const int MaximumProbes = 256;
    private const int RefinementPasses = 3;
    private int[] _keys = new int[1024];
    private long[] _weights = new long[1024];
    private long[]? _binWeights;
    private long[]? _binRed;
    private long[]? _binGreen;
    private long[]? _binBlue;

    /// <summary>Distinct colors counted so far; not maintained once <see cref="IsExact"/> is false.</summary>
    internal int Count { get; private set; }

    /// <summary>Whether every distinct color is still counted on its own.</summary>
    internal bool IsExact => _binWeights == null;

    /// <summary>Counts one 0xRRGGBB color.</summary>
    internal void Add(int rgb, long weight = 1L) {
        if (_binWeights != null) {
            AddToBin(rgb, weight);
            return;
        }
        int slot = FindSlot(_keys, rgb);
        if (slot < 0 || _keys[slot] == 0) {
            if (slot < 0 || Count == MaximumExactColors) {
                SwitchToBins();
                AddToBin(rgb, weight);
                return;
            }
            _keys[slot] = rgb + 1;
            Count++;
            _weights[slot] = weight;
            if (Count * 2 > _keys.Length) Grow();
            return;
        }
        _weights[slot] += weight;
    }

    internal bool Contains(int rgb) {
        int slot = FindSlot(_keys, rgb);
        return slot >= 0 && _keys[slot] != 0;
    }

    /// <summary>Whether every color counted here is also counted in <paramref name="other"/>.</summary>
    internal bool IsSubsetOf(OfficeColorHistogram other) {
        if (!IsExact || !other.IsExact || Count > other.Count) return false;
        foreach (int key in _keys) if (key != 0 && !other.Contains(key - 1)) return false;
        return true;
    }

    /// <summary>Returns the palette as 0xRRGGBB values; <paramref name="exact"/> tells whether it holds every counted color.</summary>
    internal int[] CreatePalette(int maximumColors, out bool exact, CancellationToken cancellationToken) {
        exact = IsExact && Count <= maximumColors;
        if (exact) {
            var colors = new int[Count];
            int next = 0;
            foreach (int key in _keys) if (key != 0) colors[next++] = key - 1;
            Array.Sort(colors);
            return colors;
        }
        return Reduce(CollectSamples(), maximumColors, cancellationToken);
    }

    private static int[] Reduce(Samples samples, int maximumColors, CancellationToken cancellationToken) {
        var order = new int[samples.Weight.Length];
        for (int index = 0; index < order.Length; index++) order[index] = index;
        var sortKeys = new float[order.Length];
        var boxes = new List<Box>(maximumColors) { Box.Measure(samples, order, 0, order.Length) };
        while (boxes.Count < maximumColors) {
            cancellationToken.ThrowIfCancellationRequested();
            int widest = -1;
            double error = 0D;
            for (int index = 0; index < boxes.Count; index++) {
                if (boxes[index].Error <= error || boxes[index].Length < 2) continue;
                error = boxes[index].Error;
                widest = index;
            }
            if (widest < 0) break;
            Box box = boxes[widest];
            int cut = FindCut(samples, order, sortKeys, box);
            boxes[widest] = Box.Measure(samples, order, box.Start, cut - box.Start);
            boxes.Add(Box.Measure(samples, order, cut, box.Start + box.Length - cut));
        }

        var palette = new int[boxes.Count];
        for (int index = 0; index < palette.Length; index++) palette[index] = Pack(boxes[index].Red, boxes[index].Green, boxes[index].Blue);
        for (int pass = 0; pass < RefinementPasses; pass++) Refine(samples, palette, snap: pass == RefinementPasses - 1, cancellationToken);
        return palette;
    }

    /// <summary>Sorts the box along its widest axis and returns the start of its second half at the largest error reduction.</summary>
    private static int FindCut(Samples samples, int[] order, float[] sortKeys, Box box) {
        float[] axis = box.Axis == 0 ? samples.Red : box.Axis == 1 ? samples.Green : samples.Blue;
        int end = box.Start + box.Length;
        double totalWeight = 0D, totalSum = 0D;
        for (int index = box.Start; index < end; index++) {
            int sample = order[index];
            sortKeys[index] = axis[sample];
            totalWeight += samples.Weight[sample];
            totalSum += (double)axis[sample] * samples.Weight[sample];
        }
        Array.Sort(sortKeys, order, box.Start, box.Length);
        int cut = box.Start + 1;
        double best = -1D, weight = 0D, sum = 0D;
        for (int index = box.Start; index < end - 1; index++) {
            int sample = order[index];
            weight += samples.Weight[sample];
            sum += (double)axis[sample] * samples.Weight[sample];
            double distance = sum / weight - (totalSum - sum) / (totalWeight - weight);
            double gain = weight * (totalWeight - weight) * distance * distance;
            if (gain <= best) continue;
            best = gain;
            cut = index + 1;
        }
        return cut;
    }

    /// <summary>Moves every entry to the weighted center of its nearest samples.</summary>
    private static void Refine(Samples samples, int[] palette, bool snap, CancellationToken cancellationToken) {
        var map = new OfficePaletteMap(palette);
        var weight = new double[palette.Length];
        var red = new double[palette.Length];
        var green = new double[palette.Length];
        var blue = new double[palette.Length];
        var heaviest = new int[palette.Length];
        for (int index = 0; index < heaviest.Length; index++) heaviest[index] = -1;
        for (int sample = 0; sample < samples.Weight.Length; sample++) {
            if ((sample & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            int entry = map.Find(Round(samples.Red[sample]), Round(samples.Green[sample]), Round(samples.Blue[sample]));
            double sampleWeight = samples.Weight[sample];
            weight[entry] += sampleWeight;
            red[entry] += samples.Red[sample] * sampleWeight;
            green[entry] += samples.Green[sample] * sampleWeight;
            blue[entry] += samples.Blue[sample] * sampleWeight;
            if (heaviest[entry] < 0 || sampleWeight > samples.Weight[heaviest[entry]]) heaviest[entry] = sample;
        }
        for (int entry = 0; entry < palette.Length; entry++) {
            if (weight[entry] <= 0D) continue;
            int sample = heaviest[entry];
            // A color that fills most of its group, such as a flat background, stays exact instead of drifting to the average.
            palette[entry] = snap && samples.Weight[sample] * 2D > weight[entry]
                ? Pack(samples.Red[sample], samples.Green[sample], samples.Blue[sample])
                : Pack(red[entry] / weight[entry], green[entry] / weight[entry], blue[entry] / weight[entry]);
        }
    }

    private Samples CollectSamples() {
        if (_binWeights == null) {
            var exact = new Samples(Count);
            int next = 0;
            for (int slot = 0; slot < _keys.Length; slot++) {
                if (_keys[slot] == 0) continue;
                int rgb = _keys[slot] - 1;
                exact.Set(next++, rgb >> 16, (rgb >> 8) & 255, rgb & 255, _weights[slot]);
            }
            return exact;
        }
        int used = 0;
        foreach (long weight in _binWeights) if (weight != 0L) used++;
        var binned = new Samples(used);
        int target = 0;
        for (int bin = 0; bin < _binWeights.Length; bin++) {
            double weight = _binWeights[bin];
            if (weight == 0D) continue;
            binned.Set(target++, _binRed![bin] / weight, _binGreen![bin] / weight, _binBlue![bin] / weight, weight);
        }
        return binned;
    }

    private void SwitchToBins() {
        _binWeights = new long[65536];
        _binRed = new long[65536];
        _binGreen = new long[65536];
        _binBlue = new long[65536];
        for (int slot = 0; slot < _keys.Length; slot++) if (_keys[slot] != 0) AddToBin(_keys[slot] - 1, _weights[slot]);
        _keys = new int[2];
        _weights = new long[2];
    }

    private void AddToBin(int rgb, long weight) {
        int red = rgb >> 16, green = (rgb >> 8) & 255, blue = rgb & 255;
        int bin = red >> 3 << 11 | green >> 2 << 5 | blue >> 3;
        _binWeights![bin] += weight;
        _binRed![bin] += red * weight;
        _binGreen![bin] += green * weight;
        _binBlue![bin] += blue * weight;
    }

    private void Grow() {
        var keys = new int[_keys.Length * 2];
        var weights = new long[keys.Length];
        for (int slot = 0; slot < _keys.Length; slot++) {
            if (_keys[slot] == 0) continue;
            int target = FindSlot(keys, _keys[slot] - 1);
            if (target < 0) {
                SwitchToBins();
                return;
            }
            keys[target] = _keys[slot];
            weights[target] = _weights[slot];
        }
        _keys = keys;
        _weights = weights;
    }

    /// <summary>Returns the slot of the color or a free slot for it, or -1 when too many other colors are in the way.</summary>
    private static int FindSlot(int[] keys, int rgb) {
        int mask = keys.Length - 1;
        int slot = (int)(((uint)rgb * 2654435761U) >> 8) & mask;
        for (int probe = 0; probe <= MaximumProbes; probe++) {
            if (keys[slot] == 0 || keys[slot] == rgb + 1) return slot;
            slot = (slot + 1) & mask;
        }
        return -1;
    }

    private static int Round(double value) => value <= 0D ? 0 : value >= 255D ? 255 : (int)(value + 0.5D);

    private static int Pack(double red, double green, double blue) => Round(red) << 16 | Round(green) << 8 | Round(blue);

    private sealed class Samples {
        internal Samples(int count) {
            Red = new float[count];
            Green = new float[count];
            Blue = new float[count];
            Weight = new double[count];
        }

        internal float[] Red { get; }
        internal float[] Green { get; }
        internal float[] Blue { get; }
        internal double[] Weight { get; }

        internal void Set(int index, double red, double green, double blue, double weight) {
            Red[index] = (float)red;
            Green[index] = (float)green;
            Blue[index] = (float)blue;
            Weight[index] = weight;
        }
    }

    private readonly struct Box {
        private Box(int start, int length, double red, double green, double blue, int axis, double error) {
            Start = start;
            Length = length;
            Red = red;
            Green = green;
            Blue = blue;
            Axis = axis;
            Error = error;
        }

        internal int Start { get; }
        internal int Length { get; }
        internal double Red { get; }
        internal double Green { get; }
        internal double Blue { get; }
        internal int Axis { get; }
        internal double Error { get; }

        internal static Box Measure(Samples samples, int[] order, int start, int length) {
            double weight = 0D, red = 0D, green = 0D, blue = 0D;
            for (int index = start; index < start + length; index++) {
                int sample = order[index];
                double w = samples.Weight[sample];
                weight += w;
                red += samples.Red[sample] * w;
                green += samples.Green[sample] * w;
                blue += samples.Blue[sample] * w;
            }
            red /= weight;
            green /= weight;
            blue /= weight;
            double redError = 0D, greenError = 0D, blueError = 0D;
            for (int index = start; index < start + length; index++) {
                int sample = order[index];
                double w = samples.Weight[sample];
                double r = samples.Red[sample] - red, g = samples.Green[sample] - green, b = samples.Blue[sample] - blue;
                redError += r * r * w;
                greenError += g * g * w;
                blueError += b * b * w;
            }
            redError *= OfficePaletteMap.RedWeight;
            greenError *= OfficePaletteMap.GreenWeight;
            blueError *= OfficePaletteMap.BlueWeight;
            int axis = greenError >= redError && greenError >= blueError ? 1 : redError >= blueError ? 0 : 2;
            return new Box(start, length, red, green, blue, axis, redError + greenError + blueError);
        }
    }
}

/// <summary>Finds the nearest palette entry of a color. The eye notices green errors most and blue errors least.</summary>
internal sealed class OfficePaletteMap {
    internal const int RedWeight = 3;
    internal const int GreenWeight = 4;
    internal const int BlueWeight = 2;
    private const int CacheBits = 14;
    private readonly int[] _red;
    private readonly int[] _green;
    private readonly int[] _blue;
    private readonly int[] _entries;
    private readonly int[] _firstByGreen = new int[256];
    private readonly int[] _cachedColors = new int[1 << CacheBits];
    private readonly byte[] _cachedEntries = new byte[1 << CacheBits];

    /// <summary>Creates a map over 1 through 256 colors stored as 0xRRGGBB.</summary>
    internal OfficePaletteMap(int[] palette) {
        _entries = new int[palette.Length];
        var greens = new int[palette.Length];
        for (int index = 0; index < palette.Length; index++) {
            _entries[index] = index;
            greens[index] = ((palette[index] >> 8) & 255) << 8 | index;
        }
        Array.Sort(greens, _entries);
        _red = new int[palette.Length];
        _green = new int[palette.Length];
        _blue = new int[palette.Length];
        for (int index = 0; index < palette.Length; index++) {
            int rgb = palette[_entries[index]];
            _red[index] = rgb >> 16;
            _green[index] = (rgb >> 8) & 255;
            _blue[index] = rgb & 255;
        }
        int first = 0;
        for (int green = 0; green < 256; green++) {
            while (first < _green.Length && _green[first] < green) first++;
            _firstByGreen[green] = first;
        }
    }

    internal int Find(int red, int green, int blue) {
        int rgb = red << 16 | green << 8 | blue;
        int slot = (int)(((uint)rgb * 2654435761U) >> (32 - CacheBits));
        if (_cachedColors[slot] == rgb + 1) return _cachedEntries[slot];
        int entry = Search(red, green, blue);
        _cachedColors[slot] = rgb + 1;
        _cachedEntries[slot] = (byte)entry;
        return entry;
    }

    // Entries are ordered by green, so the search walks outward and stops once green alone is farther than the best match.
    private int Search(int red, int green, int blue) {
        int up = _firstByGreen[green];
        int down = up - 1;
        int best = int.MaxValue;
        int entry = 0;
        while (up < _green.Length || down >= 0) {
            if (up < _green.Length && !Consider(up, red, green, blue, ref best, ref entry)) up = _green.Length;
            else up++;
            if (down >= 0 && !Consider(down, red, green, blue, ref best, ref entry)) down = -1;
            else down--;
        }
        return entry;
    }

    private bool Consider(int position, int red, int green, int blue, ref int best, ref int entry) {
        int difference = _green[position] - green;
        int distance = GreenWeight * difference * difference;
        if (distance >= best) return false;
        difference = _red[position] - red;
        distance += RedWeight * difference * difference;
        difference = _blue[position] - blue;
        distance += BlueWeight * difference * difference;
        if (distance < best) {
            best = distance;
            entry = _entries[position];
        }
        return true;
    }
}
