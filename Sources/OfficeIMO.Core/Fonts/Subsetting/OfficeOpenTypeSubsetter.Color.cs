namespace OfficeIMO.Drawing;

internal sealed partial class OfficeOpenTypeSubsetter {
    // Adds the glyphs that color glyphs are drawn from, so it runs before the outlines are written.
    private void SubsetColorTables(SortedDictionary<string, byte[]> tables) {
        if (tables.TryGetValue("COLR", out byte[]? colr)) {
            tables["COLR"] = SubsetLayers(colr);
            _glyphs.RemoveWhere(glyph => glyph >= _reader.GlyphCount);
        }
        if (tables.TryGetValue("sbix", out byte[]? sbix)) tables["sbix"] = SubsetAppleBitmaps(sbix);
        if (tables.TryGetValue("CBLC", out byte[]? locations) && tables.TryGetValue("CBDT", out byte[]? bitmaps)) {
            tables["CBLC"] = SubsetBitmaps(locations, bitmaps, out byte[] keptBitmaps);
            tables["CBDT"] = keptBitmaps;
        }
        if (tables.TryGetValue("SVG ", out byte[]? svg)) {
            byte[]? kept = SubsetSvgDocuments(svg);
            if (kept == null) tables.Remove("SVG ");
            else tables["SVG "] = kept;
        }
    }

    private byte[] SubsetLayers(byte[] colr) {
        int version = UInt16(colr, 0);
        if (version > 1) throw new NotSupportedException("The font uses an unknown COLR version.");
        bool paints = version == 1;
        var graph = new PaintSubset(this, colr);
        // Paints of variable fonts refer to delta sets by index, so they stay as they are.
        bool variable = paints && (Offset32(colr, 26) != 0 || Offset32(colr, 30) != 0);
        if (paints) graph.AddRoots(everyGlyph: variable);

        var records = new List<int>();
        int baseRecords = Offset32(colr, 4), layerRecords = Offset32(colr, 8), layerCount = 0;
        for (int index = 0, count = UInt16(colr, 2); index < count; index++) {
            int record = baseRecords + index * 6;
            if (!variable && !_glyphs.Contains(UInt16(colr, record))) continue;
            records.Add(record);
            layerCount += UInt16(colr, record + 4);
        }
        foreach (int record in records) {
            int first = layerRecords + UInt16(colr, record + 2) * 4;
            for (int layer = 0, count = UInt16(colr, record + 4); layer < count; layer++) {
                Work();
                _glyphs.Add(UInt16(colr, first + layer * 4));
            }
        }
        if (variable) return colr;
        // Glyphs that shared layers each get their own copy.
        if (layerCount > ushort.MaxValue) throw new NotSupportedException("The color glyphs have too many layers.");

        int header = paints ? 34 : 14;
        var result = new byte[header + records.Count * 6 + layerCount * 4];
        WriteUInt16(result, 0, version);
        WriteUInt16(result, 2, records.Count);
        WriteUInt32(result, 4, header);
        WriteUInt32(result, 8, header + records.Count * 6);
        WriteUInt16(result, 12, layerCount);
        int written = 0;
        for (int index = 0; index < records.Count; index++) {
            int record = records[index], count = UInt16(colr, record + 4);
            WriteUInt16(result, header + index * 6, UInt16(colr, record));
            WriteUInt16(result, header + index * 6 + 2, written);
            WriteUInt16(result, header + index * 6 + 4, count);
            Buffer.BlockCopy(colr, layerRecords + UInt16(colr, record + 2) * 4, result, header + records.Count * 6 + written * 4, count * 4);
            written += count;
        }
        return paints ? graph.Append(result) : result;
    }

    /// <summary>Copies the paint graphs of the kept color glyphs. Each paint is written once, before the paints it refers to.</summary>
    private sealed class PaintSubset {
        private const int MaximumDepth = 64;
        private readonly OfficeOpenTypeSubsetter _font;
        private readonly byte[] _colr;
        private readonly Dictionary<int, int> _rootPaints = new Dictionary<int, int>();
        private readonly SortedDictionary<int, int> _roots = new SortedDictionary<int, int>();
        // The paints in the order their graph is left, and the fields of each that hold an offset.
        private readonly List<int> _order = new List<int>();
        private readonly Dictionary<int, (int Length, (int Field, int Target)[] Links)> _paints = new Dictionary<int, (int, (int, int)[])>();
        private readonly Dictionary<(int First, int Count), int> _layerRanges = new Dictionary<(int, int), int>();
        private readonly List<int> _layers = new List<int>();
        // The first layer of each paint that draws a range of layers.
        private readonly Dictionary<int, int> _firstLayers = new Dictionary<int, int>();

        internal PaintSubset(OfficeOpenTypeSubsetter font, byte[] colr) {
            _font = font;
            _colr = colr;
        }

        internal void AddRoots(bool everyGlyph) {
            int list = Offset32(_colr, 14);
            if (list == 0) return;
            for (int index = 0, count = Offset32(_colr, list); index < count; index++) {
                _font.Work();
                int record = checked(list + 4 + index * 6);
                _rootPaints[UInt16(_colr, record)] = checked(list + Offset32(_colr, record + 2));
            }
            foreach (int glyph in _rootPaints.Keys.Where(glyph => everyGlyph || _font._glyphs.Contains(glyph)).ToArray()) AddRoot(glyph, 0);
        }

        private void AddRoot(int glyph, int depth) {
            if (_roots.ContainsKey(glyph) || !_rootPaints.TryGetValue(glyph, out int paint)) return;
            _roots.Add(glyph, paint);
            _font._glyphs.Add(glyph);
            Visit(paint, depth);
        }

        private void Visit(int paint, int depth) {
            if (_paints.ContainsKey(paint)) return;
            if (depth > MaximumDepth) throw new NotSupportedException("The color glyph is nested too deeply.");
            _font.Work();
            int format = _colr[paint];
            // Sizes of the paint formats of the OpenType COLR table, from 1 to 32.
            int length = format switch {
                1 or 10 or 20 or 24 => 6,
                2 => 5,
                3 => 9,
                4 or 6 or 19 or 31 => 16,
                5 or 7 => 20,
                8 or 15 or 17 or 18 or 29 or 30 => 12,
                9 => 16,
                11 => 3,
                12 or 13 => 7,
                14 or 16 or 28 or 32 => 8,
                21 or 22 or 25 or 26 => 10,
                23 or 27 => 14,
                _ => throw new NotSupportedException("The font uses an unknown color paint.")
            };
            var links = new List<(int Field, int Target)>();
            int Link(int field) {
                int target = paint + UInt24(_colr, paint + field);
                links.Add((field, target));
                return target;
            }
            switch (format) {
                case 1: {
                    int layerCount = _colr[paint + 1], first = Offset32(_colr, paint + 2), list = Offset32(_colr, 18);
                    if (_layerRanges.TryGetValue((first, layerCount), out int known)) {
                        _firstLayers[paint] = known;
                        break;
                    }
                    _font.Work(layerCount);
                    _font.Produce(layerCount * 4);
                    var targets = new int[layerCount];
                    for (int layer = 0; layer < layerCount; layer++)
                        targets[layer] = checked(list + Offset32(_colr, checked(list + 4 + (first + layer) * 4)));
                    _layerRanges.Add((first, layerCount), _layers.Count);
                    _firstLayers[paint] = _layers.Count;
                    _layers.AddRange(targets);
                    foreach (int target in targets) Visit(target, depth + 1);
                    break;
                }
                case >= 4 and <= 9: {
                    int line = Link(1);
                    // A color line: extend mode, stop count and the stops, which are longer in variable paints.
                    AddLeaf(line, 3 + UInt16(_colr, line + 1) * (format % 2 == 0 ? 6 : 10));
                    break;
                }
                case 10:
                    _font._glyphs.Add(UInt16(_colr, paint + 4));
                    Visit(Link(1), depth + 1);
                    break;
                case 11:
                    AddRoot(UInt16(_colr, paint + 1), depth + 1);
                    break;
                case 12 or 13:
                    Visit(Link(1), depth + 1);
                    AddLeaf(Link(4), format == 12 ? 24 : 28);
                    break;
                case >= 14 and <= 31:
                    Visit(Link(1), depth + 1);
                    break;
                case 32:
                    Visit(Link(1), depth + 1);
                    Visit(Link(5), depth + 1);
                    break;
            }
            if (_paints.ContainsKey(paint)) return;
            _font.Produce(length);
            _paints.Add(paint, (length, links.ToArray()));
            _order.Add(paint);
        }

        private void AddLeaf(int offset, int length) {
            if (_paints.ContainsKey(offset)) return;
            _font.Produce(length);
            _paints.Add(offset, (length, Array.Empty<(int, int)>()));
            _order.Add(offset);
        }

        internal byte[] Append(byte[] glyphLayers) {
            int rootList = glyphLayers.Length;
            int layerList = rootList + 4 + _roots.Count * 6;
            byte[] clips = BuildClips();
            int clipList = layerList + 4 + _layers.Count * 4;
            int cursor = clipList + clips.Length;
            // A paint is left after everything below it, so the reverse order puts parents first.
            _order.Reverse();
            var positions = new Dictionary<int, int>(_order.Count);
            foreach (int paint in _order) {
                positions.Add(paint, cursor);
                cursor = checked(cursor + _paints[paint].Length);
            }
            var result = new byte[cursor];
            Buffer.BlockCopy(glyphLayers, 0, result, 0, glyphLayers.Length);
            WriteUInt32(result, 14, rootList);
            WriteUInt32(result, 18, _layers.Count == 0 ? 0 : layerList);
            WriteUInt32(result, 22, clips.Length == 0 ? 0 : clipList);
            WriteUInt32(result, rootList, _roots.Count);
            int record = rootList + 4;
            foreach (KeyValuePair<int, int> root in _roots) {
                WriteUInt16(result, record, root.Key);
                WriteUInt32(result, record + 2, positions[root.Value] - rootList);
                record += 6;
            }
            WriteUInt32(result, layerList, _layers.Count);
            for (int layer = 0; layer < _layers.Count; layer++) WriteUInt32(result, layerList + 4 + layer * 4, positions[_layers[layer]] - layerList);
            Buffer.BlockCopy(clips, 0, result, clipList, clips.Length);
            foreach (int paint in _order) {
                int position = positions[paint];
                (int length, (int Field, int Target)[] links) = _paints[paint];
                Buffer.BlockCopy(_colr, paint, result, position, length);
                foreach ((int field, int target) in links) WriteOffset24(result, position + field, positions[target] - position);
                if (_firstLayers.TryGetValue(paint, out int first)) WriteUInt32(result, position + 2, first);
            }
            return result;
        }

        private byte[] BuildClips() {
            int list = Offset32(_colr, 22);
            if (list == 0) return Array.Empty<byte>();
            var kept = new SortedDictionary<int, int>();
            for (int index = 0, count = Offset32(_colr, list + 1); index < count; index++) {
                _font.Work(1 + _roots.Count);
                int record = checked(list + 5 + index * 7);
                int start = UInt16(_colr, record), end = UInt16(_colr, record + 2);
                foreach (int glyph in _roots.Keys) {
                    if (glyph >= start && glyph <= end) kept[glyph] = list + UInt24(_colr, record + 4);
                }
            }
            using var output = new MemoryStream();
            output.SetLength(5 + kept.Count * 7);
            output.Position = output.Length;
            var boxes = new List<(int Glyph, int Offset)>();
            foreach (KeyValuePair<int, int> clip in kept) {
                boxes.Add((clip.Key, (int)output.Length));
                output.Write(_colr, clip.Value, _colr[clip.Value] == 2 ? 13 : 9);
            }
            byte[] result = output.ToArray();
            result[0] = 1;
            WriteUInt32(result, 1, boxes.Count);
            for (int index = 0; index < boxes.Count; index++) {
                WriteUInt16(result, 5 + index * 7, boxes[index].Glyph);
                WriteUInt16(result, 5 + index * 7 + 2, boxes[index].Glyph);
                WriteOffset24(result, 5 + index * 7 + 4, boxes[index].Offset);
            }
            return result;
        }

        private static void WriteOffset24(byte[] data, int position, int value) {
            if (value is < 0 or > 0xFFFFFF) throw new NotSupportedException("The color glyphs do not fit their offsets.");
            data[position] = (byte)(value >> 16);
            WriteUInt16(data, position + 1, value);
        }
    }

    private byte[] SubsetAppleBitmaps(byte[] sbix) {
        int strikes = Offset32(sbix, 4), glyphCount = _reader.GlyphCount;
        if (strikes > (sbix.Length - 8) / 4) throw new InvalidDataException("The font has a truncated sbix table.");
        // A record can name another glyph whose picture it shares.
        for (int strike = 0; strike < strikes; strike++) {
            int origin = Offset32(sbix, 8 + strike * 4);
            var pending = new Queue<int>(_glyphs);
            while (pending.Count > 0) {
                int glyph = pending.Dequeue();
                Work();
                int start = Offset32(sbix, origin + 4 + glyph * 4), end = Offset32(sbix, origin + 8 + glyph * 4);
                if (end - start < 10 || System.Text.Encoding.ASCII.GetString(sbix, origin + start + 4, 4) != "dupe") continue;
                int target = UInt16(sbix, origin + start + 8);
                if (target < glyphCount && _glyphs.Add(target)) pending.Enqueue(target);
            }
        }
        using var output = new MemoryStream();
        output.Write(sbix, 0, 8);
        output.Write(new byte[strikes * 4], 0, strikes * 4);
        var positions = new int[strikes];
        for (int strike = 0; strike < strikes; strike++) {
            int origin = Offset32(sbix, 8 + strike * 4);
            positions[strike] = (int)output.Length;
            Work(glyphCount);
            byte[] header = new byte[4 + (glyphCount + 1) * 4];
            Buffer.BlockCopy(sbix, origin, header, 0, 4);
            using var records = new MemoryStream();
            for (int glyph = 0; glyph < glyphCount; glyph++) {
                WriteUInt32(header, 4 + glyph * 4, header.Length + (int)records.Length);
                if (!_glyphs.Contains(glyph)) continue;
                int start = Offset32(sbix, origin + 4 + glyph * 4), end = Offset32(sbix, origin + 8 + glyph * 4);
                records.Write(sbix, origin + start, end - start);
                EnsureNotLarger(output.Length + records.Length, sbix);
            }
            WriteUInt32(header, 4 + glyphCount * 4, header.Length + (int)records.Length);
            output.Write(header, 0, header.Length);
            records.WriteTo(output);
            while (output.Length % 4 != 0) output.WriteByte(0);
        }
        byte[] result = output.ToArray();
        for (int strike = 0; strike < strikes; strike++) WriteUInt32(result, 8 + strike * 4, positions[strike]);
        return result;
    }

    private byte[] SubsetBitmaps(byte[] cblc, byte[] cbdt, out byte[] bitmaps) {
        int sizes = Offset32(cblc, 4);
        using var images = new MemoryStream();
        images.Write(cbdt, 0, 4);
        var strikes = new List<(byte[] Record, List<BitmapRun> Runs)>();
        for (int size = 0; size < sizes; size++) {
            int record = checked(8 + size * 48);
            int array = Offset32(cblc, record);
            var runs = new List<BitmapRun>();
            for (int index = 0, count = Offset32(cblc, record + 8); index < count; index++) {
                Work();
                int entry = checked(array + index * 8);
                AddBitmapRuns(cblc, checked(array + Offset32(cblc, entry + 4)), UInt16(cblc, entry), UInt16(cblc, entry + 2), cbdt, images, runs);
            }
            if (runs.Count == 0) continue;
            byte[] header = Slice(cblc, record, 48);
            WriteUInt16(header, 40, runs[0].First);
            WriteUInt16(header, 42, runs[runs.Count - 1].Last);
            strikes.Add((header, runs));
        }
        using var tail = new MemoryStream();
        int tailStart = 8 + strikes.Count * 48;
        foreach ((byte[] header, List<BitmapRun> runs) in strikes) {
            int start = (int)tail.Length;
            var entries = new byte[runs.Count * 8];
            using var subtables = new MemoryStream();
            for (int index = 0; index < runs.Count; index++) {
                WriteUInt16(entries, index * 8, runs[index].First);
                WriteUInt16(entries, index * 8 + 2, runs[index].Last);
                WriteUInt32(entries, index * 8 + 4, entries.Length + (int)subtables.Length);
                byte[] subtable = runs[index].ToSubtable();
                subtables.Write(subtable, 0, subtable.Length);
            }
            tail.Write(entries, 0, entries.Length);
            subtables.WriteTo(tail);
            WriteUInt32(header, 0, tailStart + start);
            WriteUInt32(header, 4, (int)tail.Length - start);
            WriteUInt32(header, 8, runs.Count);
        }
        using var output = new MemoryStream();
        output.Write(cblc, 0, 4);
        var strikeCount = new byte[4];
        WriteUInt32(strikeCount, 0, strikes.Count);
        output.Write(strikeCount, 0, 4);
        foreach ((byte[] header, _) in strikes) output.Write(header, 0, header.Length);
        tail.WriteTo(output);
        bitmaps = images.ToArray();
        return output.ToArray();
    }

    // Consecutive glyphs with the same image format, written as index format 1, or format 2 when they share their metrics.
    private sealed class BitmapRun {
        internal BitmapRun(int glyph, int imageFormat, byte[]? sharedMetrics, int start) {
            First = Last = glyph;
            ImageFormat = imageFormat;
            SharedMetrics = sharedMetrics;
            Offsets.Add(start);
        }

        internal int First { get; }
        internal int Last { get; set; }
        internal int ImageFormat { get; }
        internal byte[]? SharedMetrics { get; }
        internal List<int> Offsets { get; } = new List<int>();

        internal byte[] ToSubtable() {
            var result = new byte[8 + (SharedMetrics?.Length ?? Offsets.Count * 4)];
            WriteUInt16(result, 0, SharedMetrics == null ? 1 : 2);
            WriteUInt16(result, 2, ImageFormat);
            WriteUInt32(result, 4, Offsets[0]);
            if (SharedMetrics != null) Buffer.BlockCopy(SharedMetrics, 0, result, 8, SharedMetrics.Length);
            else for (int index = 0; index < Offsets.Count; index++) WriteUInt32(result, 8 + index * 4, Offsets[index] - Offsets[0]);
            return result;
        }
    }

    private void AddBitmapRuns(byte[] cblc, int subtable, int first, int last, byte[] cbdt, MemoryStream images, List<BitmapRun> runs) {
        int indexFormat = UInt16(cblc, subtable), imageFormat = UInt16(cblc, subtable + 2), data = Offset32(cblc, subtable + 4);
        // Formats 2 and 5 give one image size and one set of metrics for all their glyphs.
        byte[]? shared = indexFormat is 2 or 5 ? Slice(cblc, subtable + 8, 12) : null;
        BitmapRun? run = null;
        void Add(int glyph, int start, int end) {
            if (end <= start) return;
            // These formats are drawn from the bitmaps of other glyphs.
            if (imageFormat is 8 or 9) throw new NotSupportedException("The font has composite bitmaps.");
            int position = (int)images.Length;
            images.Write(cbdt, checked(data + start), end - start);
            EnsureNotLarger(images.Length, cbdt);
            if (run == null || run.Last + 1 != glyph) {
                // The index entry and subtable of a run.
                Produce(24);
                runs.Add(run = new BitmapRun(glyph, imageFormat, shared, position));
            }
            run.Last = glyph;
            run.Offsets.Add((int)images.Length);
        }
        if (indexFormat is 1 or 2 or 3) {
            int size = indexFormat == 2 ? Offset32(cblc, subtable + 8) : 0;
            Work(Math.Max(0, last - first));
            for (int glyph = first; glyph <= last; glyph++) {
                if (!_glyphs.Contains(glyph)) continue;
                int index = glyph - first;
                if (indexFormat == 1) Add(glyph, Offset32(cblc, subtable + 8 + index * 4), Offset32(cblc, subtable + 12 + index * 4));
                else if (indexFormat == 2) Add(glyph, checked(index * size), checked((index + 1) * size));
                else Add(glyph, UInt16(cblc, subtable + 8 + index * 2), UInt16(cblc, subtable + 10 + index * 2));
            }
        } else if (indexFormat == 4) {
            for (int index = 0, count = Offset32(cblc, subtable + 8); index < count; index++) {
                Work();
                int pair = checked(subtable + 12 + index * 4);
                if (_glyphs.Contains(UInt16(cblc, pair))) Add(UInt16(cblc, pair), UInt16(cblc, pair + 2), UInt16(cblc, pair + 6));
            }
        } else if (indexFormat == 5) {
            int size = Offset32(cblc, subtable + 8);
            for (int index = 0, count = Offset32(cblc, subtable + 20); index < count; index++) {
                Work();
                int glyph = UInt16(cblc, checked(subtable + 24 + index * 2));
                if (_glyphs.Contains(glyph)) Add(glyph, checked(index * size), checked((index + 1) * size));
            }
        } else {
            throw new NotSupportedException("The font uses an unknown bitmap index.");
        }
    }

    // Returns null when no kept glyph has a document.
    private byte[]? SubsetSvgDocuments(byte[] svg) {
        int list = Offset32(svg, 2);
        var records = new List<int>();
        for (int index = 0, count = UInt16(svg, list); index < count; index++) {
            int record = list + 2 + index * 12;
            int start = UInt16(svg, record), end = UInt16(svg, record + 2);
            Work(_glyphs.Count);
            if (_glyphs.Any(glyph => glyph >= start && glyph <= end)) records.Add(record);
        }
        if (records.Count == 0) return null;
        var entries = new byte[2 + records.Count * 12];
        WriteUInt16(entries, 0, records.Count);
        using var documents = new MemoryStream();
        var positions = new Dictionary<int, int>();
        for (int index = 0; index < records.Count; index++) {
            int offset = Offset32(svg, records[index] + 4), length = Offset32(svg, records[index] + 8);
            if (!positions.TryGetValue(offset, out int position)) {
                position = entries.Length + (int)documents.Length;
                positions.Add(offset, position);
                documents.Write(svg, checked(list + offset), length);
                EnsureNotLarger(documents.Length, svg);
            }
            Buffer.BlockCopy(svg, records[index], entries, 2 + index * 12, 12);
            WriteUInt32(entries, 2 + index * 12 + 4, position);
        }
        using var output = new MemoryStream();
        var header = new byte[10];
        WriteUInt32(header, 2, 10);
        output.Write(header, 0, header.Length);
        output.Write(entries, 0, entries.Length);
        documents.WriteTo(output);
        return output.ToArray();
    }
}
