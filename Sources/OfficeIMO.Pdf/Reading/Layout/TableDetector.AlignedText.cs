namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    // Text parted by less than this stays one phrase, however the producer cut it into runs.
    private const double PhraseGapInFontSizes = 0.6D;

    /// <summary>One line of a table region: its words, and the phrases they make at ordinary word spacing.</summary>
    internal sealed class RegionLine {
        /// <param name="y">The baseline.</param>
        /// <param name="fontSize">The size of the largest letters.</param>
        /// <param name="words">The words from left to right.</param>
        /// <param name="limits">Where columns are known to part words, however close they stand.</param>
        internal RegionLine(double y, double fontSize, List<NumberPiece> words, double[]? limits = null) {
            Y = y;
            FontSize = fontSize;
            Words = words;
            var phrases = new List<NumberPiece>();
            for (int index = 0; index < words.Count;) {
                int end = index + 1;
                double reach = words[index].To;
                if (end < words.Count && IsBullet(words[index].Text) && words[end].From - reach < fontSize * 4D) reach = Math.Max(reach, words[end++].To);
                while (end < words.Count && words[end].From - reach < fontSize * PhraseGapInFontSizes && !IsParted(words[end - 1], words[end])) reach = Math.Max(reach, words[end++].To);
                phrases.Add(new NumberPiece(end == index + 1 ? words[index].Text :
                    string.Join(" ", words.GetRange(index, end - index).Select(static word => word.Text)), words[index].From, reach));
                index = end;
            }
            Phrases = phrases;

            bool IsParted(NumberPiece before, NumberPiece after) => limits is not null && Array.Exists(limits, limit => before.To <= limit && after.From >= limit);
        }

        internal double Y { get; }
        /// <summary>The middle of the letters, by which text is placed between rules.</summary>
        internal double Middle => Y + FontSize * 0.3D;
        internal double FontSize { get; }
        internal List<NumberPiece> Words { get; }
        internal List<NumberPiece> Phrases { get; }
        /// <summary>Where the text starts that was left out because it stands beside the region.</summary>
        internal double BesideFrom { get; init; } = double.PositiveInfinity;

        internal bool Crosses(double x) => Phrases.Exists(phrase => phrase.From < x - LatticeAxisTolerance && phrase.To > x + LatticeAxisTolerance);

        internal bool CrossesAny(double[] columns) {
            for (int boundary = 1; boundary < columns.Length - 1; boundary++) if (Crosses(columns[boundary])) return true;
            return false;
        }

        /// <summary>The words in each column, joined, or null where the line leaves the column empty.</summary>
        internal NumberPiece?[] GetCells(double[] columns) {
            var cells = new NumberPiece?[columns.Length - 1];
            foreach (NumberPiece word in Words) {
                int column = FirstCell(columns, word.From + 0.5D, ascending: true);
                cells[column] = cells[column] is { } cell ? new NumberPiece(cell.Text + " " + word.Text, cell.From, Math.Max(cell.To, word.To)) : word;
            }
            return cells;
        }
    }

    // Both lists go from left to right, so a word can only meet what reaches furthest of the other line so far.
    private static bool Overlap(List<NumberPiece> first, List<NumberPiece> second, PdfUnderstandingPageContext context) {
        context.ConsumeWork(first.Count + second.Count);
        double firstReach = double.MinValue, secondReach = double.MinValue;
        for (int one = 0, other = 0; one < first.Count || other < second.Count;) {
            bool takesFirst = other == second.Count || one < first.Count && first[one].From <= second[other].From;
            NumberPiece word = takesFirst ? first[one++] : second[other++];
            if (word.From < (takesFirst ? secondReach : firstReach) - 0.5D && word.To - word.From > 0.5D) return true;
            if (takesFirst) firstReach = Math.Max(firstReach, word.To);
            else secondReach = Math.Max(secondReach, word.To);
        }
        return false;
    }

    /// <summary>Cuts the lines of a page into words once; every region of the page takes its part of them.</summary>
    internal static List<RegionLine> ReadRegionLines(List<TextLayoutEngine.TextLine> lines, PdfUnderstandingPageContext context) {
        var ordered = new List<TextLayoutEngine.TextLine>(lines.Count);
        foreach (TextLayoutEngine.TextLine line in lines) {
            context.ConsumeWork(line.Spans.Count + 1L);
            if (line.VisibleSpansByX.Length > 0 && !IsQuarterTurned(line.VisibleSpansByX[0])) ordered.Add(line);
        }
        if (ordered.Count > MaximumPositionedRecoveryLines) return new List<RegionLine>();
        PdfStableSort.Sort(ordered, static (first, second) => second.Y.CompareTo(first.Y));
        var result = new List<RegionLine>(ordered.Count);
        foreach (TextLayoutEngine.TextLine line in JoinRowParts(ordered)) {
            PdfTextSpan[] spans = line.VisibleSpansByX;
            if (spans.Length == 0) continue;
            double fontSize = spans.Max(static span => span.FontSize);
            List<NumberPiece> words = NumberLine.CutWords(spans, fontSize);
            words.RemoveAll(static word => word.Text.Length == 0);
            words.Sort(static (first, second) => first.From.CompareTo(second.From));
            context.ConsumeWork(words.Count);
            if (words.Count == 0) continue;
            // Raised and lowered marks stand on baselines of their own, next to the text they belong to.
            RegionLine? above = result.Count > 0 ? result[result.Count - 1] : null;
            if (above is not null && above.Y - line.Y < Math.Max(above.FontSize, fontSize) * 0.5D && !IsLineBeside(above, words, fontSize) &&
                !Overlap(above.Words, words, context)) {
                bool keepsAbove = above.FontSize >= fontSize;
                words.AddRange(above.Words);
                words.Sort(static (first, second) => first.From.CompareTo(second.From));
                result[result.Count - 1] = new RegionLine(keepsAbove ? above.Y : line.Y, Math.Max(above.FontSize, fontSize), words);
                continue;
            }
            result.Add(new RegionLine(line.Y, fontSize, words));
        }
        return result;
    }

    // Small and large text on different baselines, far from each other, are lines of two texts side by side.
    private static bool IsLineBeside(RegionLine line, List<NumberPiece> words, double fontSize) {
        double larger = Math.Max(line.FontSize, fontSize);
        if (Math.Min(line.FontSize, fontSize) > larger * 0.85D || words.Count == 0) return false;
        return words[0].From > line.Words.Max(static word => word.To) + larger || line.Words[0].From > words.Max(static word => word.To) + larger;
    }

    /// <summary>The part of the lines between two heights and two sides.</summary>
    private static List<RegionLine> TakeRegion(List<RegionLine> lines, double left, double right, double bottom, double top, PdfUnderstandingPageContext context) {
        var region = new List<RegionLine>();
        foreach (RegionLine line in lines) {
            context.ConsumeWork();
            if (line.Middle >= top || line.Middle <= bottom) continue;
            if (line.Words[0].From >= left && line.Words[line.Words.Count - 1].From <= right) {
                region.Add(line);
                continue;
            }
            context.ConsumeWork(line.Words.Count);
            List<NumberPiece> words = line.Words.Where(word => word.From >= left && word.From <= right).ToList();
            if (words.Count > 0) region.Add(new RegionLine(line.Y, line.FontSize, words));
        }
        return region;
    }

    /// <summary>
    /// The boundaries of the columns, inside the strips that no line with several phrases has text in. A line that is one
    /// phrase, such as a heading between rows, may run across them.
    /// </summary>
    private static double[]? FindTextColumns(List<RegionLine> body, List<RegionLine> header, double left, double right, PdfUnderstandingPageContext context,
        bool joinMarks = true, RegionLine? above = null) {
        List<RegionLine> parted = body.Where(static line => line.Phrases.Count > 1).ToList();
        if (parted.Count == 0) parted = header.Where(static line => line.Phrases.Count > 1).ToList();
        if (parted.Count == 0) return null;
        double fontSize = Median(parted.Select(static line => line.FontSize).ToList());
        var extents = new List<NumberPiece>();
        foreach (RegionLine line in parted) {
            context.ConsumeWork(line.Words.Count);
            AddExtents(line);
        }
        List<(double From, double To)> strips = FindStrips(extents, parted.Count, fontSize);
        // A label that has its line for itself can be all a column holds there.
        int shared = extents.Count;
        foreach (RegionLine line in body) {
            context.ConsumeWork(strips.Count + 1L);
            if (line.Phrases.Count == 1 && !strips.Exists(strip => line.Crosses((strip.From + strip.To) / 2D))) AddExtents(line);
        }
        if (extents.Count > shared) strips = FindStrips(extents, body.Count, fontSize);
        RegionLine? names = header.Count > 0 && header[header.Count - 1].Phrases.Count > 1 ? header[header.Count - 1] : null;
        // The names of the columns stand right above them. One running over a narrow strip names a single column, unless the
        // line names whole groups of columns.
        if (names is not null && names.Phrases.Count * 3 > strips.Count) strips.RemoveAll(strip => strip.To - strip.From < fontSize * 1.5D && names.Crosses((strip.From + strip.To) / 2D));
        // A last column can be empty but for its name.
        double end = extents.Max(static word => word.To);
        if (names is not null && names.Phrases.Find(phrase => phrase.From > end + fontSize) is { Text.Length: > 0 } last) strips.Add((end, last.From));
        if (strips.Count == 0 || strips.Count >= MaximumPositionedRecoveryColumns) return null;
        // Names above the first rule stand over their columns as those below it do.
        List<RegionLine> named = above is null || strips.Count < 2 || !NamesEveryColumn(above) ? header : new List<RegionLine>(header) { above };
        var columns = new List<double> { left };
        foreach ((double from, double to) in strips) columns.Add(PlaceBoundary(from, to, named));
        columns.Add(right);
        MergeWeakColumns(columns, body, header, joinMarks, context);
        return columns.Count < 3 ? null : columns.ToArray();

        // A caption with its number set apart is no such line.
        bool NamesEveryColumn(RegionLine line) {
            for (int column = 0; column <= strips.Count; column++) {
                double from = column == 0 ? left - 1D : strips[column - 1].From, to = column == strips.Count ? right + 1D : strips[column].To;
                if (!line.Phrases.Exists(phrase => phrase.From + phrase.To > from * 2D && phrase.From + phrase.To < to * 2D)) return false;
            }
            return true;
        }

        // The space after a bullet parts no columns.
        void AddExtents(RegionLine line) {
            foreach (NumberPiece word in line.Words) {
                NumberPiece? phrase = IsBullet(word.Text) ? line.Phrases.Find(candidate => candidate.From <= word.From && candidate.To >= word.To) : null;
                extents.Add(phrase is { } text ? new NumberPiece(word.Text, word.From, text.To) : word);
            }
        }
    }

    private static List<(double From, double To)> FindStrips(List<NumberPiece> words, int lineCount, double fontSize) {
        // The fewer lines agree, the easier spaces between their words line up by accident.
        double minimum = fontSize * (lineCount >= 6 ? 0.7D : lineCount >= 3 ? 0.9D : 1.2D);
        words.Sort(static (first, second) => first.From.CompareTo(second.From));
        var strips = new List<(double From, double To)>();
        double reach = words[0].To;
        // The ends of the words that reach about as far as any before them.
        var ends = new List<double> { reach };
        for (int index = 1; index < words.Count; index++) {
            double from = words[index].From;
            if (from - reach >= minimum || lineCount >= 5 && from - reach >= fontSize * 0.3D && StartsColumn(index)) strips.Add((reach, from));
            reach = Math.Max(reach, words[index].To);
            ends.Add(words[index].To);
        }
        return strips;

        // Text that fills its column ends close to the next one, whose lines all start at one place.
        bool StartsColumn(int index) {
            int starting = 0;
            for (int next = index; next < words.Count && words[next].From - words[index].From <= fontSize * 0.2D; next++) starting++;
            if (starting * 2 < lineCount || starting < 4) return false;
            // The reach only grows, so what falls short of it once does so for good.
            ends.RemoveAll(end => reach - end > fontSize * 0.5D);
            return ends.Count * 2 <= starting;
        }
    }

    // The middle of the strip, or the middle of the widest part of it that the names above leave free.
    private static double PlaceBoundary(double from, double to, List<RegionLine> header) {
        double middle = (from + to) / 2D;
        List<NumberPiece> names = header.SelectMany(static line => line.Phrases).Where(phrase => phrase.From < to && phrase.To > from).ToList();
        if (!names.Exists(name => name.From < middle && name.To > middle)) return middle;
        // The line right above the rows names single columns where it leaves the strip free; names over it stand for groups.
        bool isGroup = header.Count > 1 && !header[header.Count - 1].Crosses(middle) && header[header.Count - 1].Words.Exists(name => name.From >= middle) &&
            header[header.Count - 1].Words.Exists(name => name.To <= middle);
        // A name wider than its column can just reach the longest text of the column before.
        double size = header.Count == 0 ? 0D : header[0].FontSize;
        if (!isGroup && names.TrueForAll(name => name.From > from - size * 0.5D && name.From < from + size * 0.5D) &&
            names.Min(static name => name.From) - LatticeAxisTolerance is var before && before >= from) return before;
        // A name over several columns runs across the whole strip.
        names.RemoveAll(name => name.From <= from && name.To >= to);
        names.Sort(static (first, second) => first.From.CompareTo(second.From));
        double best = 0D, reach = from;
        double? place = null;
        names.Add(new NumberPiece(string.Empty, to, to));
        foreach (NumberPiece name in names) {
            if (name.From - reach > best) { best = name.From - reach; place = (reach + name.From) / 2D; }
            reach = Math.Max(reach, name.To);
        }
        return place ?? middle;
    }

    // Bullets and the numbers of a list belong to the text after them, and one word set apart makes no column.
    private static void MergeWeakColumns(List<double> columns, List<RegionLine> body, List<RegionLine> header, bool joinMarks, PdfUnderstandingPageContext context) {
        for (int column = columns.Count - 2; column >= 0 && columns.Count > 2; column--) {
            double from = columns[column], to = columns[column + 1];
            int filled = 0, marks = 0;
            bool named = false;
            foreach (RegionLine line in header) named |= line.Phrases.Exists(phrase => phrase.From >= from && phrase.To <= to && !IsListMark(phrase.Text));
            foreach (RegionLine line in body) {
                context.ConsumeWork(line.Phrases.Count);
                List<NumberPiece> words = line.Phrases.FindAll(phrase => phrase.From + 0.5D >= from && phrase.From + 0.5D < to);
                if (words.Count == 0) continue;
                filled++;
                if (words.Count == 1 && IsListMark(words[0].Text)) marks++;
            }
            if (joinMarks && marks > 0 && marks * 2 >= filled && !named && column + 2 < columns.Count) columns.RemoveAt(column + 1);
            else if (filled < 2 && !named && body.Count > 3) columns.RemoveAt(column == 0 ? 1 : column);
        }
    }

    // Dashes, plus signs and stars alone are values as often as they are bullets.
    private static bool IsBullet(string text) => text.Length == 1 && !char.IsLetterOrDigit(text[0]) && !char.IsPunctuation(text[0]) && text[0] is not ('+' or '\u2212') ||
        text is "\u2022" or "\u2023" or "\u00B7" or "\u2043";

    private static bool IsListMark(string text) {
        text = text.Trim();
        if (text.Length == 0 || text.Length > 4) return false;
        if (text.Length == 1) return IsBullet(text);
        return text[text.Length - 1] is '.' or ')' && text.Take(text.Length - 1).All(static character => char.IsLetterOrDigit(character) || character == '(');
    }

    /// <summary>
    /// Tells which lines begin a row. A line goes on with the row above when the words above it would not have left room
    /// for its first one, or when it is as close as such lines are and the rows stand further apart. Figures one below
    /// another are always rows of their own.
    /// </summary>
    private static bool[] FindRowStarts(List<RegionLine> lines, double[] columns, Func<int, bool> startsPart, PdfUnderstandingPageContext context) {
        int columnCount = columns.Length - 1;
        var lefts = new double[columnCount];
        for (int column = 0; column < columnCount; column++) lefts[column] = double.MaxValue;
        // Cells centred beside others have baselines between theirs. Such lines are read as one.
        var starts = new bool[lines.Count];
        var groups = new List<LineGroup>();
        for (int index = 0; index < lines.Count; index++) {
            context.ConsumeWork(lines[index].Words.Count + columnCount);
            RegionLine line = lines[index];
            NumberPiece?[] cells = line.GetCells(columns);
            bool crosses = line.CrossesAny(columns);
            for (int column = 0; column < columnCount && !crosses; column++) if (cells[column] is { } cell) lefts[column] = Math.Min(lefts[column], cell.From);
            starts[index] = true;
            if (index > 0 && lines[index - 1].Y - line.Y < line.FontSize * 0.9D && !startsPart(index) && !StacksFigures(groups[groups.Count - 1].Figures, cells)) {
                LineGroup group = groups[groups.Count - 1];
                for (int column = 0; column < columnCount; column++) {
                    group.First[column] ??= cells[column];
                    if (cells[column] is not { } cell) continue;
                    group.Last[column] = cell;
                    if (IsFigure(cell.Text)) group.Figures[column] = cell;
                }
                group.Bottom = line.Y;
                group.Crosses |= crosses;
                starts[index] = false;
                continue;
            }
            groups.Add(new LineGroup(index, line.Y, crosses, cells));
        }
        for (int column = 0; column < columnCount; column++) if (lefts[column] == double.MaxValue) lefts[column] = columns[column];

        // First what the words tell, then what the distances of those lines tell about the others.
        var wraps = new bool?[groups.Count];
        var pitches = new double[groups.Count];
        var close = new List<double>();
        double widest = 0D, farthestUnnamed = 0D, nearestNamed = double.MaxValue;
        for (int index = 1; index < groups.Count; index++) {
            pitches[index] = (groups[index - 1].Bottom - groups[index].Top) / lines[groups[index].Index].FontSize;
            if (startsPart(groups[index].Index)) continue;
            wraps[index] = Wraps(index);
            if (wraps[index] == true) close.Add(pitches[index]);
            widest = Math.Max(widest, pitches[index]);
            if (groups[index].First[0] is null) farthestUnnamed = Math.Max(farthestUnnamed, pitches[index]);
            else nearestNamed = Math.Min(nearestNamed, pitches[index]);
        }
        double leading = close.Count == 0 ? 0D : Median(close);
        bool spaced = leading > 0D && widest > leading * 1.15D;
        // Every row starts with a name, and further from the one before than its own lines are from each other.
        bool named = farthestUnnamed > 0D && nearestNamed < double.MaxValue && nearestNamed >= farthestUnnamed * 1.12D;
        for (int index = 1; index < groups.Count; index++) {
            LineGroup above = groups[index - 1], below = groups[index];
            if (startsPart(below.Index) || StacksFigures(above.Last, below.First) || below.Crosses || above.Crosses) continue;
            bool unnamed = below.First[0] is null;
            if (named && unnamed) starts[below.Index] = false;
            else if (!spaced && Array.TrueForAll(below.First, static cell => cell is not null)) continue;
            else if (leading > 0D && pitches[index] > leading * 1.08D + 0.02D) continue;
            else if (wraps[index] == true || spaced && unnamed) starts[below.Index] = false;
        }
        return starts;

        // True when every cell of the line goes on with the one above, false when one of them starts anew.
        bool? Wraps(int index) {
            NumberPiece?[] above = groups[index - 1].Last, below = groups[index].First;
            double fontSize = lines[groups[index].Index].FontSize;
            if (pitches[index] > 2D) return false;
            bool? result = null;
            for (int column = 0; column < columnCount; column++) {
                if (below[column] is not { } next) continue;
                if (above[column] is not { } previous) {
                    // Text beside a taller cell can start on a later line of it, but the first column names the row.
                    if (column == 0) return false;
                    continue;
                }
                double limit = column + 1 < columnCount ? lefts[column + 1] : columns[columnCount];
                double room = limit - lefts[column] - fontSize * 0.8D;
                // A name set in below another one, with values of its own, is a row of its group.
                if (column == 0 && next.From > previous.From + fontSize * 0.7D && char.IsUpper(next.Text[0]) &&
                    above.Skip(1).All(static cell => cell is null) && below.Skip(1).Any(static cell => cell is not null)) return false;
                // Part of the width is the first word of the next line, whose letters are about as wide as the others.
                int space = next.Text.IndexOf(' ');
                string word = space < 0 ? next.Text : next.Text.Substring(0, space);
                double width = (next.To - next.From) * word.Length / next.Text.Length;
                if (IsListMark(word) || previous.To - previous.From + width + fontSize * 0.25D <= room) return false;
                result = true;
            }
            return result;
        }

        static bool StacksFigures(NumberPiece?[] above, NumberPiece?[] below) {
            for (int column = 0; column < above.Length; column++) {
                if (above[column] is { } first && below[column] is { } second && IsFigure(first.Text) && IsFigure(second.Text)) return true;
            }
            return false;
        }
    }

    /// <summary>Lines closer together than two lines of text can be: cells of one row whose texts are centred beside each other.</summary>
    private sealed class LineGroup {
        internal LineGroup(int index, double y, bool crosses, NumberPiece?[] cells) {
            Index = index;
            Top = Bottom = y;
            Crosses = crosses;
            First = cells;
            Last = (NumberPiece?[])cells.Clone();
            Figures = Array.ConvertAll(cells, static cell => cell is { } text && IsFigure(text.Text) ? cell : null);
        }

        /// <summary>The first line of the group.</summary>
        internal int Index { get; }
        internal double Top { get; }
        internal double Bottom { get; set; }
        internal bool Crosses { get; set; }
        internal NumberPiece?[] First { get; }
        internal NumberPiece?[] Last { get; }
        /// <summary>The last figure in each column, which text below it does not hide.</summary>
        internal NumberPiece?[] Figures { get; }
    }

    // Digits with at most a unit, sign or mark beside them.
    internal static bool IsFigure(string text) {
        PdfUnicodeScalarAnalysis.CountCharacters(text, out int letters, out int digits, out _);
        return digits > 0 && letters <= digits;
    }
}
