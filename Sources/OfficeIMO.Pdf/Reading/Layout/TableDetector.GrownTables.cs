namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    // How far apart the lines of one table can be, in font sizes, whatever the distance of the rows it is known by.
    private const double LargestRowPitch = 2.6D;
    // How far above the first row the names of all columns can stand.
    private const double LargestHeaderGap = 4.5D;
    private const int MaximumOpenLines = 4;
    // How much further a part of the same table can reach to a side.
    private const double LargestSideStep = 36D;

    /// <summary>
    /// Reads tables laid out by white space to their ends. A part found by its text, or by a few short rules, shows the columns;
    /// the lines above and below that keep to them belong to the same table, also past headings of groups and empty lines.
    /// Lists of names with an amount at the right edge are found by their amounts.
    /// </summary>
    internal static void GrowPlainTables(List<PdfStructuredTable> tables, PdfPageTableCandidates candidates) {
        PdfUnderstandingPageContext context = candidates.Context;
        List<RegionLine>? lines = null;
        foreach (PdfStructuredTable table in tables.Where(static table => CanGrow(table)).OrderByDescending(static table => table.Rows.Count).ToArray()) {
            context.ConsumeWork(tables.Count + 1L);
            if (!tables.Contains(table)) continue;
            lines ??= candidates.GetRegionLines();
            if (lines.Count == 0) return;
            (double left, double right, double bottom, double top) = GetExtent(table, context);
            bool ruled = table.Kind == "ruling-lattice";
            if (ruled) ExtendSides(lines, table, ref left, ref right, bottom, top, context);
            if (ruled && table.HasClosedCells && left >= table.Columns[0].From - 1D && right <= table.Columns[table.Columns.Count - 1].To + 1D) continue;
            // Parts of one table can each be read with rows of the other. The rows of both show the whole.
            for (int attempt = 0; attempt < 3; attempt++) {
                if (Grow(lines, left, right, bottom, top, joinMarks: false, candidates) is not { } grown) break;
                grown.Kind = ruled ? "band-group" : table.Kind;
                if (grown.Columns.Count < table.Columns.Count || grown.Rows.Count <= table.Rows.Count ||
                    ReplaceParts(tables, grown, context) is not { } other || other.Columns.Count != grown.Columns.Count || !CanGrow(other)) break;
                (double otherLeft, double otherRight, double otherBottom, double otherTop) = GetExtent(other, context);
                if (otherLeft < left - LargestSideStep || otherRight > right + LargestSideStep) break;
                (left, right, bottom, top) = (Math.Min(left, otherLeft), Math.Max(right, otherRight), Math.Min(bottom, otherBottom), Math.Max(top, otherTop));
            }
        }
        if (!candidates.Lines.Exists(static line => line.Spans.Any(static span => span.Text.Any(char.IsDigit)))) return;
        lines ??= candidates.GetRegionLines();
        foreach ((double left, double right, double bottom, double top) in FindAmountLists(lines, context)) {
            if (Grow(lines, left, right, bottom, top, joinMarks: true, candidates) is not { } grown) continue;
            grown.Kind = "band-group";
            ReplaceParts(tables, grown, context);
        }
    }

    private static bool CanGrow(PdfStructuredTable table) => table.Columns.Count > 1 && table.SourceRuns.Count > 0 &&
        (table.Kind is "band-group" or "band-splits" or "positioned-cells-bounded" or "wrapped-positioned-cells-bounded" or "number-columns" ||
            table.Kind == "ruling-lattice" && (!table.HasClosedCells || !table.Rows.Any(static row => PdfUnicodeScalarAnalysis.ContainsLetter(row[0]) && row.Skip(1).Any(static cell => IsFigure(cell)))));

    /// <summary>Puts a table in the place of its parts. It stays out when it would cut another table in two, and returns that one.</summary>
    private static PdfStructuredTable? ReplaceParts(List<PdfStructuredTable> tables, PdfStructuredTable whole, PdfUnderstandingPageContext context) {
        var runs = new HashSet<PdfTextSpan>(whole.SourceRuns);
        var parts = new List<PdfStructuredTable>();
        foreach (PdfStructuredTable table in tables) {
            context.ConsumeWork(table.SourceRuns.Count + 1L);
            int shared = 0, own = 0;
            foreach (PdfTextSpan run in table.SourceRuns) {
                if (string.IsNullOrWhiteSpace(run.Text)) continue;
                if (runs.Contains(run)) shared++;
                else if (!IsBeside(run)) own++;
            }
            if (shared == 0) continue;
            // A grid around rows that go on without it is a part of the table as well.
            bool isGridOfRows = table.Kind == "ruling-lattice" && own == 0 && table.Columns.Count == whole.Columns.Count;
            if (own > 0 || StartsAgain(table) || table.Rows.Count >= whole.Rows.Count || table.Columns.Count > whole.Columns.Count ||
                table.Kind == "closed-ruling-cells" || table.Kind == "ruling-lattice" && !isGridOfRows && !CanGrow(table)) return table;
            parts.Add(table);
        }
        int place = parts.Count == 0 ? tables.Count : tables.IndexOf(parts[0]);
        tables.Insert(place, whole);
        foreach (PdfStructuredTable part in parts) tables.Remove(part);
        return null;

        // The names of the columns come again for the next table, below a heading of its own or the same one.
        bool StartsAgain(PdfStructuredTable table) {
            string[] names = table.Rows[0].ToArray();
            if (table.YTop >= whole.YTop - 1D || names.Length != whole.Columns.Count) return false;
            // One name alone can be a value that comes again, so a table of two columns starts again with both of its names.
            if (names.Length == 2) return names.All(static name => name.Length > 0 && !IsFigure(name)) && whole.Rows.Count(row => row.SequenceEqual(names, StringComparer.Ordinal)) > 1;
            if (names.Skip(1).Count(static name => name.Length > 0) < 2) return false;
            context.ConsumeWork(whole.Rows.Count + table.Rows.Count);
            bool hasFigures = table.Rows.Skip(1).Any(static row => row.Skip(1).Count(static cell => IsFigure(cell)) > 1);
            if (!hasFigures && (names[0].Length == 0 || names.Any(static name => IsFigure(name)))) return false;
            return whole.Rows.Count(row => row.Skip(hasFigures ? 1 : 0).SequenceEqual(names.Skip(hasFigures ? 1 : 0), StringComparer.Ordinal)) > 1;
        }

        // Text of the next column of the page, on baselines of its own, goes back to where it belongs.
        bool IsBeside(PdfTextSpan run) {
            if (run.X < whole.Columns[whole.Columns.Count - 1].To && run.X + Math.Max(0D, run.Advance) > whole.Columns[0].From) return false;
            context.ConsumeWork(whole.SourceRuns.Count + 1L);
            return !whole.SourceRuns.Any(other => Math.Abs(other.Y - run.Y) <= run.FontSize * 0.1D);
        }
    }

    /// <summary>Takes in the names before columns of figures, and one more column of figures behind them, that no rules surround.</summary>
    private static void ExtendSides(List<RegionLine> lines, PdfStructuredTable table, ref double left, ref double right, double bottom, double top, PdfUnderstandingPageContext context) {
        double from = left, to = right;
        List<RegionLine> rows = lines.FindAll(line => line.Middle < top && line.Middle > bottom && line.Phrases.Exists(phrase => phrase.To > from && phrase.From < to && IsFigure(phrase.Text)));
        context.ConsumeWork(lines.Count + rows.Sum(static line => (long)line.Words.Count) * 2L);
        if (rows.Count < 3) return;
        double fontSize = Median(rows.Select(static line => line.FontSize).ToList());
        if (!table.Rows.Any(static row => PdfUnicodeScalarAnalysis.ContainsLetter(row[0]) && !IsFigure(row[0]))) {
            List<NumberPiece> names = rows.Select(line => line.Phrases.FindLast(phrase => phrase.To <= from + 1D && phrase.Text.Any(char.IsLetter))).Where(static phrase => phrase.Text is not null).ToList();
            if (names.Count * 3 >= rows.Count * 2) {
                double start = names.Min(static name => name.From);
                if (names.TrueForAll(name => name.From - start <= fontSize * 6D)) left = start;
            }
        }
        List<NumberPiece> next = rows.Select(line => line.Phrases.Find(phrase => phrase.From >= to - 1D)).Where(static phrase => phrase.Text is not null).ToList();
        if (next.Count * 3 < rows.Count * 2 || !next.TrueForAll(static phrase => IsFigure(phrase.Text))) return;
        double end = Median(next.Select(static phrase => phrase.To).ToList());
        if (next.TrueForAll(phrase => Math.Abs(phrase.To - end) <= fontSize * 0.5D)) right = next.Max(static phrase => phrase.To);
    }

    /// <summary>
    /// The regions of lists with an amount at one right edge, each behind a name: two lines at least when the amounts have
    /// a currency, more when they only have decimals or stand in two columns of figures.
    /// </summary>
    private static List<(double Left, double Right, double Bottom, double Top)> FindAmountLists(List<RegionLine> lines, PdfUnderstandingPageContext context) {
        const int MinimumRows = 4;
        var regions = new List<(double Left, double Right, double Bottom, double Top)>();
        var open = new List<AmountList>();
        foreach (RegionLine line in lines) {
            context.ConsumeWork(line.Phrases.Count + open.Count);
            for (int index = 0; index < open.Count; index++) {
                if (open[index].LastY - line.Y <= line.FontSize * LargestRowPitch * 1.5D) continue;
                Close(open[index]);
                open.RemoveAt(index--);
            }
            for (int index = 1; index < line.Phrases.Count; index++) {
                NumberPiece amount = line.Phrases[index], name = line.Phrases[index - 1];
                if (!name.Text.Any(char.IsLetter) || IsFigure(name.Text) || amount.From - name.To < line.FontSize) continue;
                bool isAmount = IsAmount(amount.Text, out bool currency);
                // Two figures behind the name, when no more follow.
                double? second = IsFigure(amount.Text) && index + 1 < line.Phrases.Count && IsFigure(line.Phrases[index + 1].Text) &&
                    (index + 2 == line.Phrases.Count || !IsFigure(line.Phrases[index + 2].Text)) ? line.Phrases[index + 1].To : null;
                if (!isAmount && second is null) continue;
                AmountList? list = open.Find(list => Math.Abs(list.Right - amount.To) <= line.FontSize * 0.25D && Math.Abs(list.FontSize - line.FontSize) <= line.FontSize * 0.1D &&
                    (list.Second is null ? second is null : second is double other && Math.Abs(list.Second.Value - other) <= line.FontSize * 0.25D));
                if (list is null) open.Add(list = new AmountList(amount.To, second, line.FontSize, line.Y));
                list.Left = Math.Min(list.Left, index > 1 && IsListMark(line.Phrases[index - 2].Text) ? line.Phrases[index - 2].From : name.From);
                for (int before = 0; before < index - 1; before++) list.Before.Add(line.Phrases[before].From);
                list.LastY = line.Y;
                list.Count++;
                if (currency) list.Currencies++;
            }
        }
        foreach (AmountList list in open) Close(list);
        return regions;

        void Close(AmountList list) {
            if (!(list.Count >= 2 && list.Currencies == list.Count || list.Count >= MinimumRows)) return;
            // More columns of names stand to the left, some of them only named where a new group starts.
            context.ConsumeWork(list.Before.Count * 8L + 1L);
            list.Before.Sort();
            for (int index = 0; index + 2 < list.Before.Count; index++) {
                if (list.Before[index] >= list.Left || list.Before[index + 2] - list.Before[index] > list.FontSize * 0.5D) continue;
                list.Left = list.Before[index];
                break;
            }
            regions.Add((list.Left, list.Second ?? list.Right, list.LastY, list.FirstY + list.FontSize));
        }
    }

    private sealed class AmountList {
        internal AmountList(double right, double? second, double fontSize, double y) {
            Right = right;
            Second = second;
            FontSize = fontSize;
            FirstY = LastY = y;
        }

        internal double Right { get; }
        /// <summary>The right edge of a second column of figures.</summary>
        internal double? Second { get; }
        internal double FontSize { get; }
        internal double FirstY { get; }
        internal double LastY { get; set; }
        internal double Left { get; set; } = double.MaxValue;
        internal List<double> Before { get; } = new();
        internal int Count { get; set; }
        internal int Currencies { get; set; }
    }

    // "1.590,00 €", "12.50" or "83,208,100": a figure with a currency sign beside it, two decimals or parted thousands.
    private static bool IsAmount(string text, out bool currency) {
        currency = false;
        if (!IsFigure(text)) return false;
        int digits = 0, last = -1;
        foreach (char character in text) currency |= char.GetUnicodeCategory(character) == System.Globalization.UnicodeCategory.CurrencySymbol;
        for (int index = text.Length - 1; index >= 0; index--) {
            if (char.IsDigit(text[index])) {
                digits++;
                last = index;
            } else if (digits > 0) break;
        }
        return currency || digits is 2 or 3 && last > 1 && text[last - 1] is '.' or ',' && char.IsDigit(text[last - 2]);
    }

    private static PdfStructuredTable? Grow(List<RegionLine> lines, double left, double right, double bottom, double top, bool joinMarks, PdfPageTableCandidates candidates) {
        PdfUnderstandingPageContext context = candidates.Context;
        List<RegionLine> known = TakeRegion(lines, left - 1D, right + 1D, bottom, top, context);
        if (known.Count < 2 || FindKnownColumns(known, left, right, joinMarks, context) is not { } x) return null;
        var growth = new TableGrowth(known, x, context);
        // Texts side by side without figures in two columns can be two lists, which go on as long as the page does.
        if (growth.RowCount < 2 || x.Length < 4 && !growth.HoldsFigures) return null;
        double fontSize = growth.FontSize;

        // The words of the page between the sides of the table, and the headings that start to the left of it.
        var page = new List<RegionLine>();
        var states = new List<GrowthState>();
        int first = -1, last = -1;
        List<double>? clipped = null;
        foreach (RegionLine line in lines) {
            context.ConsumeWork(line.Phrases.Count + 1L);
            List<NumberPiece> words = line.Words.FindAll(word => word.From >= left - 1D && word.From <= right + 1D);
            bool enters = line.Phrases.Exists(phrase => phrase.From < left - 1D && phrase.To > left - fontSize);
            if (words.Count == 0 && !enters) continue;
            bool heads = enters && line.Phrases.Count == 1 && line.Phrases[0].From > left - (right - left) * 0.3D && line.Phrases[0].To - line.Phrases[0].From < (right - left) * 0.5D;
            // A text that ends just before the table stops its growth, but is no line between its rows.
            if (words.Count == 0 && !heads && line.Middle < top && line.Middle > bottom) continue;
            if (line.Middle < top && first < 0) first = page.Count;
            if (line.Middle > bottom) last = page.Count;
            states.Add(heads ? GrowthState.Heading : enters ? GrowthState.Outside : GrowthState.Inside);
            page.Add(heads || words.Count == 0 || words.Count == line.Words.Count ? line : new RegionLine(line.Y, line.FontSize, words));
        }
        if (first < 0 || last < first) return null;
        int end = Extend(last, 1), start = Extend(first, -1);
        // One more heading of a group stands above the first of its rows.
        if (start > 0 && page[start - 1].Phrases.Count == 1 && page[start - 1].Y - page[start].Y <= growth.Reach &&
            growth.HeadingLefts.Exists(from => Math.Abs(from - page[start - 1].Words[0].From) <= fontSize * 0.2D) && Math.Abs(page[start - 1].FontSize - fontSize) <= fontSize * 0.1D) start--;
        // The first line of a wrapped entry has its number, and the last one its amount.
        else if (start > 0 && growth.MarkedRows * 2 >= growth.RowCount && states[start - 1] == GrowthState.Inside && IsListMark(page[start - 1].Words[0].Text) && !IsListMark(page[start].Words[0].Text) &&
            page[start - 1].Y - page[start].Y <= fontSize * 1.5D && !page[start - 1].Words.Exists(static word => IsAmount(word.Text, out _))) start--;
        int names = FindNames(start);
        if (names == first && end == last && !joinMarks) return null;
        List<RegionLine> header = page.GetRange(names, start - names), body = page.GetRange(start, end - start + 1), all = page.GetRange(names, end - names + 1);
        left = Math.Min(left, all.Min(static line => line.Words[0].From));
        if (FindTextColumns(body, header, left, right, context, joinMarks) is not { } columns || columns.Length < x.Length) return null;
        int crossed = body.Count(line => line.CrossesAny(columns));
        if (crossed * 4 > body.Count || BelongsToDrawing(body, columns, candidates) || CutsParagraph(body, columns, lines, context)) return null;
        if (joinMarks && (NumbersHeadings(body, columns) || body.Count(line => line.GetCells(columns).Count(static cell => cell is not null) > 1) < 2)) return null;
        bool[] starts = FindRowStarts(all, columns, static _ => false, context);
        ContinueRows(all, header.Count, columns, starts, context);
        for (int index = 1; index < header.Count; index++) starts[index] = starts[index] && (header[index].CrossesAny(columns) || header[index - 1].CrossesAny(columns));
        var y = new List<double> { all[0].Y + all[0].FontSize };
        var table = new List<List<RegionLine>> { new() { all[0] } };
        for (int index = 1; index < all.Count; index++) {
            if (starts[index] || index == header.Count) {
                y.Add((all[index].Middle + all[index - 1].Middle) / 2D);
                table.Add(new List<RegionLine>());
            }
            table[table.Count - 1].Add(all[index]);
        }
        y.Add(all[all.Count - 1].Y - all[all.Count - 1].FontSize * 0.3D);
        if (table.Count < 2) return null;
        columns[0] = left - 1D;
        columns[columns.Length - 1] = Math.Max(right, all.Max(static line => line.Words.Max(static word => word.To))) + 1D;
        return BuildFromRows(table, columns, y, candidates);

        // Follows the lines in one direction and returns the last one that surely is a row.
        int Extend(int from, int direction) {
            int reached = from, waiting = 0;
            var headings = new List<double>();
            for (int index = from + direction; index >= 0 && index < page.Count && waiting < MaximumOpenLines; index += direction) {
                RegionLine line = page[index], before = page[index - direction];
                context.ConsumeWork(line.Words.Count * 2L + x.Length);
                double distance = Math.Abs(before.Y - line.Y);
                if (states[index] == GrowthState.Outside || distance > growth.Reach || line.FontSize < fontSize * 0.8D || line.FontSize > fontSize * 1.08D + 0.1D) break;
                if (states[index] == GrowthState.Heading) {
                    headings.Add(line.Words[0].From);
                    waiting++;
                    continue;
                }
                if (growth.Fit(line) is not { } fitted) {
                    // A heading between the rows runs across the columns. Full lines are a text.
                    if (line.Phrases.Count > 1 || line.Phrases[0].To - line.Phrases[0].From > (right - left) * 0.7D) break;
                    headings.Add(line.Words[0].From);
                    waiting++;
                    continue;
                }
                page[index] = fitted;
                NumberPiece?[] own = fitted.GetCells(growth.Limits);
                bool goesOn = direction > 0 && distance <= fontSize * 1.5D && growth.IsSetIn(own, before);
                if (goesOn || own.Count(static cell => cell is not null) < 2) {
                    // The end of a wrapped cell stands below the last row.
                    if (goesOn && reached == index - 1 || direction > 0 && reached == index - 1 && own[0] is null && distance <= fontSize * 1.35D) reached = index;
                    else {
                        if (own[0] is { } heading) headings.Add(heading.From);
                        waiting++;
                    }
                    continue;
                }
                // Nothing but figures above the names of the columns are no row.
                if (direction < 0 && growth.HasNames && growth.HoldsFigures && own.All(static cell => cell is { } value && IsFigure(value.Text))) break;
                if (IsClipped(line) || !growth.IsInLine(own)) break;
                if (!growth.HoldsExpectedFigure(own)) {
                    waiting++;
                    continue;
                }
                growth.AddCells(own);
                growth.HeadingLefts.AddRange(headings);
                headings.Clear();
                reached = index;
                waiting = 0;
            }
            return reached;
        }

        // The names above the first row: each over one column, or over several without the first one.
        int FindNames(int firstRow) {
            int reached = firstRow, columnCount = x.Length - 1;
            double[] limits = growth.Limits;
            var named = new bool[columnCount];
            for (int index = firstRow - 1; index >= 0 && firstRow - index <= 6; index--) {
                RegionLine line = page[index];
                context.ConsumeWork(line.Words.Count + columnCount);
                double distance = line.Y - page[index + 1].Y;
                // With a name in line with every column of figures, the names can stand further away.
                bool namesAll = index == firstRow - 1 && distance > line.FontSize * LargestRowPitch && distance <= line.FontSize * LargestHeaderGap && NamesEveryColumn(line);
                if (states[index] != GrowthState.Inside || distance > line.FontSize * (index == firstRow - 1 ? namesAll ? LargestHeaderGap : LargestRowPitch : 1.9D) ||
                    Math.Abs(line.FontSize - fontSize) > fontSize * 0.25D) break;
                // A year over several columns names none of them.
                if (columnCount > 2 && line.Phrases.Count == 1 && IsFigure(line.Phrases[0].Text) || IsClipped(line)) break;
                // One text above names for most of the columns is the title of the table.
                if (line.Phrases.Count == 1 && (named.Skip(1).Count(static value => value) * 2 >= columnCount - 1 || growth.HasNames)) break;
                NumberPiece?[] own = line.GetCells(limits);
                // The name of a group of columns runs over them. A title starts at the left edge.
                if (line.CrossesAny(limits) ? line.Phrases[0].From < limits[1] - fontSize && line.Crosses(limits[1]) :
                    reached == firstRow && own[0] is { } single && single.From < left + fontSize * 0.5D && own.Skip(1).All(static cell => cell is null)) break;
                if (own[0] is not null && own.Count(static cell => cell is { } value && IsFigure(value.Text) && !IsYear(value.Text)) * 2 > own.Count(static cell => cell is not null)) break;
                for (int column = 0; column < columnCount; column++) named[column] |= own[column] is not null;
                reached = index;
            }
            return named.Skip(1).Count(static value => value) * 2 >= columnCount - 1 ? reached : firstRow;
        }

        bool NamesEveryColumn(RegionLine line) {
            if (growth.HasNames || line.CrossesAny(growth.Limits)) return false;
            NumberPiece?[] own = line.GetCells(growth.Limits);
            return own.Length > 2 && own.Skip(1).All(static cell => cell is { } value && value.Text.Any(char.IsLetter) && !IsFigure(value.Text)) && growth.SharesEdges(own);
        }

        // Text whose end is clipped must not reach a cell in full. Above and below, clips are often as tight as the letters.
        bool IsClipped(RegionLine line) {
            if (clipped is null) {
                context.ConsumeWork(candidates.Lines.Sum(static source => source.VisibleSpansByX.Length + 1L));
                clipped = candidates.Lines.Where(source => source.VisibleSpansByX.Any(static span => ClipEnd(span, span.X + span.Advance) < span.X + span.Advance - 0.5D || span.ClipPath is { IsRectangle: true } clip && clip.X > span.X + 0.5D)).Select(static source => source.Y).ToList();
            }
            context.ConsumeWork(clipped.Count + 1L);
            return clipped.Exists(y => Math.Abs(y - line.Y) <= 0.5D);
        }
    }

    private enum GrowthState { Inside, Heading, Outside }

    /// <summary>What the rows found so far tell about the columns of a table that is followed up and down the page.</summary>
    private sealed class TableGrowth {
        private readonly PdfUnderstandingPageContext _context;
        private readonly List<NumberPiece>[] _cells;
        private readonly int[] _figures;
        // The strip each limit can stand in, which every added row can narrow.
        private readonly (double From, double To)[] _strips;

        internal TableGrowth(List<RegionLine> known, double[] limits, PdfUnderstandingPageContext context) {
            _context = context;
            Limits = (double[])limits.Clone();
            int columnCount = limits.Length - 1;
            FontSize = Median(known.Select(static line => line.FontSize).ToList());
            _cells = new List<NumberPiece>[columnCount];
            _figures = new int[columnCount];
            _strips = new (double From, double To)[columnCount];
            for (int column = 0; column < columnCount; column++) {
                _cells[column] = new List<NumberPiece>();
                _strips[column] = (limits[column == 0 ? 0 : column - 1], limits[column + 1]);
            }
            HasNames = known[0].GetCells(limits) is var first && !first.Any(static cell => cell is { } value && IsFigure(value.Text)) && first.Skip(1).Count(static cell => cell is not null) * 2 >= columnCount - 1;
            double pitch = 0D, above = double.NaN;
            int figureRows = 0;
            foreach (RegionLine line in known) {
                context.ConsumeWork(line.Words.Count + columnCount);
                if (!double.IsNaN(above)) pitch = Math.Max(pitch, above - line.Y);
                above = line.Y;
                if (line.CrossesAny(limits)) continue;
                NumberPiece?[] own = line.GetCells(limits);
                AddCells(own);
                if (own.Count(static cell => cell is not null) < 2) continue;
                RowCount++;
                if (IsListMark(line.Words[0].Text)) MarkedRows++;
                if (own.Skip(1).Any(static cell => cell is { } value && IsFigure(value.Text))) figureRows++;
            }
            HoldsFigures = figureRows * 2 > RowCount;
            Reach = Math.Max(Math.Min(Math.Max(pitch, FontSize * 1.3D), FontSize * LargestRowPitch) * 2.1D, FontSize * LargestRowPitch);
        }

        internal double[] Limits { get; }
        internal double FontSize { get; }
        internal int RowCount { get; }
        /// <summary>Whether most rows have a figure behind the first column.</summary>
        internal bool HoldsFigures { get; }
        /// <summary>Whether the first line can hold the names of the columns.</summary>
        internal bool HasNames { get; }
        /// <summary>The rows that start with a number or letter of a list.</summary>
        internal int MarkedRows { get; }
        /// <summary>How far the next line of the table can be.</summary>
        internal double Reach { get; }
        /// <summary>Where the headings between rows start.</summary>
        internal List<double> HeadingLefts { get; } = new();

        internal void AddCells(NumberPiece?[] own) {
            for (int column = 0; column < own.Length; column++) {
                if (own[column] is not { } cell) continue;
                _cells[column].Add(cell);
                if (IsFigure(cell.Text)) _figures[column]++;
                if (column > 0) _strips[column].To = Math.Min(_strips[column].To, cell.From);
                if (column + 1 < own.Length) _strips[column + 1].From = Math.Max(_strips[column + 1].From, cell.To);
            }
        }

        /// <summary>The line with its words parted where the columns end, which moves the limits when need be, or null when a text runs across.</summary>
        internal RegionLine? Fit(RegionLine line) {
            bool parts = false;
            for (int column = 1; column < _strips.Length; column++) {
                if (!line.Crosses(Limits[column])) continue;
                (double from, double to) = _strips[column];
                double best = 0D, place = 0D;
                for (int index = 1; index < line.Words.Count; index++) {
                    NumberPiece before = line.Words[index - 1], after = line.Words[index];
                    double start = Math.Max(before.To, from), end = Math.Min(after.From, to);
                    // Space that an edge of the next column confirms can be as narrow as that between two words.
                    bool aligned = _cells[column].Exists(cell => Math.Abs(cell.From - after.From) <= FontSize * 0.2D);
                    if (end - start < FontSize * (aligned ? 0.25D : PhraseGapInFontSizes) || end - start <= best) continue;
                    best = end - start;
                    place = (start + end) / 2D;
                }
                _context.ConsumeWork(line.Words.Count + _cells[column].Count);
                if (best == 0D) return null;
                Limits[column] = place;
                parts = true;
            }
            return parts ? new RegionLine(line.Y, line.FontSize, line.Words, Limits) : line;
        }

        /// <summary>Whether a row has a figure where most of the others have one.</summary>
        internal bool HoldsExpectedFigure(NumberPiece?[] own) {
            if (!HoldsFigures) return true;
            for (int column = 1; column < own.Length; column++) if (own[column] is { } cell && _figures[column] * 2 >= _cells[column].Count && IsFigure(cell.Text)) return true;
            return false;
        }

        /// <summary>Whether most cells share an edge or the middle with those of their columns.</summary>
        internal bool IsInLine(NumberPiece?[] own) {
            int placed = 0, count = 0;
            for (int column = 0; column < own.Length; column++) {
                if (own[column] is not { } cell) continue;
                count++;
                _context.ConsumeWork(_cells[column].Count + 1L);
                if (_cells[column].FindLastIndex(other => Math.Abs(other.From - cell.From) <= FontSize * 0.3D || Math.Abs(other.To - cell.To) <= FontSize * 0.3D ||
                    Math.Abs(other.From + other.To - cell.From - cell.To) <= FontSize * 0.5D) >= 0) placed++;
                else if (_figures[column] * 2 > _cells[column].Count && !IsFigure(cell.Text) && !IsNumberValue(cell.Text)) return false;
            }
            return placed * 3 >= count * 2;
        }

        /// <summary>Whether every text shares an edge or the middle with cells of its column.</summary>
        internal bool SharesEdges(NumberPiece?[] own) {
            for (int column = 0; column < own.Length; column++) {
                if (own[column] is not { } cell) continue;
                _context.ConsumeWork(_cells[column].Count + 1L);
                if (!_cells[column].Exists(other => Math.Abs(other.From - cell.From) <= FontSize * 0.3D || Math.Abs(other.To - cell.To) <= FontSize * 0.3D ||
                    Math.Abs(other.From + other.To - cell.From - cell.To) <= FontSize * 0.5D)) return false;
            }
            return true;
        }

        /// <summary>Whether every text of the line is set in below one of the line before, as the later lines of wrapped cells are.</summary>
        internal bool IsSetIn(NumberPiece?[] own, RegionLine before) {
            if (own.Skip(1).All(static cell => cell is null) || own.Any(static cell => cell is { } value && IsFigure(value.Text))) return false;
            NumberPiece?[] above = before.GetCells(Limits);
            for (int column = 0; column < own.Length; column++) {
                if (own[column] is { } cell && !(above[column] is { } other && cell.From > other.From + FontSize * 0.5D && cell.From < other.From + FontSize * 4D)) return false;
            }
            return true;
        }
    }

    // The names of groups of columns run across the strips. Without them the lines below still show the columns.
    private static double[]? FindKnownColumns(List<RegionLine> lines, double left, double right, bool joinMarks, PdfUnderstandingPageContext context) {
        double[]? x = null;
        for (int skipped = 0; skipped <= 2 && lines.Count - skipped >= Math.Max(2, skipped * 3); skipped++) {
            if (FindTextColumns(lines.GetRange(skipped, lines.Count - skipped), new List<RegionLine>(), left, right, context, joinMarks) is { } found && (x is null || found.Length > x.Length)) x = found;
        }
        return x;
    }

    /// <summary>
    /// Adds the lines that only go on with the row above: those without the name or number nearly every row starts with,
    /// and those set in from the edge of each of their columns.
    /// </summary>
    private static void ContinueRows(List<RegionLine> lines, int first, double[] columns, bool[] starts, PdfUnderstandingPageContext context) {
        int columnCount = columns.Length - 1, named = 0, marked = 0, single = 0;
        var own = new NumberPiece?[lines.Count][];
        var lefts = new List<double>[columnCount];
        for (int column = 0; column < columnCount; column++) lefts[column] = new List<double>();
        for (int index = first; index < lines.Count; index++) {
            context.ConsumeWork(lines[index].Words.Count + columnCount);
            own[index] = lines[index].GetCells(columns);
            if (lines[index].CrossesAny(columns)) continue;
            if (own[index][0] is not null) named++;
            if (IsListMark(lines[index].Words[0].Text)) marked++;
            single++;
            for (int column = 0; column < columnCount; column++) if (own[index][column] is { } cell) lefts[column].Add(cell.From);
        }
        var edges = new double[columnCount];
        for (int column = 0; column < columnCount; column++) edges[column] = lefts[column].Count == 0 ? columns[column] : lefts[column].Min();
        for (int index = first + 1; index < lines.Count; index++) {
            RegionLine line = lines[index];
            if (!starts[index] || line.CrossesAny(columns) || lines[index - 1].CrossesAny(columns) || lines[index - 1].Y - line.Y > line.FontSize * 1.5D) continue;
            NumberPiece?[] above = own[index - 1], below = own[index];
            bool figuresAbove = above.Skip(1).Any(static cell => cell is { } value && IsFigure(value.Text)), figuresBelow = below.Skip(1).Any(static cell => cell is { } value && IsFigure(value.Text));
            if (figuresAbove && figuresBelow) continue;
            bool unnamed = below[0] is null && columnCount > 2 && named * 10 >= single * 7 && below[1] is { } text && !IsFigure(text.Text);
            bool unmarked = marked * 2 >= single && below[0] is { } label && label.From > edges[0] + line.FontSize * 0.8D && !IsListMark(line.Words[0].Text) && above[0] is not null;
            bool indented = !figuresBelow && below.Skip(1).Any(static cell => cell is not null);
            for (int column = 0; column < columnCount && indented; column++) {
                if (below[column] is { } cell) indented = cell.From > edges[column] + line.FontSize * 0.7D && above[column] is { } other && other.From < cell.From - line.FontSize * 0.5D;
            }
            if (unnamed || unmarked || indented) starts[index] = false;
        }
    }
}
