namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    private const int MinimumNumberColumns = 3;
    private const int MinimumNumberRows = 3;

    /// <summary>
    /// Finds tables without rules by their columns of numbers. Statistical tables set many narrow columns with less
    /// space between them than ordinary cell gaps, and often draw several values with one operator, so each word is
    /// placed on its own: a table is a run of lines whose values fall into the same separate, aligned columns.
    /// </summary>
    private static void RecoverNumberColumnTables(List<PdfStructuredTable> tables, List<List<TextLayoutEngine.TextLine>> bands,
        Action<long>? consumeWork, Action? cancellationCheck) {
        var lines = new List<TextLayoutEngine.TextLine>();
        foreach (List<TextLayoutEngine.TextLine> band in bands) {
            foreach (TextLayoutEngine.TextLine line in band) {
                if (lines.Count == MaximumPositionedRecoveryLines) break;
                lines.Add(line);
            }
        }
        if (lines.Count < MinimumNumberRows) return;
        PdfStableSort.Sort(lines, static (first, second) => second.Y.CompareTo(first.Y));
        lines = JoinRaisedMarks(JoinRowParts(lines), consumeWork);

        // Most pages are prose without such a table, so lines are cut into words only when a line with digits may start one.
        // The cell limit counts words, which are never more than the characters.
        var rows = new NumberLine[lines.Count];
        long characters = 0;
        int cells = 0, counted = 0;
        for (int index = 0; index < lines.Count; index++) {
            cancellationCheck?.Invoke();
            consumeWork?.Invoke(lines[index].Spans.Count);
            rows[index] = new NumberLine(lines[index]);
            characters += rows[index].MaximumPieceCount;
            if (characters <= MaximumPositionedRecoveryCells) continue;
            while (counted <= index) cells += rows[counted++].Pieces.Count;
            if (cells > MaximumPositionedRecoveryCells) return;
        }

        int tableEnd = 0;
        for (int index = 0; index < rows.Length;) {
            cancellationCheck?.Invoke();
            if (!rows[index].StartsTable) {
                index++;
                continue;
            }
            int end = CollectNumberRows(rows, index, out NumberColumnSet columns, consumeWork);
            columns.RemoveValuesBeside(rows);
            if (columns.LineCount >= MinimumNumberRows && columns.AreAligned()) {
                // Rows of marks only show what they are once the columns below them are known.
                int start = index;
                while (start > tableEnd && rows[start - 1].HasOnlyMarks &&
                    rows[start - 1].Line.Y - rows[start].Line.Y <= rows[start].FontSize * 2.8D) {
                    consumeWork?.Invoke(1L + rows[start - 1].Pieces.Count);
                    if (!columns.TryAddMarks(rows[start - 1], start - 1)) break;
                    start--;
                }
                if (BuildNumberTable(rows, start, end, columns, consumeWork) is PdfStructuredTable table) {
                    ReplaceWithNumberTable(tables, table, lines, consumeWork);
                    tableEnd = end;
                }
            }
            index = end;
        }
    }

    // Cells whose baselines differ by a fraction of a point arrive as separate lines of one row.
    private static List<TextLayoutEngine.TextLine> JoinRowParts(List<TextLayoutEngine.TextLine> lines) {
        var rows = new List<TextLayoutEngine.TextLine>(lines.Count);
        for (int index = 0; index < lines.Count;) {
            TextLayoutEngine.TextLine first = lines[index];
            double tolerance = first.Spans.Max(static span => span.FontSize) * 0.15D;
            int end = index + 1;
            while (end < lines.Count && first.Y - lines[end].Y <= tolerance) end++;
            if (end == index + 1) rows.Add(first);
            else {
                List<PdfTextSpan> spans = lines.GetRange(index, end - index).SelectMany(static line => line.Spans).ToList();
                PdfStableSort.Sort(spans, static (left, right) => left.X.CompareTo(right.X));
                rows.Add(new TextLayoutEngine.TextLine(first.Y, spans[0].X, spans.Max(static span => span.X + Math.Max(0D, span.Advance)),
                    string.Empty, spans, first.ReadingDirection));
            }
            index = end;
        }
        return rows;
    }

    // Raised and lowered marks in small letters stand on baselines of their own, in the gaps the text leaves for them.
    private static List<TextLayoutEngine.TextLine> JoinRaisedMarks(List<TextLayoutEngine.TextLine> lines, Action<long>? consumeWork) {
        var sizes = new double[lines.Count];
        for (int index = 0; index < lines.Count; index++) sizes[index] = lines[index].Spans.Max(static span => span.FontSize);
        var rows = new List<TextLayoutEngine.TextLine>(lines.Count);
        double size = 0D;
        for (int index = 0; index < lines.Count; index++) {
            TextLayoutEngine.TextLine line = lines[index];
            if (rows.Count > 0) {
                TextLayoutEngine.TextLine above = rows[rows.Count - 1];
                if (above.Y - line.Y < Math.Max(size, sizes[index]) * 0.5D && Math.Min(size, sizes[index]) <= Math.Max(size, sizes[index]) * 0.85D) {
                    consumeWork?.Invoke(above.Spans.Count + line.Spans.Count);
                    List<PdfTextSpan> spans = above.Spans.Concat(line.Spans).Where(static span => !string.IsNullOrWhiteSpace(span.Text)).ToList();
                    PdfStableSort.Sort(spans, static (left, right) => left.X.CompareTo(right.X));
                    if (HoldsMarksInGaps(spans, Math.Max(size, sizes[index]))) {
                        TextLayoutEngine.TextLine text = size >= sizes[index] ? above : line;
                        rows[rows.Count - 1] = new TextLayoutEngine.TextLine(text.Y, spans[0].X, spans.Max(static span => span.X + Math.Max(0D, span.Advance)),
                            string.Empty, spans, text.ReadingDirection);
                        size = Math.Max(size, sizes[index]);
                        continue;
                    }
                }
            }
            rows.Add(line);
            size = sizes[index];
        }
        return rows;
    }

    /// <summary>
    /// Whether the small texts of a line from left to right are marks: each follows or leads a larger one closely, and
    /// none of them overlap. Small text with more room around it is a line of its own beside the larger one.
    /// </summary>
    private static bool HoldsMarksInGaps(List<PdfTextSpan> spans, double size) {
        if (spans.Count == 0) return false;
        bool attached = true, open = false;
        double end = double.MinValue;
        foreach (PdfTextSpan span in spans) {
            bool small = span.FontSize <= size * 0.85D;
            if (span.X < end - 0.5D) {
                // Words of one line can touch.
                if (small || open || span.X < end - size * 0.2D) return false;
            }
            bool close = span.X - end < size * 0.35D;
            if (small && !open) attached = close;
            else if (small && !close) {
                if (!attached) return false;
                attached = false;
            } else if (!small && open && !attached && !close) return false;
            open = small;
            end = Math.Max(end, span.X + Math.Max(0D, span.Advance));
        }
        return !open || attached;
    }

    // Returns the index after the last line of the table that starts at the given line.
    private static int CollectNumberRows(NumberLine[] rows, int start, out NumberColumnSet columns, Action<long>? consumeWork) {
        columns = new NumberColumnSet();
        columns.TryAdd(rows[start], start);
        int end = start + 1;
        var pitches = new List<double>();
        double previousY = rows[start].Line.Y;
        int crossing = 0, between = 0, wrapped = 0;
        for (int index = start + 1; index < rows.Length; index++) {
            NumberLine row = rows[index];
            consumeWork?.Invoke(1L + row.Pieces.Count);
            // The lines of a text beside the table have baselines of their own. So do the rows of another table there, which
            // can share them with a text below this one.
            if (columns.LineCount > 1 && !row.HasOnlyMarks && row.Pieces.Count > 0 &&
                row.Pieces[row.ValueCount >= MinimumNumberColumns && columns.IsCrossedBy(row) ? row.FirstValue : 0].From >= columns.GetColumns()[columns.GetColumns().Count - 1].To + row.FontSize) {
                // A text that starts beside the values of a row goes on below them, and the next row stands below its end.
                if (previousY - row.Line.Y <= row.FontSize * MaximumParagraphLeading && ++wrapped < 8 &&
                    rows[end - 1].Pieces.Exists(piece => Math.Abs(piece.From - row.Pieces[0].From) <= row.FontSize * 0.1D)) previousY = row.Line.Y;
                continue;
            }
            double gap = previousY - row.Line.Y;
            double pitch = pitches.Count == 0 ? row.FontSize * 1.6D : Median(new List<double>(pitches));
            if (gap > Math.Max(row.FontSize * 2.8D, pitch * 2.4D)) break;
            // Years with more names than years below them are headings of groups of columns.
            if (index == start + 1 && row.ValueCount == 0 && rows[start].Pieces.Skip(rows[start].FirstValue).Take(rows[start].ValueCount).All(static piece => IsYear(piece.Text)) &&
                row.GetPhrases().Count(phrase => phrase.To > rows[start].Pieces[rows[start].FirstValue].From - row.FontSize * 3D) > rows[start].ValueCount) break;
            // The names of the columns come again for the next table.
            if (start > 0 && !row.HasOnlyMarks && gap > pitch * 1.3D && RepeatsNames(rows[start - 1].Line, row.Line)) break;
            previousY = row.Line.Y;
            if (row.HasOnlyMarks && columns.TryAddMarks(row, index)) {
                crossing = between = wrapped = 0;
                end = index + 1;
                continue;
            }
            // Years and footnote marks at the end of a label stand left of the first column.
            if (columns.LineCount >= MinimumNumberRows && row.ValueCount > columns.GetColumns().Count)
                row.SkipValuesBefore(columns.GetColumns()[0].From);
            // The number of a note below the table can stand in its first column, but its text runs on through the others.
            bool isRow = !row.HasOnlyMarks && (row.ValueCount >= MinimumNumberColumns || columns.Contains(row)) && (row.ValueCount > 1 || !columns.IsCrossedBy(row));
            if (row.ValueCount == 0 || !isRow) {
                // Section labels and wrapped labels sit between rows of values; a caption or paragraph does not.
                if (columns.IsCrossedBy(row)) crossing++;
                if (++between >= 4 || crossing >= 2) break;
                continue;
            }
            crossing = between = wrapped = 0;
            if (!columns.TryAdd(row, index)) break;
            if (gap > 0.5D) pitches.Add(gap);
            end = index + 1;
        }
        return end;
    }

    private static PdfStructuredTable? BuildNumberTable(NumberLine[] rows, int start, int end, NumberColumnSet columns, Action<long>? consumeWork) {
        List<NumberColumn> values = columns.GetColumns();
        if (values.Count < MinimumNumberColumns || values.Count >= MaximumPositionedRecoveryColumns) return null;
        double firstValue = values[0].From;

        // Text of a neighbouring page column can share the baselines of the rows. The labels are what stays together
        // next to the values.
        double labelFrom = GetLabelStart(rows, start, end, firstValue, columns);
        var table = new PdfStructuredTable { YTop = rows[start].Line.Y, YBottom = rows[end - 1].Line.Y, Kind = "number-columns" };
        var sourceRuns = new List<PdfTextSpan>();
        var sourceLines = new List<TextLayoutEngine.TextLine>();
        bool hasLabels = labelFrom < firstValue;
        int offset = hasLabels ? 1 : 0;
        double right = values[values.Count - 1].To;
        // What stands beside the table stays where it is, unless it is painted with a cell: a run belongs to one place.
        var trailing = new List<string>();
        var claimed = new List<PdfTextSpan>();

        int headerStart = FindNumberTableHeader(rows, start, values, labelFrom, out int firstRow);
        if (headerStart < firstRow) {
            var header = new string[values.Count + offset];
            for (int index = 0; index < header.Length; index++) header[index] = string.Empty;
            var headerNotes = new List<string>();
            for (int index = headerStart; index < firstRow; index++) {
                claimed.Clear();
                NumberPiece[] phrases = rows[index].GetPhrases().ToArray();
                foreach (NumberPiece phrase in phrases) {
                    if (phrase.To > labelFrom - 0.5D && phrase.From < right) AddRuns(rows[index], phrase.From, phrase.To);
                }
                // The phrases run from left to right, so what is kept from the left of the labels comes before them.
                foreach (NumberPiece phrase in phrases) {
                    int column = -1;
                    if (phrase.To <= labelFrom - 0.5D) {
                        if (!TryClaim(rows[index], phrase)) continue;
                    } else if (phrase.From >= right) {
                        if (TryClaim(rows[index], phrase)) headerNotes.Add(phrase.Text);
                        continue;
                    } else column = FindHeaderColumn(phrase, values, labelFrom);
                    int cell = column < 0 ? 0 : column + offset;
                    header[cell] = header[cell].Length == 0 ? phrase.Text : header[cell] + " " + phrase.Text;
                }
                sourceLines.Add(rows[index].Line);
            }
            table.YTop = rows[headerStart].Line.Y;
            table.MutableRows.Add(header);
            trailing.Add(string.Join(" ", headerNotes));
        }

        int openLabel = -1;
        double openY = 0D, noteFrom = 0D, noteY = 0D;
        for (int index = firstRow; index < rows.Length; index++) {
            NumberLine row = rows[index];
            // A text behind the values goes on below its first line, also in the last row. Values apart from each other are a row of another table.
            if (!columns.HasLine(index) && (row.ValueCount < MinimumNumberColumns || row.GetPhrases().Count() < 2) && trailing.Count > 0 && trailing[trailing.Count - 1].Length > 0 && row.Pieces.Count > 0 &&
                Math.Abs(row.Pieces[0].From - noteFrom) <= row.FontSize * 0.1D && noteY - row.Line.Y <= row.FontSize * MaximumParagraphLeading) {
                AddRuns(row, row.Pieces[0].From, row.Pieces[row.Pieces.Count - 1].To);
                trailing[trailing.Count - 1] += " " + string.Join(" ", row.Pieces.Select(static piece => piece.Text));
                sourceLines.Add(row.Line);
                noteY = row.Line.Y;
                table.YBottom = Math.Min(table.YBottom, noteY);
                continue;
            }
            if (index >= end) break;
            var cells = new string[values.Count + offset];
            for (int cell = 0; cell < cells.Length; cell++) cells[cell] = string.Empty;
            bool placesValues = columns.HasLine(index);
            var label = new List<NumberPiece>();
            var beside = new List<NumberPiece>();
            claimed.Clear();
            for (int piece = 0; piece < row.Pieces.Count; piece++) {
                NumberPiece value = row.Pieces[piece];
                if (value.To <= labelFrom - 0.5D) {
                    beside.Add(value);
                    continue;
                }
                if (placesValues && piece >= row.FirstValue && piece < row.FirstValue + row.ValueCount) {
                    int column = values.FindIndex(candidate => value.From < candidate.To && value.To > candidate.From);
                    if (column < 0 && value.From >= right) {
                        beside.Add(value);
                        continue;
                    }
                    if (column < 0) return null;
                    int cell = column + offset;
                    cells[cell] = cells[cell].Length == 0 ? value.Text : cells[cell] + " " + value.Text;
                } else if (!placesValues && value.From < right || placesValues && piece < row.FirstValue) {
                    label.Add(value);
                } else if (placesValues && value.From < right && IsAlone(row, piece) && values.FindIndex(candidate => value.From < candidate.To && value.To > candidate.From) is var named && named >= 0 && cells[named + offset].Length == 0) {
                    // "2011, 2012, Aug.": a name among the years above the values. "n/a" stands for a value as well.
                    cells[named + offset] = value.Text;
                } else {
                    beside.Add(value);
                    continue;
                }
                AddRuns(row, value.From, value.To);
            }
            NumberPiece[] kept = beside.Where(piece => TryClaim(row, piece)).ToArray();
            label.InsertRange(0, kept.Where(piece => piece.From < firstValue));
            string note = string.Join(" ", kept.Where(piece => piece.From >= firstValue).Select(static piece => piece.Text));
            if (label.Count > 0) {
                string text = JoinLabel(label);
                cells[0] = cells[0].Length == 0 ? text : text + " " + cells[0];
            }
            if (note.Length == 0 && cells.All(static cell => cell.Length == 0)) continue;
            sourceLines.Add(row.Line);
            // A label that goes on in small letters is one label, whose values stand beside its last line.
            if (openLabel >= 0 && placesValues && hasLabels && cells[0].Length > 0 && char.IsLower(cells[0][0]) &&
                openY - row.Line.Y <= row.FontSize * 1.5D && table.MutableRows[openLabel][0].LastOrDefault() != ':') {
                cells[0] = table.MutableRows[openLabel][0] + " " + cells[0];
                table.MutableRows[openLabel] = cells;
                trailing[openLabel] = note;
                noteY = row.Line.Y;
                noteFrom = kept.FirstOrDefault(piece => piece.From >= right).From;
                openLabel = -1;
                continue;
            }
            table.MutableRows.Add(cells);
            trailing.Add(note);
            openLabel = !placesValues && note.Length == 0 && cells.Skip(1).All(static cell => cell.Length == 0) ? table.MutableRows.Count - 1 : -1;
            openY = noteY = row.Line.Y;
            noteFrom = kept.FirstOrDefault(piece => piece.From >= right).From;
        }

        if (hasLabels) table.MutableColumns.Add(new PdfStructuredTableColumn { From = labelFrom, To = firstValue });
        for (int index = 0; index < values.Count; index++) {
            table.MutableColumns.Add(new PdfStructuredTableColumn {
                From = index == 0 ? firstValue : (values[index - 1].To + values[index].From) / 2D,
                To = index == values.Count - 1 ? right : (values[index].To + values[index + 1].From) / 2D
            });
        }
        if (trailing.Any(static note => note.Length > 0)) {
            for (int index = 0; index < table.MutableRows.Count; index++)
                table.MutableRows[index] = table.MutableRows[index].Append(trailing[index]).ToArray();
            table.MutableColumns.Add(new PdfStructuredTableColumn { From = right, To = Math.Max(right, sourceRuns.Max(static span => span.X + Math.Max(0D, span.Advance))) });
        }
        // Dots that lead from a year to its values are no column.
        for (int column = table.MutableColumns.Count - 2; column > 0; column--) {
            if (!table.MutableRows.Exists(row => IsDotLeader(row[column])) ||
                !table.MutableRows.TrueForAll(row => row[column].Length == 0 || row[column].Length > 5 && IsDotLeader(row[column]))) continue;
            table.MutableColumns[column - 1].To = table.MutableColumns[column].To;
            table.MutableColumns.RemoveAt(column);
            for (int row = 0; row < table.MutableRows.Count; row++)
                table.MutableRows[row] = table.MutableRows[row].Where((_, cell) => cell != column).ToArray();
        }
        table.SourceRuns = sourceRuns.Distinct().ToArray();
        table.SourceLines = sourceLines;
        return table;

        static bool IsAlone(NumberLine row, int piece) => row.Pieces[piece].From - row.Pieces[piece - 1].To >= row.FontSize * 0.6D &&
            (piece + 1 == row.Pieces.Count || row.Pieces[piece + 1].From - row.Pieces[piece].To >= row.FontSize * 0.6D);

        void AddRuns(NumberLine row, double from, double to) {
            consumeWork?.Invoke(row.Line.Spans.Count);
            foreach (PdfTextSpan span in row.Line.Spans) {
                if (span.X >= to || span.X + Math.Max(0D, span.Advance) <= from) continue;
                sourceRuns.Add(span);
                claimed.Add(span);
            }
        }

        bool TryClaim(NumberLine row, NumberPiece piece) {
            if (claimed.Count == 0) return false;
            consumeWork?.Invoke(claimed.Count);
            if (!claimed.Exists(span => span.X < piece.To && span.X + Math.Max(0D, span.Advance) > piece.From)) return false;
            AddRuns(row, piece.From, piece.To);
            return true;
        }
    }

    // The labels start after the widest gap that separates every row's words from what precedes them, if those
    // preceding words read as prose; otherwise they are part of the labels.
    private static double GetLabelStart(NumberLine[] rows, int start, int end, double firstValue, NumberColumnSet values) {
        var labels = new NumberColumnSet();
        for (int index = start; index < end; index++) {
            // A mark can be wider than the numbers of its column and start before them.
            double limit = values.HasLine(index) && rows[index].ValueCount > 0 ? Math.Min(firstValue, rows[index].Pieces[rows[index].FirstValue].From) : firstValue;
            foreach (NumberPiece phrase in rows[index].GetPhrases()) {
                if (phrase.From >= limit) break;
                labels.AddInterval(phrase.From, Math.Min(phrase.To, limit), index);
            }
        }
        List<NumberColumn> columns = labels.GetColumns();
        if (columns.Count == 0) return firstValue;
        int first = columns.Count - 1;
        while (first > 0) {
            NumberColumn previous = columns[first - 1];
            double fontSize = rows[start].FontSize;
            if (columns[first].From - previous.To >= fontSize && previous.To - previous.From >= fontSize * MinimumProseColumnWidthInFontSizes &&
                previous.LineCount * 2 >= end - start && ReadsAsProse(previous)) break;
            first--;
        }
        // Nearly every row of a table has its label, but a text beside it has lines of its own.
        NumberColumn label = columns[first];
        int valueLines = Enumerable.Range(start, end - start).Count(values.HasLine);
        int unnamed = Enumerable.Range(start, end - start).Count(index => values.HasLine(index) && !label.Lines.Contains(index));
        if (unnamed > 1 && unnamed * 3 >= valueLines &&
            firstValue - label.To >= rows[start].FontSize && ReadsAsProse(label)) return firstValue;
        return label.From;

        bool ReadsAsProse(NumberColumn column) {
            int prose = 0, count = 0;
            for (int index = start; index < end; index++) {
                NumberPiece[] words = rows[index].Pieces.Where(piece => piece.From >= column.From - 0.5D && piece.To <= column.To + 0.5D).ToArray();
                if (words.Length == 0) continue;
                count++;
                // Some scripts write no spaces between words.
                if ((words.Length >= 4 || words.Sum(static word => word.Text.Count(static character => character >= '\u3000')) >= 15) && words[words.Length - 1].To - words[0].From >= (column.To - column.From) * MinimumProseLineFill) prose++;
            }
            return prose * 2 >= count;
        }
    }

    // Header lines are the ones right above the values whose phrases each stay over one column. The heading of the first
    // section can stand between them and is the first row then.
    private static int FindNumberTableHeader(NumberLine[] rows, int start, List<NumberColumn> values, double labelFrom, out int firstRow) {
        firstRow = start;
        int section = -1;
        var named = new HashSet<int>();
        int header = start;
        double previousY = rows[start].Line.Y;
        double[]? limits = null;
        for (int index = start - 1; index >= 0 && start - index <= 6; index--) {
            NumberLine row = rows[index];
            if (previousY - row.Line.Y > 0D || row.Line.Y - previousY > row.FontSize * (index == start - 1 ? 3D : 2.2D)) break;
            // The lines of a text beside the table stand between its own.
            if (row.Pieces.Count > 0 && !row.GetPhrases().Any(phrase => phrase.To > labelFrom - 0.5D && phrase.From < values[values.Count - 1].To)) continue;
            // The headings of groups of columns are a row of their own above the names.
            if (named.Count * 2 >= values.Count && labelFrom < values[0].From && FindEqualGroups(row.GetPhrases().Where(phrase =>
                phrase.To > values[0].From && phrase.From < values[values.Count - 1].To).ToList(), limits ??= GetLimits(), row.FontSize, out _) is not null) break;
            bool fits = false, hasLabel = false;
            int numbers = 0;
            var used = new HashSet<int>();
            foreach (NumberPiece phrase in row.GetPhrases()) {
                if (phrase.To <= labelFrom - 0.5D || phrase.From >= values[values.Count - 1].To) continue;
                int column = FindHeaderColumn(phrase, values, labelFrom);
                if (column < -1 || column >= 0 && !used.Add(column)) {
                    fits = false;
                    used.Clear();
                    break;
                }
                fits |= column >= 0;
                hasLabel |= column < 0;
                if (column >= 0 && IsNumberValue(phrase.Text) && !IsYear(phrase.Text)) numbers++;
            }
            if (index == start - 1 && hasLabel && !fits && row.Pieces[row.Pieces.Count - 1].To <= values[0].From &&
                row.Pieces[0].From >= labelFrom - row.FontSize && row.GetPhrases().Count() == 1) {
                section = index;
                previousY = row.Line.Y;
                continue;
            }
            // A labelled line of numbers is a row whose cells could not be placed, not a header.
            if (!fits || hasLabel && numbers * 2 >= used.Count) break;
            named.UnionWith(used);
            header = index;
            previousY = row.Line.Y;
        }
        // A caption or a heading over a few columns names too little to be the header.
        if (named.Count * 2 < values.Count) return start;
        if (section >= 0) firstRow = section;
        return header;

        double[] GetLimits() {
            var x = new double[values.Count + 2];
            x[0] = labelFrom;
            for (int column = 0; column <= values.Count; column++)
                x[column + 1] = column == 0 ? values[0].From : column == values.Count ? values[column - 1].To : (values[column - 1].To + values[column].From) / 2D;
            return x;
        }
    }

    // The value column a header phrase belongs to, -1 for the label column, or -2 when it reaches over several.
    private static int FindHeaderColumn(NumberPiece phrase, List<NumberColumn> values, double labelFrom) {
        int found = -2;
        for (int index = 0; index < values.Count; index++) {
            if (phrase.From >= values[index].To || phrase.To <= values[index].From) continue;
            if (found >= 0) return -2;
            found = index;
        }
        if (found >= 0) return phrase.From < values[0].From && phrase.From <= labelFrom + 1D && labelFrom < values[0].From ? -2 : found;
        if (phrase.To <= values[0].From) return values[0].From - phrase.To < phrase.From - labelFrom ? 0 : -1;
        // A phrase between two columns names the nearer one.
        double best = double.MaxValue;
        for (int index = 0; index < values.Count; index++) {
            double distance = Math.Max(values[index].From - phrase.To, phrase.From - values[index].To);
            if (distance < best) { best = distance; found = index; }
        }
        return found;
    }

    private static bool IsYear(string text) =>
        text.Length == 4 && (text[0] is '1' or '2') && PdfUnicodeScalarAnalysis.IsAllDecimalDigits(text);

    private static string JoinLabel(List<NumberPiece> pieces) {
        string text = string.Join(" ", pieces.Select(static piece => piece.Text));
        // Dot leaders lead to the value; a single point can end an abbreviation.
        int end = text.Length, dots = 0;
        while (end > 0 && (text[end - 1] is '.' or '\u2026' || char.IsWhiteSpace(text[end - 1]))) {
            if (text[end - 1] == '.') dots++;
            else if (text[end - 1] == '\u2026') dots += 3;
            end--;
        }
        return dots > 1 ? text.Substring(0, end) : text;
    }

    private static bool IsDotLeader(string text) {
        foreach (char character in text) if (character != '.' && character != '\u2026') return false;
        return text.Length > 0;
    }

    private static void ReplaceWithNumberTable(List<PdfStructuredTable> tables, PdfStructuredTable table, List<TextLayoutEngine.TextLine> lines, Action<long>? consumeWork) {
        var runs = new PdfRunSet();
        foreach (PdfTextSpan run in table.SourceRuns) runs.Add(run);
        consumeWork?.Invoke(table.SourceRuns.Count);
        var replaced = new List<PdfStructuredTable>();
        int replacedRuns = 0, lostRuns = 0;
        bool? goesOnBefore = null, goesOnAfter = null;
        double left = table.Columns[0].From, right = table.Columns[table.Columns.Count - 1].To;
        foreach (PdfStructuredTable existing in tables) {
            int shared = 0, own = 0, beside = 0, names = 0, figuresAbove = 0;
            consumeWork?.Invoke(existing.SourceRuns.Count);
            foreach (PdfTextSpan run in existing.SourceRuns) {
                if (string.IsNullOrWhiteSpace(run.Text)) continue;
                if (runs.Contains(run)) shared++;
                else if (IsBeside(run, existing.Columns.Count)) beside++;
                // Names further above are added to the table once its columns are known.
                else if (run.Y > table.YTop && run.Y - table.YTop <= run.FontSize * 4D) {
                    if (IsFigure(run.Text.Trim())) figuresAbove++;
                    else names++;
                } else own++;
            }
            if (figuresAbove > names) own += figuresAbove;
            if (shared == 0) continue;
            bool moreDetailed = table.Columns.Count > existing.Columns.Count || beside > 0 && own == 0 ||
                table.Columns.Count == existing.Columns.Count && (table.Rows.Count > existing.Rows.Count ||
                    table.Rows.Count == existing.Rows.Count && PartsSignsFromAmounts(existing));
            // A table that already separates these columns stays, and so do tables with rows the numbers do not reach.
            if (!moreDetailed) return;
            replacedRuns += shared;
            lostRuns += own;
            replaced.Add(existing);
        }
        if (lostRuns * 5 > replacedRuns) return;
        foreach (PdfStructuredTable existing in replaced) tables.Remove(existing);
        tables.Add(table);

        // Text of the next column of the page is no loss: it goes back to where it belongs. It has baselines of its own, or goes
        // on above and below the table.
        bool IsBeside(PdfTextSpan run, int columnCount) {
            bool after = run.X >= right;
            if (!after && run.X + Math.Max(0D, run.Advance) > left) return false;
            consumeWork?.Invoke(table.SourceLines.Count + 1L);
            return !table.SourceLines.Any(line => Math.Abs(line.Y - run.Y) <= run.FontSize * 0.1D) || columnCount <= table.Columns.Count && (after ? goesOnAfter ??= GoesOn(true) : goesOnBefore ??= GoesOn(false));
        }

        bool GoesOn(bool after) {
            bool above = false, below = false;
            foreach (TextLayoutEngine.TextLine line in lines) {
                consumeWork?.Invoke(1L);
                double reach = line.Y > table.YTop ? line.Y - table.YTop : table.YBottom - line.Y;
                if (reach <= 0.5D || reach > 36D) continue;
                consumeWork?.Invoke(line.Spans.Count + 1L);
                if (!line.Spans.Any(span => !string.IsNullOrWhiteSpace(span.Text) && (after ? span.X >= right : span.X + Math.Max(0D, span.Advance) <= left))) continue;
                if (line.Y > table.YTop) above = true;
                else below = true;
            }
            return above && below;
        }
    }

    // "3.5% $" beside "3,740": the sign of an amount that stands in the next cell.
    private static bool PartsSignsFromAmounts(PdfStructuredTable table) => table.Rows.Any(static row => {
        for (int column = 0; column + 1 < row.Length; column++) {
            if (row[column].Length > 1 && row[column][row[column].Length - 1] is ('$' or '\u20AC' or '\u00A3' or '\u00A5') &&
                char.IsWhiteSpace(row[column][row[column].Length - 2]) && IsNumberValue(row[column + 1])) return true;
        }
        return false;
    });

    internal readonly struct NumberPiece {
        internal NumberPiece(string text, double from, double to) {
            Text = text;
            From = from;
            To = to;
        }

        internal string Text { get; }
        internal double From { get; }
        internal double To { get; }
    }

    /// <summary>One line cut into its words, with the longest unbroken sequence of values among them.</summary>
    private sealed class NumberLine {
        private readonly bool _mayHoldDigits;
        private List<NumberPiece>? _pieces;
        private double _fontSize;
        private int _firstValue;
        private int _valueCount;
        private bool _hasOnlyMarks;

        internal NumberLine(TextLayoutEngine.TextLine line) {
            Line = line;
            for (int span = 0; span < line.Spans.Count; span++) {
                string text = line.Spans[span].Text;
                MaximumPieceCount += Math.Max(1, text.Length);
                // Digits outside the basic plane take two characters.
                for (int index = 0; index < text.Length && !_mayHoldDigits; index++)
                    _mayHoldDigits = char.IsDigit(text[index]) || char.IsSurrogate(text[index]);
            }
        }

        private List<NumberPiece> Cut() {
            PdfTextSpan[] spans = Line.VisibleSpansByX;
            _fontSize = spans.Length == 0 ? 0D : spans.Max(static span => span.FontSize);
            if (Line.ReadingDirection == PdfReadingDirection.RightToLeft) return _pieces = new List<NumberPiece>();
            List<NumberPiece> pieces = _pieces = JoinPieces(CutSpans(spans), _fontSize);
            int first = 0;
            for (int index = 0; index <= pieces.Count; index++) {
                if (index < pieces.Count && (IsNumberValue(pieces[index].Text) || index > first && IsEmptyMark(index))) continue;
                if (index - first > _valueCount) {
                    _firstValue = first;
                    _valueCount = index - first;
                }
                first = index + 1;
            }
            // Signs and dashes alone say nothing about numbers, and a number set close to the label belongs to it.
            bool hasDigits = false;
            for (int index = _firstValue; index < _firstValue + _valueCount; index++) hasDigits |= PdfUnicodeScalarAnalysis.ContainsDecimalDigit(pieces[index].Text);
            if (!hasDigits) _hasOnlyMarks = _valueCount > 0;
            else if (_valueCount > 0 && _firstValue > 0 && !IsDotLeader(pieces[_firstValue - 1].Text) &&
                pieces[_firstValue].From - pieces[_firstValue - 1].To < _fontSize * 0.5D) {
                _firstValue++;
                _valueCount--;
            }
            // So does a number that starts a text of several words beside the table.
            int last = _firstValue + _valueCount - 1;
            if (_valueCount > 1 && last + 2 < pieces.Count && IsWordAfter(last + 1) && IsWordAfter(last + 2) && pieces[last].From - pieces[last - 1].To >= _fontSize) _valueCount--;
            return pieces;

            bool IsWordAfter(int index) => pieces[index].From - pieces[index - 1].To < _fontSize * 0.5D && pieces[index].Text.Length > 1 && char.IsLower(pieces[index].Text[1]);
        }

        // Dots between two numbers stand for a value that is not there; after a label they lead to the first number, also
        // after one that is a number when enough others follow.
        private bool IsEmptyMark(int index) => IsLonePoint(index) || Pieces[index].Text.Length >= 3 && (index != 1 || Pieces[index].Text.Length <= 5 || Pieces.Count < 2 + MinimumNumberColumns) &&
            IsDotLeader(Pieces[index].Text) &&
            (index + 1 == Pieces.Count || IsNumberValue(Pieces[index + 1].Text) || IsDotLeader(Pieces[index + 1].Text));

        // One point as far from the numbers beside it as columns are from each other stands for a missing value too.
        private bool IsLonePoint(int index) => Pieces[index].Text == "." && Pieces[index].From - Pieces[index - 1].To >= _fontSize &&
            (index + 1 == Pieces.Count || Pieces[index + 1].From - Pieces[index].To >= _fontSize);

        internal TextLayoutEngine.TextLine Line { get; }
        internal int MaximumPieceCount { get; }
        internal List<NumberPiece> Pieces => _pieces ?? Cut();
        internal double FontSize { get { if (_pieces is null) Cut(); return _fontSize; } }
        internal int FirstValue { get { if (_pieces is null) Cut(); return _firstValue; } }
        internal int ValueCount { get { if (_pieces is null) Cut(); return _valueCount; } }

        /// <summary>Whether the values are all dashes, "N/A" and the like, which only mean something in columns of numbers.</summary>
        internal bool HasOnlyMarks { get { if (_pieces is null) Cut(); return _hasOnlyMarks; } }
        internal bool StartsTable => _mayHoldDigits && ValueCount >= MinimumNumberColumns && !HasOnlyMarks;

        internal void SkipValuesBefore(double x) {
            while (ValueCount > 0 && Pieces[_firstValue].To <= x) {
                _firstValue++;
                _valueCount--;
            }
        }

        /// <summary>Words that follow one another at ordinary word spacing.</summary>
        internal IEnumerable<NumberPiece> GetPhrases() {
            for (int index = 0; index < Pieces.Count;) {
                int end = index + 1;
                while (end < Pieces.Count && Pieces[end].From - Pieces[end - 1].To < FontSize * 0.6D) end++;
                yield return new NumberPiece(string.Join(" ", Pieces.Skip(index).Take(end - index).Select(static piece => piece.Text)),
                    Pieces[index].From, Pieces[end - 1].To);
                index = end;
            }
        }

        internal static List<NumberPiece> CutWords(PdfTextSpan[] spans, double fontSize) => JoinPieces(CutSpans(spans), fontSize);

        private static List<NumberPiece> CutSpans(PdfTextSpan[] spans) {
            var pieces = new List<NumberPiece>();
            foreach (PdfTextSpan span in spans) {
                string text = span.Text;
                bool hasBoundaries = PdfTextAdvanceProjection.TryGetResolvedBoundaries(span, out double[] boundaries) &&
                    boundaries.Length == text.Length + 1;
                if (!hasBoundaries && span.LeadingTrimmedCharacterBoundaries is { } trimmed && trimmed.Length == text.Length + 1) {
                    boundaries = trimmed;
                    hasBoundaries = true;
                }
                if (!hasBoundaries) {
                    pieces.Add(new NumberPiece(text.Trim(), span.X, span.X + Math.Max(0D, span.Advance)));
                    continue;
                }
                for (int index = 0; index < text.Length;) {
                    if (char.IsWhiteSpace(text[index])) { index++; continue; }
                    int end = index + 1;
                    while (end < text.Length && !char.IsWhiteSpace(text[end])) end++;
                    pieces.Add(new NumberPiece(text.Substring(index, end - index), span.X + boundaries[index], span.X + boundaries[end]));
                    index = end;
                }
            }
            return pieces;
        }

        // Kerning and font changes cut words into parts, and a currency sign can stand apart from its amount.
        private static List<NumberPiece> JoinPieces(List<NumberPiece> pieces, double fontSize) {
            var joined = new List<NumberPiece>(pieces.Count);
            for (int index = 0; index < pieces.Count; index++) {
                NumberPiece piece = pieces[index];
                if (joined.Count > 0) {
                    NumberPiece previous = joined[joined.Count - 1];
                    double gap = piece.From - previous.To;
                    bool continues = gap < fontSize * 0.12D && !IsDotLeader(previous.Text) && (!IsDotLeader(piece.Text) || IsDecimalPoint(previous, index));
                    bool amount = previous.Text is "$" or "\u20AC" or "\u00A3" or "\u00A5" && IsNumberValue(piece.Text);
                    // "2.9 (2.7)": the second amount goes with the first.
                    bool beside = !continues && gap < fontSize * 0.45D && IsInParentheses(piece.Text) && char.IsDigit(previous.Text[previous.Text.Length - 1]) && IsNumberValue(previous.Text);
                    // "67 258": a narrow space parts the thousands.
                    bool thousands = !continues && gap < fontSize * 0.35D && EndsWithDigitGroup(previous.Text) && StartsWithDigitGroup(piece.Text);
                    if (continues || amount || beside || thousands) {
                        joined[joined.Count - 1] = new NumberPiece(beside || thousands ? previous.Text + " " + piece.Text : previous.Text + piece.Text, Math.Min(previous.From, piece.From), Math.Max(previous.To, piece.To));
                        continue;
                    }
                }
                joined.Add(piece);
            }
            return joined;

            static bool IsInParentheses(string text) => text.Length > 2 && text[0] == '(' && text[text.Length - 1] == ')' && char.IsDigit(text[text.Length - 2]) && IsNumberValue(text);

            // Up to three digits after a sign, or three after another space.
            static bool EndsWithDigitGroup(string text) {
                int digits = 0;
                while (digits < text.Length && char.IsDigit(text[text.Length - digits - 1])) digits++;
                return digits == 3 && text.Length > 4 && text[text.Length - 4] == ' ' || digits is > 0 and < 4 && (digits == text.Length || digits + 1 == text.Length && text[0] is '+' or '-' or '\u2212' or '\u2013' or '(');
            }

            static bool StartsWithDigitGroup(string text) => text.Length > 2 && char.IsDigit(text[0]) && char.IsDigit(text[1]) && char.IsDigit(text[2]) &&
                (text.Length == 3 || !char.IsDigit(text[3])) && IsNumberValue(text);

            // A point drawn on its own between two digits parts the decimals from the number, and leads to nothing.
            bool IsDecimalPoint(NumberPiece previous, int index) => pieces[index].Text == "." && index + 1 < pieces.Count &&
                char.IsDigit(previous.Text[previous.Text.Length - 1]) && char.IsDigit(pieces[index + 1].Text[0]) && pieces[index + 1].From - pieces[index].To < fontSize * 0.12D;
        }
    }

    // Numbers with their usual signs, and the marks tables use where there is no number: a dash, (NA), (X), n.a.
    private static bool IsNumberValue(string text) {
        if (text.Length == 0 || text.Length > 24 || IsDotLeader(text) && text.Length != 3 && text != "\u2026") return false;
        if (text is "-" or "\u2013" or "\u2014" or "\u2212" or "\u00AD" or "--" or "..." or "\u2026" or "*" or "NA" or "N/A" or "n.a." or "n/a" or "X") return true;
        if (text.Length <= 5 && text[0] == '(' && text[text.Length - 1] == ')' && text.Skip(1).Take(text.Length - 2).All(static character => char.IsUpper(character))) return true;
        int digits = 0, letters = 0;
        for (int index = 0; index < text.Length; index++) {
            char character = text[index];
            if (char.IsDigit(character)) digits++;
            else if (char.IsLetter(character)) letters++;
            else if (!(character is '.' or ',' or '-' or '\u2013' or '\u2014' or '\u2212' or '\u00AD' or '+' or '%' or '(' or ')' or '$' or '\u20AC' or '\u00A3' or
                '\u00A5' or '*' or '/' or ':' or '\u00B1' or '\u2020' or '\u2021' or '\'' or '\u2019' or '[' or ']' or '<' or '>' or '~' or '#' or ' ')) return false;
        }
        // "(1," is part of a list of numbers; "(**)" marks an amount too small to show.
        if (text[text.Length - 1] == ',') return false;
        return digits > 0 ? letters <= 1 : text.All(static character => character is '(' or ')' or '*');
    }

    private sealed class NumberColumn {
        internal double From;
        internal double To;
        internal readonly HashSet<int> Lines = new();
        internal readonly List<(double From, double To)> Values = new();
        internal int LineCount => Lines.Count;
    }

    /// <summary>The separate intervals the values of a run of lines occupy.</summary>
    private sealed class NumberColumnSet {
        private readonly List<NumberColumn> _columns = new();
        private readonly HashSet<int> _lines = new();
        private readonly HashSet<int> _markLines = new();
        private double _fontSize;

        internal int LineCount => _lines.Count;
        internal bool HasLine(int line) => _lines.Contains(line) || _markLines.Contains(line);
        internal List<NumberColumn> GetColumns() => _columns;

        /// <summary>Adds a line unless two of its values would share a column.</summary>
        internal bool TryAdd(NumberLine row, int line) {
            var touched = new HashSet<NumberColumn>();
            for (int index = row.FirstValue; index < row.FirstValue + row.ValueCount; index++) {
                NumberPiece value = row.Pieces[index];
                // Most values lie in one column, so its lines are only copied when a second one joins it.
                HashSet<int>? joined = null;
                bool copied = false;
                foreach (NumberColumn column in _columns) {
                    if (value.From >= column.To || value.To <= column.From) continue;
                    if (!touched.Add(column) || joined?.Overlaps(column.Lines) == true) return false;
                    if (joined == null) {
                        joined = column.Lines;
                        continue;
                    }
                    if (!copied) joined = new HashSet<int>(joined);
                    copied = true;
                    joined.UnionWith(column.Lines);
                }
            }
            for (int index = row.FirstValue; index < row.FirstValue + row.ValueCount; index++)
                AddInterval(row.Pieces[index].From, row.Pieces[index].To, line);
            _lines.Add(line);
            _fontSize = Math.Max(_fontSize, row.FontSize);
            return true;
        }

        /// <summary>
        /// Adds a line of marks for missing numbers when each lies in a column of its own and only a note beside the
        /// table follows them. It does not count as a line of numbers, nor for the alignment, because marks are often centered.
        /// </summary>
        internal bool TryAddMarks(NumberLine row, int line) {
            int end = row.FirstValue + row.ValueCount;
            if (row.ValueCount < 2 || end < row.Pieces.Count && row.Pieces[end].From < _columns[_columns.Count - 1].To || !Contains(row)) return false;
            for (int index = row.FirstValue; index < end; index++) {
                NumberPiece mark = row.Pieces[index];
                _columns.Find(column => mark.From < column.To && mark.To > column.From)!.Lines.Add(line);
            }
            _markLines.Add(line);
            return true;
        }

        /// <summary>Whether every value of a line lies in a column of its own that is already there.</summary>
        internal bool Contains(NumberLine row) {
            var used = new HashSet<NumberColumn>();
            for (int index = row.FirstValue; index < row.FirstValue + row.ValueCount; index++) {
                NumberPiece value = row.Pieces[index];
                NumberColumn? found = null;
                foreach (NumberColumn column in _columns) {
                    if (value.From >= column.To || value.To <= column.From) continue;
                    if (found != null) return false;
                    found = column;
                }
                if (found == null || !used.Add(found)) return false;
            }
            return true;
        }

        /// <summary>Whether running text of the line covers several columns.</summary>
        internal bool IsCrossedBy(NumberLine row) {
            foreach (NumberPiece phrase in row.GetPhrases()) {
                if (_columns.Count(column => phrase.From < column.From && phrase.To > column.To) >= 2) return true;
            }
            return false;
        }

        internal void AddInterval(double from, double to, int line) {
            int index = 0;
            while (index < _columns.Count && _columns[index].To <= from) index++;
            if (index == _columns.Count || _columns[index].From >= to) _columns.Insert(index, new NumberColumn { From = from, To = to });
            NumberColumn column = _columns[index];
            column.From = Math.Min(column.From, from);
            column.To = Math.Max(column.To, to);
            while (index + 1 < _columns.Count && _columns[index + 1].From < column.To) {
                NumberColumn next = _columns[index + 1];
                column.To = Math.Max(column.To, next.To);
                column.Lines.UnionWith(next.Lines);
                column.Values.AddRange(next.Values);
                _columns.RemoveAt(index + 1);
            }
            column.Lines.Add(line);
            column.Values.Add((from, to));
        }

        /// <summary>
        /// Leaves out the marks of a chart and other numbers far beside the table: after columns with a value in most lines
        /// and a wide gap they stand in few of the lines.
        /// </summary>
        internal void RemoveValuesBeside(NumberLine[] rows) {
            int end = _columns.Count;
            while (end > MinimumNumberColumns && _columns[end - 1].Lines.Count * 2 < _lines.Count) end--;
            if (end == _columns.Count || _columns[end].From - _columns[end - 1].To < _fontSize * 5D || _columns.Take(end).Any(column => column.Lines.Count * 2 < _lines.Count)) return;
            // Several columns with values in the same lines belong to the table, however few lines those are. Another table
            // beside it has labels of its own before its values, if only in other lines.
            double from = _columns[end - 1].To, to = _columns[end].From;
            if (_columns.Count - end > 1 && _columns[end].Lines.Count > 1 && _columns.Skip(end + 1).All(column => column.Lines.SetEquals(_columns[end].Lines)) &&
                !_lines.Any(line => rows[line].Pieces.Exists(piece => piece.From >= from && piece.To <= to))) return;
            _columns.RemoveRange(end, _columns.Count - end);
        }

        /// <summary>Whether most columns hold values in most lines and share a left edge, right edge or center.</summary>
        internal bool AreAligned() {
            if (_columns.Count < MinimumNumberColumns) return false;
            int aligned = 0, values = 0;
            double tolerance = Math.Max(0.75D, _fontSize * 0.35D);
            foreach (NumberColumn column in _columns) {
                values += column.Values.Count;
                if (column.Values.Count >= 2 && (IsAligned(column.Values.Select(static value => value.To).ToList()) ||
                    IsAligned(column.Values.Select(static value => value.From).ToList()) ||
                    IsAligned(column.Values.Select(static value => (value.From + value.To) / 2D).ToList()))) aligned++;
            }
            // The parts of a formula touch each other.
            if (_columns.Count == MinimumNumberColumns && _columns.Skip(1).Where((column, index) => column.From - _columns[index].To < _fontSize * 0.25D).Any()) return false;
            return aligned * 4 >= _columns.Count * 3 && values * 2 >= _columns.Count * _lines.Count;

            bool IsAligned(List<double> edges) {
                double middle = Median(edges);
                return edges.Count(edge => Math.Abs(edge - middle) <= tolerance) * 4 >= edges.Count * 3;
            }
        }
    }
}
