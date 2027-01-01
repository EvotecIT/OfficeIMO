using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Finds vertical writing and lays it out as text that runs down the page. Producers paint a column of Chinese or Japanese
/// as upright characters one under the other, or with a font for vertical writing. As a line turned by a quarter, with its
/// top to the right, such a column reads like any other turned line, and the next column is the line below it.
/// </summary>
internal static class PdfVerticalText {
    /// <summary>The middle of a character above the baseline that a turned line has in the same place.</summary>
    internal const double CenterEm = 0.38D;
    /// <summary>Where the top of a character lies above its baseline, as in the default vertical metrics of a font.</summary>
    private const double TopEm = 0.88D;
    private const double MaximumPitchEm = 1.6D;

    private const string VerticalForms = "\uFE10\uFE11\uFE12\uFE13\uFE14\uFE15\uFE16\uFE17\uFE18\uFE19\uFE30\uFE31\uFE32\uFE33\uFE34\uFE35\uFE36\uFE37" +
        "\uFE38\uFE39\uFE3A\uFE3B\uFE3C\uFE3D\uFE3E\uFE3F\uFE40\uFE41\uFE42\uFE43\uFE44\uFE47\uFE48";
    private const string OrdinaryForms = "，、。：；！？〖〗…‥—–_﹏（）｛｝〔〕【】《》〈〉「」『』［］";

    /// <summary>Returns the runs with those of vertical writing turned, in the same order, or the same list when there are none.</summary>
    internal static IReadOnlyList<PdfTextSpan> Turn(IReadOnlyList<PdfTextSpan> runs, Action<long>? consumeWork = null) {
        if (!MayHoldVerticalText(runs)) return runs;
        consumeWork?.Invoke(runs.Count);
        List<Column> columns = FindColumns(runs, consumeWork);
        PdfTextSpan[]? turned = null;
        if (columns.Count > 0) {
            var inColumn = new HashSet<int>(columns.SelectMany(static column => column.Cells).SelectMany(static cell => Enumerable.Range(cell.First, cell.Count)));
            var beside = new Beside(runs, inColumn);
            columns.RemoveAll(column => beside.HasText(column, consumeWork));
            foreach (Column column in columns) TurnColumn(runs, column, turned ??= runs.ToArray());
        }
        for (int index = 0; index < runs.Count; index++) {
            if (runs[index].VerticalColumn is { } column) {
                (turned ??= runs.ToArray())[index] = runs[index].WithVerticalLayout(column.X, column.Y, column.RotationDegrees, column.Advance, ToOrdinaryForms(runs[index].Text));
            }
        }
        return turned ?? runs;
    }

    private static bool MayHoldVerticalText(IReadOnlyList<PdfTextSpan> runs) {
        int single = 0;
        for (int index = 0; index < runs.Count; index++) {
            if (runs[index].VerticalColumn is not null || IsCharacter(runs[index].Text) && ++single == 2) return true;
        }
        return false;
    }

    private static List<Column> FindColumns(IReadOnlyList<PdfTextSpan> runs, Action<long>? consumeWork) {
        var columns = new List<Column>();
        var loose = new List<Cell>();
        Column? current = null;
        for (int index = 0; index < runs.Count; index++) {
            PdfTextSpan run = runs[index];
            if (run.VerticalColumn is not null) { Close(); continue; }
            if (string.IsNullOrWhiteSpace(run.Text)) continue;
            if (IsCharacter(run.Text)) {
                Cell cell = Cell.From(run, index, 1, run.Advance, run.RotationDegrees);
                if (current?.Accepts(cell) != true) {
                    Close();
                    current = new Column(run.RotationDegrees);
                }
                current!.Add(cell, isCharacter: true);
            } else if (current is not null) {
                // A short number stands upright in one place of the column, and longer words lie on their side.
                if (TryReadUprightNumber(runs, index, current, out Cell number)) {
                    current.Add(number, isCharacter: false);
                    index += number.Count - 1;
                } else if (!current.GoesOnAfter(run)) Close();
            }
        }
        Close();
        // The last column of a paragraph can hold one character, level with the first one of the column beside it.
        // A group that is no column stays ordinary text, also for the columns beside it.
        columns.RemoveAll(static column => !column.IsVertical);
        if (columns.Count == 0 || loose.Count == 0) return columns;
        var byTop = columns.ToList();
        byTop.Sort(static (first, second) => first.Cells[0].Top.CompareTo(second.Cells[0].Top));
        foreach (Cell cell in loose) {
            double reach = cell.Size * Column.LevelEm;
            int low = 0, high = byTop.Count;
            while (low < high) {
                int middle = (low + high) / 2;
                if (byTop[middle].Cells[0].Top < cell.Top - reach) low = middle + 1;
                else high = middle;
            }
            for (; low < byTop.Count && byTop[low].Cells[0].Top <= cell.Top + reach; low++) {
                consumeWork?.Invoke(1);
                if (!byTop[low].StartsLevelWith(cell)) continue;
                var single = new Column(cell.RotationDegrees) { IsRemainder = true };
                single.Add(cell, isCharacter: true);
                columns.Add(single);
                break;
            }
        }
        return columns;

        void Close() {
            if (current is { Cells.Count: 1 }) loose.Add(current.Cells[0]);
            else if (current is not null) columns.Add(current);
            current = null;
        }
    }

    private static bool TryReadUprightNumber(IReadOnlyList<PdfTextSpan> runs, int start, Column column, out Cell cell) {
        cell = default;
        PdfTextSpan first = runs[start];
        if (Math.Abs(first.RotationDegrees - column.RotationDegrees) > 0.5D) return false;
        int end = start, length = 0;
        double width = 0D;
        for (; end < runs.Count; end++) {
            PdfTextSpan run = runs[end];
            if (!run.Text.All(static character => character <= '\u00FF' && char.IsLetterOrDigit(character) || character is '!' or '?') || run.Text.Length == 0 ||
                Math.Abs(run.RotationDegrees - first.RotationDegrees) > 0.5D) break;
            (double along, double across) = ToAxes(run.X - first.X, run.Y - first.Y, first.RotationDegrees);
            if (Math.Abs(across) > GetSize(first) * 0.1D || Math.Abs(along - width) > GetSize(first) * 0.25D) break;
            width = along + run.Advance;
            length += run.Text.Length;
        }
        if (length is 0 or > 4) return false;
        cell = Cell.From(first, start, end - start, width, first.RotationDegrees);
        return width <= cell.Size * MaximumPitchEm && column.Accepts(cell);
    }

    private static void TurnColumn(IReadOnlyList<PdfTextSpan> runs, Column column, PdfTextSpan[] turned) {
        double radians = column.RotationDegrees * Math.PI / 180D, rightX = Math.Cos(radians), rightY = Math.Sin(radians);
        for (int index = 0; index < column.Cells.Count; index++) {
            Cell cell = column.Cells[index];
            double height = index + 1 < column.Cells.Count ? cell.Top - column.Cells[index + 1].Top : cell.Size;
            if (height <= 0D || height > cell.Size * MaximumPitchEm) height = cell.Size;
            for (int part = 0; part < cell.Count; part++) {
                double across = cell.Center - cell.Size * CenterEm, along = cell.Top - height * part / cell.Count;
                PdfTextSpan run = runs[cell.First + part];
                turned[cell.First + part] = run.WithVerticalLayout(rightX * across - rightY * along, rightY * across + rightX * along,
                    PdfAdvancedUnderstandingStages.NormalizeAngle(column.RotationDegrees - 90D), height / cell.Count, ToOrdinaryForms(run.Text));
            }
        }
    }

    private static string ToOrdinaryForms(string text) {
        char[]? characters = null;
        for (int index = 0; index < text.Length; index++) {
            int form = text[index] is >= '\uFE10' and <= '\uFE48' ? VerticalForms.IndexOf(text[index]) : -1;
            if (form >= 0) (characters ??= text.ToCharArray())[index] = OrdinaryForms[form];
        }
        return characters is null ? text : new string(characters);
    }

    // The distance along and across a line of the given direction.
    private static (double Along, double Across) ToAxes(double x, double y, double rotationDegrees) {
        double radians = rotationDegrees * Math.PI / 180D, cosine = Math.Cos(radians), sine = Math.Sin(radians);
        return (cosine * x + sine * y, cosine * y - sine * x);
    }

    private static double GetSize(PdfTextSpan run) => Math.Max(0.01D, run.PageFontSize);

    /// <summary>Whether vertical writing shows the character upright, one below the other.</summary>
    internal static bool IsUprightCharacter(char character) => PdfWriter.IsEastAsianText(character);

    private static bool IsCharacter(string text) {
        string trimmed = text.Length > 2 ? text.Trim() : text;
        return trimmed.Length is 1 or 2 && PdfWriter.IsEastAsianText(trimmed[0]) && (trimmed.Length == 1 || char.IsSurrogatePair(trimmed, 0) || char.IsWhiteSpace(trimmed[1])) ||
            trimmed.Length == 1 && (VerticalForms.Contains(trimmed[0]) || "—–…‥“”‘’·−".Contains(trimmed[0]));
    }

    private readonly struct Cell {
        private Cell(int first, int count, double center, double top, double size, double rotationDegrees) {
            First = first;
            Count = count;
            Center = center;
            Top = top;
            Size = size;
            RotationDegrees = rotationDegrees;
        }

        internal int First { get; }
        internal int Count { get; }
        internal double Center { get; }
        internal double Top { get; }
        internal double Size { get; }
        internal double RotationDegrees { get; }

        internal static Cell From(PdfTextSpan run, int first, int count, double width, double rotationDegrees) {
            (double along, double across) = ToAxes(run.X, run.Y, rotationDegrees);
            double size = GetSize(run);
            return new Cell(first, count, along + width / 2D, across + size * TopEm, size, rotationDegrees);
        }
    }

    private sealed class Column {
        internal const double LevelEm = 0.3D;
        private double _end;
        private int _characters;
        private bool _endsWithLetter;

        internal Column(double rotationDegrees) => RotationDegrees = rotationDegrees;

        internal double RotationDegrees { get; }
        internal List<Cell> Cells { get; } = new();
        internal bool IsRemainder { get; set; }
        internal bool IsVertical => IsRemainder || _characters >= 2;

        internal void Add(Cell cell, bool isCharacter) {
            Cells.Add(cell);
            _end = cell.Top - cell.Size;
            if (isCharacter) _characters++;
            _endsWithLetter = !isCharacter;
        }

        internal bool Accepts(Cell cell) {
            Cell last = Cells[Cells.Count - 1];
            double size = Math.Max(last.Size, cell.Size), gap = _end - cell.Top;
            // Upright letters and figures stand as close as they are wide or high, "I" closer than half an em.
            double minimumPitch = _endsWithLetter ? 0.25D : 0.5D;
            return Math.Abs(cell.RotationDegrees - RotationDegrees) <= 0.5D && Math.Min(last.Size, cell.Size) >= size * 0.6D &&
                Math.Abs(cell.Center - last.Center) <= size * 0.3D && cell.Top < last.Top - size * (minimumPitch - 0.1D) &&
                gap >= -size * (1D - minimumPitch) && gap <= size * (MaximumPitchEm - 1D);
        }

        /// <summary>Whether a run lies on its side in this column, so that the characters after it still belong to the column.</summary>
        internal bool GoesOnAfter(PdfTextSpan run) {
            double turn = PdfAdvancedUnderstandingStages.NormalizeAngle(run.RotationDegrees - RotationDegrees);
            if (Math.Abs(turn + 90D) > 0.5D) return false;
            Cell last = Cells[Cells.Count - 1];
            double size = GetSize(run);
            (double center, double top) = ToAxes(run.X, run.Y, RotationDegrees);
            if (Math.Abs(center + size * CenterEm - last.Center) > last.Size * 0.5D || Math.Abs(_end - top) > last.Size * 1.5D) return false;
            _end = top - run.Advance;
            return true;
        }

        internal bool StartsLevelWith(Cell cell) => Math.Abs(cell.RotationDegrees - RotationDegrees) <= 0.5D &&
            Math.Abs(Cells[0].Top - cell.Top) <= cell.Size * LevelEm && Cells[0].Center - cell.Center is var distance &&
            distance >= cell.Size && distance <= cell.Size * 3D;
    }

    /// <summary>The upright text that stands directly beside a column. Characters of horizontal lines can lie one under the other too.</summary>
    private sealed class Beside {
        private readonly List<(double Y, PdfTextSpan Run)> _runs = new();

        internal Beside(IReadOnlyList<PdfTextSpan> runs, HashSet<int> inColumn) {
            for (int index = 0; index < runs.Count; index++) {
                PdfTextSpan run = runs[index];
                if (!inColumn.Contains(index) && run.VerticalColumn is null && !string.IsNullOrWhiteSpace(run.Text)) _runs.Add((ToAxes(run.X, run.Y, run.RotationDegrees).Across, run));
            }
            _runs.Sort(static (left, right) => left.Y.CompareTo(right.Y));
        }

        internal bool HasText(Column column, Action<long>? consumeWork) {
            int touched = 0;
            foreach (Cell cell in column.Cells) {
                double baseline = cell.Top - cell.Size * TopEm, tolerance = cell.Size * 0.25D;
                int low = 0, high = _runs.Count;
                while (low < high) {
                    int middle = (low + high) / 2;
                    if (_runs[middle].Y < baseline - tolerance) low = middle + 1;
                    else high = middle;
                }
                for (; low < _runs.Count && _runs[low].Y <= baseline + tolerance; low++) {
                    consumeWork?.Invoke(1);
                    PdfTextSpan run = _runs[low].Run;
                    if (Math.Abs(run.RotationDegrees - column.RotationDegrees) > 0.5D) continue;
                    double start = ToAxes(run.X, run.Y, run.RotationDegrees).Along;
                    if (start - cell.Center > cell.Size || cell.Center - start - run.Advance > cell.Size) continue;
                    touched++;
                    break;
                }
            }
            return touched * 3 > column.Cells.Count;
        }
    }
}
