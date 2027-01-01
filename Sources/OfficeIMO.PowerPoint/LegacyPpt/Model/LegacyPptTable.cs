using OfficeIMO.Drawing.Binary;
using System.Collections.ObjectModel;

namespace OfficeIMO.PowerPoint.LegacyPpt.Model {
    /// <summary>Represents a native binary PowerPoint table decoded from an OfficeArt shape group.</summary>
    internal sealed class LegacyPptTable {
        private const ushort TablePropertiesId = 0x039F;
        private const int MaximumTableDimension = 1024;
        private const long MaximumTableGridCells = 100_000L;

        private LegacyPptTable(IReadOnlyList<int> columnBoundaries,
            IReadOnlyList<int> rowBoundaries,
            IReadOnlyList<LegacyPptTableCell> cells,
            byte? styleFlags,
            bool hasExplicitGridLines) {
            ColumnWidths = new ReadOnlyCollection<int>(CreateSizes(columnBoundaries));
            RowHeights = new ReadOnlyCollection<int>(CreateSizes(rowBoundaries));
            Cells = new ReadOnlyCollection<LegacyPptTableCell>(cells.ToArray());
            FirstRow = HasStyleFlag(styleFlags, 0);
            LastRow = HasStyleFlag(styleFlags, 1);
            FirstColumn = HasStyleFlag(styleFlags, 2);
            LastColumn = HasStyleFlag(styleFlags, 3);
            BandedRows = HasStyleFlag(styleFlags, 4);
            BandedColumns = HasStyleFlag(styleFlags, 5);
            HasExplicitGridLines = hasExplicitGridLines;
        }

        /// <summary>Gets the number of table rows.</summary>
        public int Rows => RowHeights.Count;

        /// <summary>Gets the number of table columns.</summary>
        public int Columns => ColumnWidths.Count;

        /// <summary>Gets column widths in the table group's master-unit coordinate system.</summary>
        public IReadOnlyList<int> ColumnWidths { get; }

        /// <summary>Gets row heights in the table group's master-unit coordinate system.</summary>
        public IReadOnlyList<int> RowHeights { get; }

        /// <summary>Gets native table cells in row-major drawing order.</summary>
        public IReadOnlyList<LegacyPptTableCell> Cells { get; }

        /// <summary>Gets whether first-row styling was retained by the binary producer.</summary>
        public bool FirstRow { get; }

        /// <summary>Gets whether last-row styling was retained by the binary producer.</summary>
        public bool LastRow { get; }

        /// <summary>Gets whether first-column styling was retained by the binary producer.</summary>
        public bool FirstColumn { get; }

        /// <summary>Gets whether last-column styling was retained by the binary producer.</summary>
        public bool LastColumn { get; }

        /// <summary>Gets whether alternating row styling was retained by the binary producer.</summary>
        public bool BandedRows { get; }

        /// <summary>Gets whether alternating column styling was retained by the binary producer.</summary>
        public bool BandedColumns { get; }

        internal bool HasExplicitGridLines { get; }

        internal static LegacyPptTable? TryCreate(OfficeArtShapeStyle style,
            IReadOnlyList<LegacyPptShape> children,
            byte? styleFlags = null) {
            ArgumentNullException.ThrowIfNull(style);
            ArgumentNullException.ThrowIfNull(children);
            OfficeArtProperty? tableMarker = style.Properties.LastOrDefault(
                property => property.PropertyId == TablePropertiesId
                    && !property.IsComplex && !property.IsBlipId);
            if (tableMarker == null || (tableMarker.Value & 1U) == 0U) return null;

            LegacyPptShape[] candidates = children.Where(IsCellCandidate).ToArray();
            if (candidates.Length == 0) return null;
            int[] horizontal = candidates.SelectMany(shape => new[] {
                    shape.Bounds.Left,
                    checked(shape.Bounds.Left + shape.Bounds.Width)
                })
                .Distinct().OrderBy(value => value).ToArray();
            int[] vertical = candidates.SelectMany(shape => new[] {
                    shape.Bounds.Top,
                    checked(shape.Bounds.Top + shape.Bounds.Height)
                })
                .Distinct().OrderBy(value => value).ToArray();
            if (horizontal.Length < 2 || vertical.Length < 2) return null;
            LegacyPptShape[] lines = children.Where(IsGridLineCandidate).ToArray();
            horizontal = AddLineEnds(horizontal, lines.Where(line => line.Bounds.Height == 0).Select(line => (line.Bounds.Left, line.Bounds.Width)));
            vertical = AddLineEnds(vertical, lines.Where(line => line.Bounds.Width == 0).Select(line => (line.Bounds.Top, line.Bounds.Height)));
            long columns = horizontal.Length - 1L;
            long rows = vertical.Length - 1L;
            if (columns > MaximumTableDimension || rows > MaximumTableDimension ||
                columns * rows > MaximumTableGridCells) {
                return null;
            }

            ILookup<int, LegacyPptShape> horizontalLines = lines.Where(line => line.Bounds.Height == 0)
                .ToLookup(line => line.Bounds.Top);
            ILookup<int, LegacyPptShape> verticalLines = lines.Where(line => line.Bounds.Width == 0)
                .ToLookup(line => line.Bounds.Left);
            var cells = new List<LegacyPptTableCell>(candidates.Length);
            foreach (LegacyPptShape candidate in candidates) {
                int left = Array.BinarySearch(horizontal, candidate.Bounds.Left);
                int right = Array.BinarySearch(horizontal,
                    checked(candidate.Bounds.Left + candidate.Bounds.Width));
                int top = Array.BinarySearch(vertical, candidate.Bounds.Top);
                int bottom = Array.BinarySearch(vertical,
                    checked(candidate.Bounds.Top + candidate.Bounds.Height));
                if (left < 0 || right <= left || top < 0 || bottom <= top) {
                    return null;
                }
                int cellLeft = horizontal[left];
                int cellRight = horizontal[right];
                int cellTop = vertical[top];
                int cellBottom = vertical[bottom];
                cells.Add(new LegacyPptTableCell(top, left,
                    bottom - top, right - left, candidate,
                    FindBorder(verticalLines[cellLeft], cellTop, vertical: true),
                    FindBorder(horizontalLines[cellTop], cellLeft, vertical: false),
                    FindBorder(verticalLines[cellRight], cellTop, vertical: true),
                    FindBorder(horizontalLines[cellBottom], cellLeft, vertical: false)));
            }
            if (cells.GroupBy(cell => (cell.Row, cell.Column)).Any(group => group.Count() > 1)) {
                return null;
            }
            return new LegacyPptTable(horizontal, vertical, cells
                .OrderBy(cell => cell.Row)
                .ThenBy(cell => cell.Column)
                .ToArray(), styleFlags, lines.Length > 0);
        }

        private static bool IsCellCandidate(LegacyPptShape shape) =>
            shape.Bounds.Width > 0 && shape.Bounds.Height > 0
            && shape.Kind is LegacyPptShapeKind.TextBox
                or LegacyPptShapeKind.Rectangle
                or LegacyPptShapeKind.AutoShape;

        private static bool IsGridLineCandidate(LegacyPptShape shape) =>
            shape.Kind == LegacyPptShapeKind.Line
            && (shape.Bounds.Width == 0 || shape.Bounds.Height == 0);

        // A column or row that every cell merges away shows only in where the lines along it end.
        private static int[] AddLineEnds(int[] positions, IEnumerable<(int Start, int Length)> lines) {
            const int minimumDistance = 8;
            var result = new List<int>(positions);
            foreach (int end in lines.SelectMany(line => new[] { line.Start, checked(line.Start + line.Length) }).Distinct().OrderBy(value => value)) {
                int index = result.BinarySearch(end);
                if (index >= 0) continue;
                index = ~index;
                if (index > 0 && index < result.Count && end - result[index - 1] >= minimumDistance && result[index] - end >= minimumDistance) result.Insert(index, end);
            }
            return result.ToArray();
        }

        // One line often serves a whole row or column, and a merged cell can have one for each column or row it spans, so the
        // border is the last line that covers the start of the side.
        private static LegacyPptTableBorder? FindBorder(IEnumerable<LegacyPptShape> lines, int start, bool vertical) {
            LegacyPptShape? line = FindLine(lines, start, vertical);
            if (line == null) return null;
            if (line.Style.LineEnabled == false
                || line.Style.LineWidthEmus is <= 0) {
                return new LegacyPptTableBorder(isVisible: false,
                    color: line.LineColor ?? "000000", widthPoints: 0D);
            }
            return new LegacyPptTableBorder(isVisible: true,
                color: line.LineColor ?? "000000",
                widthPoints: line.Style.LineWidthEmus.HasValue
                    ? line.Style.LineWidthEmus.Value / 12700D
                    : 0.75D,
                line.Style);
        }

        private static LegacyPptShape? FindLine(IEnumerable<LegacyPptShape> lines, int start, bool vertical) => lines.LastOrDefault(candidate => {
            int from = vertical ? candidate.Bounds.Top : candidate.Bounds.Left;
            return from <= start && start < from + (vertical ? candidate.Bounds.Height : candidate.Bounds.Width);
        });

        /// <summary>Finds the shape that draws the border at a place among the shapes of the table.</summary>
        internal static LegacyPptShape? FindLine(IEnumerable<LegacyPptShape> shapes, bool isHorizontal, int position, int start) =>
            FindLine(shapes.Where(shape => IsGridLineCandidate(shape)
                && (isHorizontal ? shape.Bounds.Height == 0 && shape.Bounds.Top == position
                    : shape.Bounds.Width == 0 && shape.Bounds.Left == position)), start, vertical: !isHorizontal);

        private static bool HasStyleFlag(byte? flags, int bit) =>
            flags.HasValue && (flags.Value & (1 << bit)) != 0;

        private static int[] CreateSizes(IReadOnlyList<int> boundaries) {
            var sizes = new int[boundaries.Count - 1];
            for (int index = 0; index < sizes.Length; index++) {
                sizes[index] = checked(boundaries[index + 1] - boundaries[index]);
            }
            return sizes;
        }
    }

    /// <summary>Represents one native binary PowerPoint table cell.</summary>
    internal sealed class LegacyPptTableCell {
        internal LegacyPptTableCell(int row, int column, int rowSpan,
            int columnSpan, LegacyPptShape sourceShape,
            LegacyPptTableBorder? leftBorder,
            LegacyPptTableBorder? topBorder,
            LegacyPptTableBorder? rightBorder,
            LegacyPptTableBorder? bottomBorder) {
            Row = row;
            Column = column;
            RowSpan = rowSpan;
            ColumnSpan = columnSpan;
            SourceShape = sourceShape ?? throw new ArgumentNullException(nameof(sourceShape));
            LeftBorder = leftBorder;
            TopBorder = topBorder;
            RightBorder = rightBorder;
            BottomBorder = bottomBorder;
        }

        /// <summary>Gets the zero-based starting row.</summary>
        public int Row { get; }

        /// <summary>Gets the zero-based starting column.</summary>
        public int Column { get; }

        /// <summary>Gets the number of rows occupied by the cell.</summary>
        public int RowSpan { get; }

        /// <summary>Gets the number of columns occupied by the cell.</summary>
        public int ColumnSpan { get; }

        /// <summary>Gets the source OfficeArt cell shape and its text/style metadata.</summary>
        public LegacyPptShape SourceShape { get; }

        /// <summary>Gets the resolved left border, including an explicit invisible border.</summary>
        public LegacyPptTableBorder? LeftBorder { get; }

        /// <summary>Gets the resolved top border, including an explicit invisible border.</summary>
        public LegacyPptTableBorder? TopBorder { get; }

        /// <summary>Gets the resolved right border, including an explicit invisible border.</summary>
        public LegacyPptTableBorder? RightBorder { get; }

        /// <summary>Gets the resolved bottom border, including an explicit invisible border.</summary>
        public LegacyPptTableBorder? BottomBorder { get; }
    }

    /// <summary>Describes one native binary PowerPoint table border.</summary>
    internal readonly struct LegacyPptTableBorder {
        internal LegacyPptTableBorder(bool isVisible, string color,
            double widthPoints, OfficeArtShapeStyle? style = null) {
            IsVisible = isVisible;
            Color = color;
            WidthPoints = widthPoints;
            Style = style;
        }

        /// <summary>Gets whether the border is explicitly visible.</summary>
        public bool IsVisible { get; }

        /// <summary>Gets the resolved border color as RRGGBB.</summary>
        public string Color { get; }

        /// <summary>Gets the border width in points.</summary>
        public double WidthPoints { get; }

        /// <summary>Gets the style of the line that draws a visible border.</summary>
        internal OfficeArtShapeStyle? Style { get; }
    }
}
