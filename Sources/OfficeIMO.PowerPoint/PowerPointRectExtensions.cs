namespace OfficeIMO.PowerPoint {
    /// <summary>Splits and trims <see cref="OfficeRect"/> regions when laying out slides.</summary>
    public static class PowerPointRectExtensions {
        /// <summary>Splits the region into equal columns separated by a gutter.</summary>
        public static IReadOnlyList<OfficeRect> SplitColumns(this OfficeRect rect, int columnCount, OfficeLength gutter) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(columnCount);
            if (gutter < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(gutter));
            long totalGutter = checked(gutter.ToEmus() * (columnCount - 1));
            if (totalGutter > rect.Width.ToEmus()) throw new ArgumentOutOfRangeException(nameof(gutter), "Gutter exceeds available width.");
            var columnWidth = OfficeLength.Emus(checked(rect.Width.ToEmus() - totalGutter) / columnCount);
            if (columnWidth <= OfficeLength.Zero) throw new InvalidOperationException("Column width is not positive.");

            var columns = new OfficeRect[columnCount];
            OfficeLength left = rect.Left;
            for (int i = 0; i < columnCount; i++) {
                columns[i] = new OfficeRect(left, rect.Top, columnWidth, rect.Height);
                left += columnWidth + gutter;
            }
            return columns;
        }

        /// <summary>Splits the region into equal rows separated by a gutter.</summary>
        public static IReadOnlyList<OfficeRect> SplitRows(this OfficeRect rect, int rowCount, OfficeLength gutter) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(rowCount);
            if (gutter < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(gutter));
            long totalGutter = checked(gutter.ToEmus() * (rowCount - 1));
            if (totalGutter > rect.Height.ToEmus()) throw new ArgumentOutOfRangeException(nameof(gutter), "Gutter exceeds available height.");
            var rowHeight = OfficeLength.Emus(checked(rect.Height.ToEmus() - totalGutter) / rowCount);
            if (rowHeight <= OfficeLength.Zero) throw new InvalidOperationException("Row height is not positive.");

            var rows = new OfficeRect[rowCount];
            OfficeLength top = rect.Top;
            for (int i = 0; i < rowCount; i++) {
                rows[i] = new OfficeRect(rect.Left, top, rect.Width, rowHeight);
                top += rowHeight + gutter;
            }
            return rows;
        }

        /// <summary>Splits the region into an equal row and column grid.</summary>
        public static OfficeRect[,] SplitGrid(this OfficeRect rect, int rowCount, int columnCount, OfficeLength rowGutter, OfficeLength columnGutter) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(rowCount);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(columnCount);
            if (rowGutter < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(rowGutter));
            if (columnGutter < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(columnGutter));

            var grid = new OfficeRect[rowCount, columnCount];
            var rows = rect.SplitRows(rowCount, rowGutter);
            for (int row = 0; row < rowCount; row++) {
                var columns = rows[row].SplitColumns(columnCount, columnGutter);
                for (int column = 0; column < columnCount; column++) grid[row, column] = columns[column];
            }
            return grid;
        }

        /// <summary>Returns a region inset equally on every side.</summary>
        public static OfficeRect Inset(this OfficeRect rect, OfficeLength inset) => rect.Inset(OfficeInsets.Uniform(inset));

        /// <summary>Returns a region inset by individual side values.</summary>
        public static OfficeRect Inset(this OfficeRect rect, OfficeInsets insets) {
            if (insets.Left < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(insets), "Insets cannot be negative.");
            if (insets.Top < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(insets), "Insets cannot be negative.");
            if (insets.Right < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(insets), "Insets cannot be negative.");
            if (insets.Bottom < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(insets), "Insets cannot be negative.");
            if (insets.Left + insets.Right >= rect.Width || insets.Top + insets.Bottom >= rect.Height) {
                throw new ArgumentOutOfRangeException(nameof(insets), "Insets exceed the layout region.");
            }
            return new OfficeRect(rect.Left + insets.Left, rect.Top + insets.Top,
                rect.Width - insets.Left - insets.Right, rect.Height - insets.Top - insets.Bottom);
        }

        /// <summary>Returns the top part with the requested height.</summary>
        public static OfficeRect TakeTop(this OfficeRect rect, OfficeLength height) {
            ValidateHeight(rect, height);
            return new OfficeRect(rect.Left, rect.Top, rect.Width, height);
        }

        /// <summary>Returns the bottom part with the requested height.</summary>
        public static OfficeRect TakeBottom(this OfficeRect rect, OfficeLength height) {
            ValidateHeight(rect, height);
            return new OfficeRect(rect.Left, rect.Bottom - height, rect.Width, height);
        }

        private static void ValidateHeight(OfficeRect rect, OfficeLength height) {
            if (height <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(height));
            if (height > rect.Height) throw new ArgumentOutOfRangeException(nameof(height), "Requested height exceeds the layout region.");
        }
    }
}
