namespace OfficeIMO.Access {
    /// <summary>Order in which Detail records fill a printed page.</summary>
    public enum AccessReportColumnOrder {
        /// <summary>Fill each row from left to right.</summary>
        AcrossThenDown,
        /// <summary>Fill each column from top to bottom.</summary>
        DownThenAcross
    }

    /// <summary>Fixed-size Detail cells for an ungrouped report or label sheet.</summary>
    public sealed class AccessReportColumns {
        /// <summary>Specify spacing in twips. Omit both dimensions to use the report width and Detail height.</summary>
        public AccessReportColumns(int count, AccessReportColumnOrder order, int columnSpacing = 0, int rowSpacing = 0,
            int? itemWidth = null, int? itemHeight = null) {
            if (count < 1) throw new ArgumentOutOfRangeException(nameof(count));
            if (order is not (AccessReportColumnOrder.AcrossThenDown or AccessReportColumnOrder.DownThenAcross))
                throw new ArgumentOutOfRangeException(nameof(order));
            if (columnSpacing < 0) throw new ArgumentOutOfRangeException(nameof(columnSpacing));
            if (rowSpacing < 0) throw new ArgumentOutOfRangeException(nameof(rowSpacing));
            if (itemWidth.HasValue != itemHeight.HasValue)
                throw new ArgumentException("Supply both item dimensions or use the Detail size.");
            if (itemWidth <= 0) throw new ArgumentOutOfRangeException(nameof(itemWidth));
            if (itemHeight <= 0) throw new ArgumentOutOfRangeException(nameof(itemHeight));
            Count = count;
            Order = order;
            ColumnSpacing = columnSpacing;
            RowSpacing = rowSpacing;
            ItemWidth = itemWidth;
            ItemHeight = itemHeight;
        }

        internal (int Width, int Height) Measure(AccessDesignerNode detail, int reportWidth, AccessReportPageSettings settings, int capacity) {
            int width = ItemWidth ?? reportWidth;
            int height = ItemHeight ?? detail.Height!.Value;
            long across = (long)Count * width + (long)(Count - 1) * ColumnSpacing;
            if (across > settings.Width - settings.LeftMargin - settings.RightMargin || height > capacity ||
                detail.Children.Any(c => c.Left + c.Width > width || c.Top + c.Height > height))
                throw new ArgumentException("All columns must fit the page and each control must fit its cell.", nameof(settings));
            return (width, height);
        }

        /// <summary>Number of cells across the page.</summary>
        public int Count { get; }
        /// <summary>Record flow across the grid.</summary>
        public AccessReportColumnOrder Order { get; }
        /// <summary>Horizontal gap between columns in twips.</summary>
        public int ColumnSpacing { get; }
        /// <summary>Vertical gap between rows in twips.</summary>
        public int RowSpacing { get; }
        /// <summary>Cell width in twips, or null for the report width.</summary>
        public int? ItemWidth { get; }
        /// <summary>Cell height in twips, or null for the Detail height.</summary>
        public int? ItemHeight { get; }
    }
}
