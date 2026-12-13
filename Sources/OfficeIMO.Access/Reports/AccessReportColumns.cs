namespace OfficeIMO.Access {
    /// <summary>Order in which Detail records fill a printed page.</summary>
    public enum AccessReportColumnOrder {
        /// <summary>Fill each row from left to right.</summary>
        AcrossThenDown,
        /// <summary>Fill each column from top to bottom.</summary>
        DownThenAcross
    }

    /// <summary>Fixed-size Detail cells for a report or label sheet.</summary>
    public sealed class AccessReportColumns {
        /// <summary>Defines a grid. Omit both item dimensions to use the report width and Detail height.</summary>
        public AccessReportColumns(int count, AccessReportColumnOrder order, OfficeLength columnSpacing = default, OfficeLength rowSpacing = default,
            OfficeLength? itemWidth = null, OfficeLength? itemHeight = null)
            : this(count, order, AccessTwips.From(columnSpacing, nameof(columnSpacing)), AccessTwips.From(rowSpacing, nameof(rowSpacing)),
                AccessTwips.Positive(itemWidth, nameof(itemWidth)), AccessTwips.Positive(itemHeight, nameof(itemHeight))) { }

        internal AccessReportColumns(int count, AccessReportColumnOrder order, int columnSpacing, int rowSpacing,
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
            ColumnSpacingTwips = columnSpacing;
            RowSpacingTwips = rowSpacing;
            ItemWidthTwips = itemWidth;
            ItemHeightTwips = itemHeight;
        }

        internal (int Width, int Height) Measure(AccessDesignerNode detail, int reportWidth, AccessReportPageSettings settings, int capacity) {
            int width = ItemWidthTwips ?? reportWidth;
            int height = ItemHeightTwips ?? detail.HeightTwips!.Value;
            long across = (long)Count * width + (long)(Count - 1) * ColumnSpacingTwips;
            if (across > settings.WidthTwips - settings.LeftMarginTwips - settings.RightMarginTwips || height > capacity ||
                detail.Children.Any(c => c.LeftTwips + c.WidthTwips > width || c.LayoutTop + c.HeightTwips > height))
                throw new ArgumentException("All columns must fit the page and each control must fit its cell.", nameof(settings));
            return (width, height);
        }

        /// <summary>Number of cells across the page.</summary>
        public int Count { get; }
        /// <summary>Record flow across the grid.</summary>
        public AccessReportColumnOrder Order { get; }
        internal int ColumnSpacingTwips { get; }
        internal int RowSpacingTwips { get; }
        internal int? ItemWidthTwips { get; }
        internal int? ItemHeightTwips { get; }
        /// <summary>Horizontal gap between columns.</summary>
        public OfficeLength ColumnSpacing => AccessTwips.Length(ColumnSpacingTwips);
        /// <summary>Vertical gap between rows.</summary>
        public OfficeLength RowSpacing => AccessTwips.Length(RowSpacingTwips);
        /// <summary>Cell width, or null for the report width.</summary>
        public OfficeLength? ItemWidth => AccessTwips.Length(ItemWidthTwips);
        /// <summary>Cell height, or null for the Detail height.</summary>
        public OfficeLength? ItemHeight => AccessTwips.Length(ItemHeightTwips);
    }
}
