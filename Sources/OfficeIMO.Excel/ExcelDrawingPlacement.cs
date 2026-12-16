namespace OfficeIMO.Excel {
    /// <summary>
    /// Describes how a two-cell anchored worksheet drawing reacts when rows or columns move or resize.
    /// </summary>
    public enum ExcelDrawingPlacement {
        /// <summary>The drawing moves and resizes with the cells between its start and end markers.</summary>
        MoveAndSize,
        /// <summary>The drawing moves with cells but keeps its current size.</summary>
        MoveOnly,
        /// <summary>The drawing keeps its absolute visual position relative to the worksheet drawing canvas.</summary>
        FreeFloating
    }
}
