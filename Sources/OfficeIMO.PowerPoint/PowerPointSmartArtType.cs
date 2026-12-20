namespace OfficeIMO.PowerPoint {
    /// <summary>
    ///     SmartArt layouts supported by OfficeIMO.PowerPoint.
    /// </summary>
    internal enum PowerPointSmartArtType {
        /// <summary>
        ///     A basic process/list SmartArt diagram.
        /// </summary>
        BasicProcess,
        /// <summary>
        ///     A hierarchy-oriented SmartArt diagram.
        /// </summary>
        BasicHierarchy,
        /// <summary>
        ///     A cycle-oriented SmartArt diagram.
        /// </summary>
        BasicCycle,
        /// <summary>
        ///     A vertically ordered list diagram.
        /// </summary>
        BasicList,
        /// <summary>
        ///     A balanced row-and-column matrix diagram.
        /// </summary>
        BasicMatrix,
        /// <summary>
        ///     A stacked pyramid diagram ordered from apex to base.
        /// </summary>
        BasicPyramid,
        /// <summary>
        ///     A central concept with surrounding related nodes.
        /// </summary>
        BasicRelationship,
        /// <summary>Use chevrons to show successive steps or handoffs.</summary>
        ChevronProcess,
        /// <summary>Stack steps vertically when the slide has a narrow column.</summary>
        VerticalProcess,
        /// <summary>Place peer items side by side without implying a sequence.</summary>
        HorizontalList
    }
}
