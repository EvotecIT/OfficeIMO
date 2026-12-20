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
        ChevronProcess,
        VerticalProcess,
        HorizontalList
    }
}
