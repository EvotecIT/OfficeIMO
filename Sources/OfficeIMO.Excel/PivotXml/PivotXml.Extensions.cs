using static OfficeIMO.Excel.PivotXml.Element;

namespace OfficeIMO.Excel.PivotXml;

internal sealed class BoundsTimelineRange : Element {
    public BoundsTimelineRange() : base(Excel2013 + "bounds") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "startDate", "endDate" };
    internal DateTime? StartDate { get => ReadDateTime("startDate"); set => Set("startDate", value); }
    internal DateTime? EndDate { get => ReadDateTime("endDate"); set => Set("endDate", value); }
}

internal sealed class PivotCacheDefinition2010 : Element {
    public PivotCacheDefinition2010() : base(Excel2010 + "pivotCacheDefinition") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "slicerData", "pivotCacheId", "supportSubqueryNonVisual", "supportSubqueryCalcMem", "supportAddCalcMems" };
    internal bool? SlicerData { get => ReadBool("slicerData"); set => Set("slicerData", value); }
    internal uint? PivotCacheId { get => ReadUint("pivotCacheId"); set => Set("pivotCacheId", value); }
}

internal sealed class PivotField2010 : Element {
    public PivotField2010() : base(Excel2010 + "pivotField") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "fillDownLabels", "ignore" };
    internal bool? FillDownLabels { get => ReadBool("fillDownLabels"); set => Set("fillDownLabels", value); }
}

internal sealed class PivotFilter2013 : Element {
    public PivotFilter2013() : base(Excel2013 + "pivotFilter") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "useWholeDay" };
    internal bool? UseWholeDay { get => ReadBool("useWholeDay"); set => Set("useWholeDay", value); }
}

internal sealed class PivotTableDefinition2010 : Element {
    public PivotTableDefinition2010() : base(Excel2010 + "pivotTableDefinition") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "fillDownLabelsDefault", "visualTotalsForSets", "calculatedMembersInFilters", "altText", "altTextSummary", "enableEdit", "autoApply", "allocationMethod", "weightExpression", "hideValuesRow" };
    internal bool? FillDownLabelsDefault { get => ReadBool("fillDownLabelsDefault"); set => Set("fillDownLabelsDefault", value); }
}

internal sealed class SelectionTimelineRange : Element {
    public SelectionTimelineRange() : base(Excel2013 + "selection") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "startDate", "endDate" };
    internal DateTime? StartDate { get => ReadDateTime("startDate"); set => Set("startDate", value); }
    internal DateTime? EndDate { get => ReadDateTime("endDate"); set => Set("endDate", value); }
}

internal sealed class Slicer : Element {
    public Slicer() : base(Excel2010 + "slicer") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "name", "cache", "caption", "startItem", "columnCount", "showCaption", "level", "style", "lockedPosition", "rowHeight" };
    internal string? Name { get => Text("name"); set => Set("name", value); }
    internal string? Cache { get => Text("cache"); set => Set("cache", value); }
    internal string? Caption { get => Text("caption"); set => Set("caption", value); }
    internal uint? ColumnCount { get => ReadUint("columnCount"); set => Set("columnCount", value); }
    internal bool? ShowCaption { get => ReadBool("showCaption"); set => Set("showCaption", value); }
    internal string? Style { get => Text("style"); set => Set("style", value); }
    internal bool? LockedPosition { get => ReadBool("lockedPosition"); set => Set("lockedPosition", value); }
    internal uint? RowHeight { get => ReadUint("rowHeight"); set => Set("rowHeight", value); }
}

internal static class SlicerCacheCrossFilterValues {
    internal const string ShowItemsWithDataAtTop = "showItemsWithDataAtTop";
}

internal sealed class SlicerCacheData : Element {
    public SlicerCacheData() : base(Excel2010 + "data") { }
    internal SlicerCacheData(params Element[] children) : this() => Append(children);
}

internal sealed class SlicerCacheDefinition : Element {
    public SlicerCacheDefinition() : base(Excel2010 + "slicerCacheDefinition") { }
    internal SlicerCacheDefinition(params Element[] children) : this() => Append(children);
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "name", "sourceName" };
    internal override string[] ChildOrder => ChildNames;
    private static readonly string[] ChildNames = { "pivotTables", "data", "extLst" };
    internal string? Name { get => Text("name"); set => Set("name", value); }
    internal string? SourceName { get => Text("sourceName"); set => Set("sourceName", value); }
    internal SlicerCachePivotTables? SlicerCachePivotTables { get => GetFirstChild<SlicerCachePivotTables>(); set => SetChild(value); }
}

internal sealed class SlicerCachePivotTable : Element {
    public SlicerCachePivotTable() : base(Excel2010 + "pivotTable") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "tabId", "name" };
    internal uint? TabId { get => ReadUint("tabId"); set => Set("tabId", value); }
    internal string? Name { get => Text("name"); set => Set("name", value); }
}

internal sealed class SlicerCachePivotTables : Element {
    public SlicerCachePivotTables() : base(Excel2010 + "pivotTables") { }
    internal SlicerCachePivotTables(params Element[] children) : this() => Append(children);
}

internal sealed class Slicers : Element {
    public Slicers() : base(Excel2010 + "slicers") { }
}

internal sealed class TabularSlicerCache : Element {
    public TabularSlicerCache() : base(Excel2010 + "tabular") { }
    internal TabularSlicerCache(params Element[] children) : this() => Append(children);
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "pivotCacheId", "sortOrder", "customListSort", "showMissing", "crossFilter" };
    internal uint? PivotCacheId { get => ReadUint("pivotCacheId"); set => Set("pivotCacheId", value); }
    internal string? SortOrder { get => Text("sortOrder"); set => Set("sortOrder", value); }
    internal string? CrossFilter { get => Text("crossFilter"); set => Set("crossFilter", value); }
}

internal sealed class TabularSlicerCacheItem : Element {
    public TabularSlicerCacheItem() : base(Excel2010 + "i") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "x", "s", "nd" };
    internal uint? Atom { get => ReadUint("x"); set => Set("x", value); }
    internal bool? IsSelected { get => ReadBool("s"); set => Set("s", value); }
}

internal sealed class TabularSlicerCacheItems : Element {
    public TabularSlicerCacheItems() : base(Excel2010 + "items") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "count" };
    internal uint? Count { get => ReadUint("count"); set => Set("count", value); }
}

internal static class TabularSlicerCacheSortOrderValues {
    internal const string Ascending = "ascending";
}

internal sealed class Timeline : Element {
    public Timeline() : base(Excel2013 + "timeline") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "name", "cache", "caption", "showHeader", "showSelectionLabel", "showTimeLevel", "showHorizontalScrollbar", "level", "selectionLevel", "scrollPosition", "style" };
    internal string? Name { get => Text("name"); set => Set("name", value); }
    internal string? Cache { get => Text("cache"); set => Set("cache", value); }
    internal string? Caption { get => Text("caption"); set => Set("caption", value); }
    internal bool? ShowHeader { get => ReadBool("showHeader"); set => Set("showHeader", value); }
    internal bool? ShowSelectionLabel { get => ReadBool("showSelectionLabel"); set => Set("showSelectionLabel", value); }
    internal bool? ShowTimeLevel { get => ReadBool("showTimeLevel"); set => Set("showTimeLevel", value); }
    internal bool? ShowHorizontalScrollbar { get => ReadBool("showHorizontalScrollbar"); set => Set("showHorizontalScrollbar", value); }
    internal uint? Level { get => ReadUint("level"); set => Set("level", value); }
    internal uint? SelectionLevel { get => ReadUint("selectionLevel"); set => Set("selectionLevel", value); }
    internal string? Style { get => Text("style"); set => Set("style", value); }
}

internal sealed class TimelineCacheDefinition : Element {
    public TimelineCacheDefinition() : base(Excel2013 + "timelineCacheDefinition") { }
    internal TimelineCacheDefinition(params Element[] children) : this() => Append(children);
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "name", "sourceName" };
    internal override string[] ChildOrder => ChildNames;
    private static readonly string[] ChildNames = { "pivotTables", "state" };
    internal string? Name { get => Text("name"); set => Set("name", value); }
    internal string? SourceName { get => Text("sourceName"); set => Set("sourceName", value); }
    internal TimelineCachePivotTables? TimelineCachePivotTables { get => GetFirstChild<TimelineCachePivotTables>(); set => SetChild(value); }
}

internal sealed class TimelineCachePivotTable : Element {
    public TimelineCachePivotTable() : base(Excel2013 + "pivotTable") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "tabId", "name" };
    internal uint? TabId { get => ReadUint("tabId"); set => Set("tabId", value); }
    internal string? Name { get => Text("name"); set => Set("name", value); }
}

internal sealed class TimelineCachePivotTables : Element {
    public TimelineCachePivotTables() : base(Excel2013 + "pivotTables") { }
    internal TimelineCachePivotTables(params Element[] children) : this() => Append(children);
}

internal sealed class TimelinePivotCacheDefinition : Element {
    public TimelinePivotCacheDefinition() : base(Excel2013 + "timelinePivotCacheDefinition") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "timelineData" };
    internal bool? TimelineData { get => ReadBool("timelineData"); set => Set("timelineData", value); }
}

internal sealed class Timelines : Element {
    public Timelines() : base(Excel2013 + "timelines") { }
}

internal sealed class TimelineState : Element {
    public TimelineState() : base(Excel2013 + "state") { }
    internal TimelineState(params Element[] children) : this() => Append(children);
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "singleRangeFilterState", "minimalRefreshVersion", "lastRefreshVersion", "pivotCacheId", "filterType", "filterId", "filterTabId", "filterPivotName" };
    internal override string[] ChildOrder => ChildNames;
    private static readonly string[] ChildNames = { "selection", "bounds" };
    internal bool? SingleRangeFilterState { get => ReadBool("singleRangeFilterState"); set => Set("singleRangeFilterState", value); }
    internal uint? MinimalRefreshVersion { get => ReadUint("minimalRefreshVersion"); set => Set("minimalRefreshVersion", value); }
    internal uint? LastRefreshVersion { get => ReadUint("lastRefreshVersion"); set => Set("lastRefreshVersion", value); }
    internal uint? PivotCacheId { get => ReadUint("pivotCacheId"); set => Set("pivotCacheId", value); }
    internal string? FilterType { get => Text("filterType"); set => Set("filterType", value); }
}
