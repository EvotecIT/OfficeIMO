using static OfficeIMO.Excel.PivotXml.Element;

namespace OfficeIMO.Excel.PivotXml;

internal sealed class AutoFilter : Element {
    public AutoFilter() : base(Main + "autoFilter") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "ref" };
    internal string? Reference { get => Text("ref"); set => Set("ref", value); }
}

internal sealed class ColumnFields : Element {
    public ColumnFields() : base(Main + "colFields") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "count" };
    internal uint? Count { get => ReadUint("count"); set => Set("count", value); }
}

internal sealed class ColumnItems : Element {
    public ColumnItems() : base(Main + "colItems") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "count" };
    internal uint? Count { get => ReadUint("count"); set => Set("count", value); }
}

internal sealed class CustomFilter : Element {
    public CustomFilter() : base(Main + "customFilter") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "operator", "val" };
    internal string? Operator { get => Text("operator"); set => Set("operator", value); }
    internal string? Val { get => Text("val"); set => Set("val", value); }
}

internal sealed class CustomFilters : Element {
    public CustomFilters() : base(Main + "customFilters") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "and" };
    internal bool? And { get => ReadBool("and"); set => Set("and", value); }
}

internal sealed class DataField : Element {
    public DataField() : base(Main + "dataField") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "name", "fld", "subtotal", "showDataAs", "baseField", "baseItem", "numFmtId" };
    internal string? Name { get => Text("name"); set => Set("name", value); }
    internal uint? Field { get => ReadUint("fld"); set => Set("fld", value); }
    internal string? Subtotal { get => Text("subtotal"); set => Set("subtotal", value); }
    internal string? ShowDataAs { get => Text("showDataAs"); set => Set("showDataAs", value); }
    internal int? BaseField { get => ReadInt("baseField"); set => Set("baseField", value); }
    internal uint? BaseItem { get => ReadUint("baseItem"); set => Set("baseItem", value); }
    internal uint? NumberFormatId { get => ReadUint("numFmtId"); set => Set("numFmtId", value); }
}

internal sealed class DataFields : Element {
    public DataFields() : base(Main + "dataFields") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "count" };
    internal uint? Count { get => ReadUint("count"); set => Set("count", value); }
}

internal sealed class DynamicFilter : Element {
    public DynamicFilter() : base(Main + "dynamicFilter") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "type", "val", "maxVal", "valIso", "maxValIso" };
    internal string? Type { get => Text("type"); set => Set("type", value); }
    internal double? Val { get => ReadDouble("val"); set => Set("val", value); }
    internal double? MaxVal { get => ReadDouble("maxVal"); set => Set("maxVal", value); }
}

internal sealed class Field : Element {
    public Field() : base(Main + "field") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "x" };
    internal int? Index { get => ReadInt("x"); set => Set("x", value); }
}

internal sealed class FieldItem : Element {
    public FieldItem() : base(Main + "x") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "v" };
    internal uint? Val { get => ReadUint("v"); set => Set("v", value); }
}

internal sealed class Filter : Element {
    public Filter() : base(Main + "filter") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "val" };
    internal string? Val { get => Text("val"); set => Set("val", value); }
}

internal sealed class FilterColumn : Element {
    public FilterColumn() : base(Main + "filterColumn") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "colId", "hiddenButton", "showButton" };
    internal override string[] ChildOrder => ChildNames;
    private static readonly string[] ChildNames = { "filters", "top10", "customFilters", "dynamicFilter" };
    internal uint? ColumnId { get => ReadUint("colId"); set => Set("colId", value); }
}

internal sealed class Filters : Element {
    public Filters() : base(Main + "filters") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "blank", "calendarType" };
}

internal sealed class Item : Element {
    public Item() : base(Main + "item") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "n", "t", "h", "s", "sd", "f", "m", "c", "x", "d", "e" };
    internal string? ItemType { get => Text("t"); set => Set("t", value); }
    internal bool? Hidden { get => ReadBool("h"); set => Set("h", value); }
    internal uint? Index { get => ReadUint("x"); set => Set("x", value); }
}

internal sealed class Items : Element {
    public Items() : base(Main + "items") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "count" };
    internal uint? Count { get => ReadUint("count"); set => Set("count", value); }
}

internal sealed class Location : Element {
    public Location() : base(Main + "location") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "ref", "firstHeaderRow", "firstDataRow", "firstDataCol", "rowPageCount", "colPageCount" };
    internal string? Reference { get => Text("ref"); set => Set("ref", value); }
    internal uint? FirstHeaderRow { get => ReadUint("firstHeaderRow"); set => Set("firstHeaderRow", value); }
    internal uint? FirstDataRow { get => ReadUint("firstDataRow"); set => Set("firstDataRow", value); }
    internal uint? FirstDataColumn { get => ReadUint("firstDataCol"); set => Set("firstDataCol", value); }
    internal uint? RowPageCount { get => ReadUint("rowPageCount"); set => Set("rowPageCount", value); }
    internal uint? ColumnPageCount { get => ReadUint("colPageCount"); set => Set("colPageCount", value); }
}

internal sealed class MemberPropertyIndex : Element {
    public MemberPropertyIndex() : base(Main + "x") { }
    internal int? Val { get => ReadInt("v"); set => Set("v", value); }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "v" };
}

internal sealed class PageField : Element {
    public PageField() : base(Main + "pageField") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "fld", "item", "hier", "name", "cap" };
    internal int? Field { get => ReadInt("fld"); set => Set("fld", value); }
    internal uint? Item { get => ReadUint("item"); set => Set("item", value); }
}

internal sealed class PageFields : Element {
    public PageFields() : base(Main + "pageFields") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "count" };
    internal uint? Count { get => ReadUint("count"); set => Set("count", value); }
}

internal sealed class PivotField : Element {
    public PivotField() : base(Main + "pivotField") { }
    internal override string[] ChildOrder => ChildNames;
    private static readonly string[] ChildNames = { "items", "autoSortScope", "extLst" };
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "name", "axis", "dataField", "subtotalCaption", "showDropDowns", "hiddenLevel", "uniqueMemberProperty", "compact", "allDrilled", "numFmtId", "outline", "subtotalTop", "dragToRow", "dragToCol", "multipleItemSelectionAllowed", "dragToPage", "dragToData", "dragOff", "showAll", "insertBlankRow", "serverField", "insertPageBreak", "autoShow", "topAutoShow", "hideNewItems", "measureFilter", "includeNewItemsInFilter", "itemPageCount", "sortType", "dataSourceSort", "nonAutoSortDefault", "rankBy", "defaultSubtotal", "sumSubtotal", "countASubtotal", "avgSubtotal", "maxSubtotal", "minSubtotal", "productSubtotal", "countSubtotal", "stdDevSubtotal", "stdDevPSubtotal", "varSubtotal", "varPSubtotal", "showPropCell", "showPropTip", "showPropAsCaption", "defaultAttributeDrillState" };
    internal string? Axis { get => Text("axis"); set => Set("axis", value); }
    internal bool? DataField { get => ReadBool("dataField"); set => Set("dataField", value); }
    internal string? SubtotalCaption { get => Text("subtotalCaption"); set => Set("subtotalCaption", value); }
    internal bool? ShowDropDowns { get => ReadBool("showDropDowns"); set => Set("showDropDowns", value); }
    internal bool? Compact { get => ReadBool("compact"); set => Set("compact", value); }
    internal uint? NumberFormatId { get => ReadUint("numFmtId"); set => Set("numFmtId", value); }
    internal bool? Outline { get => ReadBool("outline"); set => Set("outline", value); }
    internal bool? SubtotalTop { get => ReadBool("subtotalTop"); set => Set("subtotalTop", value); }
    internal bool? MultipleItemSelectionAllowed { get => ReadBool("multipleItemSelectionAllowed"); set => Set("multipleItemSelectionAllowed", value); }
    internal bool? ShowAll { get => ReadBool("showAll"); set => Set("showAll", value); }
    internal bool? InsertBlankRow { get => ReadBool("insertBlankRow"); set => Set("insertBlankRow", value); }
    internal bool? InsertPageBreak { get => ReadBool("insertPageBreak"); set => Set("insertPageBreak", value); }
    internal bool? MeasureFilter { get => ReadBool("measureFilter"); set => Set("measureFilter", value); }
    internal bool? IncludeNewItemsInFilter { get => ReadBool("includeNewItemsInFilter"); set => Set("includeNewItemsInFilter", value); }
    internal string? SortType { get => Text("sortType"); set => Set("sortType", value); }
    internal bool? DefaultSubtotal { get => ReadBool("defaultSubtotal"); set => Set("defaultSubtotal", value); }
    internal bool? SumSubtotal { get => ReadBool("sumSubtotal"); set => Set("sumSubtotal", value); }
    internal bool? CountASubtotal { get => ReadBool("countASubtotal"); set => Set("countASubtotal", value); }
    internal bool? AverageSubTotal { get => ReadBool("avgSubtotal"); set => Set("avgSubtotal", value); }
    internal bool? MaxSubtotal { get => ReadBool("maxSubtotal"); set => Set("maxSubtotal", value); }
    internal bool? MinSubtotal { get => ReadBool("minSubtotal"); set => Set("minSubtotal", value); }
    internal bool? ApplyProductInSubtotal { get => ReadBool("productSubtotal"); set => Set("productSubtotal", value); }
    internal bool? CountSubtotal { get => ReadBool("countSubtotal"); set => Set("countSubtotal", value); }
    internal bool? ApplyStandardDeviationInSubtotal { get => ReadBool("stdDevSubtotal"); set => Set("stdDevSubtotal", value); }
    internal bool? ApplyStandardDeviationPInSubtotal { get => ReadBool("stdDevPSubtotal"); set => Set("stdDevPSubtotal", value); }
    internal bool? ApplyVarianceInSubtotal { get => ReadBool("varSubtotal"); set => Set("varSubtotal", value); }
    internal bool? ApplyVariancePInSubtotal { get => ReadBool("varPSubtotal"); set => Set("varPSubtotal", value); }
    internal Items? Items { get => GetFirstChild<Items>(); set => SetChild(value); }
}

internal sealed class PivotFields : Element {
    public PivotFields() : base(Main + "pivotFields") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "count" };
    internal uint? Count { get => ReadUint("count"); set => Set("count", value); }
}

internal sealed class PivotFilter : Element {
    public PivotFilter() : base(Main + "filter") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "fld", "mpFld", "type", "evalOrder", "id", "iMeasureHier", "iMeasureFld", "name", "description", "stringValue1", "stringValue2" };
    internal override string[] ChildOrder => ChildNames;
    private static readonly string[] ChildNames = { "autoFilter", "extLst" };
    internal uint? Field { get => ReadUint("fld"); set => Set("fld", value); }
    internal string? Type { get => Text("type"); set => Set("type", value); }
    internal int? EvaluationOrder { get => ReadInt("evalOrder"); set => Set("evalOrder", value); }
    internal uint? Id { get => ReadUint("id"); set => Set("id", value); }
    internal uint? MeasureField { get => ReadUint("iMeasureFld"); set => Set("iMeasureFld", value); }
    internal string? Name { get => Text("name"); set => Set("name", value); }
    internal string? Description { get => Text("description"); set => Set("description", value); }
    internal string? StringValue1 { get => Text("stringValue1"); set => Set("stringValue1", value); }
    internal string? StringValue2 { get => Text("stringValue2"); set => Set("stringValue2", value); }
    internal AutoFilter? AutoFilter { get => GetFirstChild<AutoFilter>(); set => SetChild(value); }
}

internal sealed class PivotFilterExtension : Element {
    public PivotFilterExtension() : base(Main + "ext") { }
    internal PivotFilterExtension(params Element[] children) : this() => Append(children);
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "uri" };
    internal string? Uri { get => Text("uri"); set => Set("uri", value); }
}

internal sealed class PivotFilterExtensionList : Element {
    public PivotFilterExtensionList() : base(Main + "extLst") { }
    internal PivotFilterExtensionList(params Element[] children) : this() => Append(children);
}

internal sealed class PivotFilters : Element {
    public PivotFilters() : base(Main + "filters") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "count" };
    internal uint? Count { get => ReadUint("count"); set => Set("count", value); }
}

internal sealed class PivotTableDefinition : Element {
    public PivotTableDefinition() : base(Main + "pivotTableDefinition") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "name", "cacheId", "dataOnRows", "dataPosition", "autoFormatId", "applyNumberFormats", "applyBorderFormats", "applyFontFormats", "applyPatternFormats", "applyAlignmentFormats", "applyWidthHeightFormats", "dataCaption", "grandTotalCaption", "errorCaption", "showError", "missingCaption", "showMissing", "pageStyle", "pivotTableStyle", "vacatedStyle", "tag", "updatedVersion", "minRefreshableVersion", "asteriskTotals", "showItems", "editData", "disableFieldList", "showCalcMbrs", "visualTotals", "showMultipleLabel", "showDataDropDown", "showDrill", "printDrill", "showMemberPropertyTips", "showDataTips", "enableWizard", "enableDrill", "enableFieldProperties", "preserveFormatting", "useAutoFormatting", "pageWrap", "pageOverThenDown", "subtotalHiddenItems", "rowGrandTotals", "colGrandTotals", "fieldPrintTitles", "itemPrintTitles", "mergeItem", "showDropZones", "createdVersion", "indent", "showEmptyRow", "showEmptyCol", "showHeaders", "compact", "outline", "outlineData", "compactData", "published", "gridDropZones", "immersive", "multipleFieldFilters", "chartFormat", "rowHeaderCaption", "colHeaderCaption", "fieldListSortAscending", "mdxSubqueries", "customListSort" };
    internal override string[] ChildOrder => ChildNames;
    private static readonly string[] ChildNames = {
        "location", "pivotFields", "rowFields", "rowItems", "colFields", "colItems", "pageFields", "dataFields",
        "formats", "conditionalFormats", "chartFormats", "pivotHierarchies", "pivotTableStyleInfo", "filters",
        "rowHierarchiesUsage", "colHierarchiesUsage", "extLst"
    };
    internal string? Name { get => Text("name"); set => Set("name", value); }
    internal uint? CacheId { get => ReadUint("cacheId"); set => Set("cacheId", value); }
    internal bool? DataOnRows { get => ReadBool("dataOnRows"); set => Set("dataOnRows", value); }
    internal bool? ApplyNumberFormats { get => ReadBool("applyNumberFormats"); set => Set("applyNumberFormats", value); }
    internal bool? ApplyBorderFormats { get => ReadBool("applyBorderFormats"); set => Set("applyBorderFormats", value); }
    internal bool? ApplyPatternFormats { get => ReadBool("applyPatternFormats"); set => Set("applyPatternFormats", value); }
    internal bool? ApplyAlignmentFormats { get => ReadBool("applyAlignmentFormats"); set => Set("applyAlignmentFormats", value); }
    internal bool? ApplyWidthHeightFormats { get => ReadBool("applyWidthHeightFormats"); set => Set("applyWidthHeightFormats", value); }
    internal string? DataCaption { get => Text("dataCaption"); set => Set("dataCaption", value); }
    internal string? GrandTotalCaption { get => Text("grandTotalCaption"); set => Set("grandTotalCaption", value); }
    internal string? ErrorCaption { get => Text("errorCaption"); set => Set("errorCaption", value); }
    internal string? MissingCaption { get => Text("missingCaption"); set => Set("missingCaption", value); }
    internal uint? CreatedVersion { get => ReadUint("createdVersion"); set => Set("createdVersion", value); }
    internal uint? UpdatedVersion { get => ReadUint("updatedVersion"); set => Set("updatedVersion", value); }
    internal uint? MinRefreshableVersion { get => ReadUint("minRefreshableVersion"); set => Set("minRefreshableVersion", value); }
    internal PivotTableStyleInfo? StyleInfo { get => GetFirstChild<PivotTableStyleInfo>(); set => SetChild(value); }
    internal bool? ShowDataDropDown { get => ReadBool("showDataDropDown"); set => Set("showDataDropDown", value); }
    internal bool? ShowDrill { get => ReadBool("showDrill"); set => Set("showDrill", value); }
    internal bool? ShowMemberPropertyTips { get => ReadBool("showMemberPropertyTips"); set => Set("showMemberPropertyTips", value); }
    internal bool? ShowDataTips { get => ReadBool("showDataTips"); set => Set("showDataTips", value); }
    internal bool? EnableDrill { get => ReadBool("enableDrill"); set => Set("enableDrill", value); }
    internal bool? PreserveFormatting { get => ReadBool("preserveFormatting"); set => Set("preserveFormatting", value); }
    internal bool? UseAutoFormatting { get => ReadBool("useAutoFormatting"); set => Set("useAutoFormatting", value); }
    internal bool? RowGrandTotals { get => ReadBool("rowGrandTotals"); set => Set("rowGrandTotals", value); }
    internal bool? ColumnGrandTotals { get => ReadBool("colGrandTotals"); set => Set("colGrandTotals", value); }
    internal bool? ShowDropZones { get => ReadBool("showDropZones"); set => Set("showDropZones", value); }
    internal bool? ShowEmptyRow { get => ReadBool("showEmptyRow"); set => Set("showEmptyRow", value); }
    internal bool? ShowEmptyColumn { get => ReadBool("showEmptyCol"); set => Set("showEmptyCol", value); }
    internal bool? ShowHeaders { get => ReadBool("showHeaders"); set => Set("showHeaders", value); }
    internal bool? Compact { get => ReadBool("compact"); set => Set("compact", value); }
    internal bool? Outline { get => ReadBool("outline"); set => Set("outline", value); }
    internal bool? OutlineData { get => ReadBool("outlineData"); set => Set("outlineData", value); }
    internal bool? CompactData { get => ReadBool("compactData"); set => Set("compactData", value); }
    internal bool? MultipleFieldFilters { get => ReadBool("multipleFieldFilters"); set => Set("multipleFieldFilters", value); }
    internal string? RowHeaderCaption { get => Text("rowHeaderCaption"); set => Set("rowHeaderCaption", value); }
    internal string? ColumnHeaderCaption { get => Text("colHeaderCaption"); set => Set("colHeaderCaption", value); }
    internal bool? FieldListSortAscending { get => ReadBool("fieldListSortAscending"); set => Set("fieldListSortAscending", value); }
    internal bool? CustomListSort { get => ReadBool("customListSort"); set => Set("customListSort", value); }
    internal Location? Location { get => GetFirstChild<Location>(); set => SetChild(value); }
    internal PivotFields? PivotFields { get => GetFirstChild<PivotFields>(); set => SetChild(value); }
    internal RowFields? RowFields { get => GetFirstChild<RowFields>(); set => SetChild(value); }
    internal RowItems? RowItems { get => GetFirstChild<RowItems>(); set => SetChild(value); }
    internal ColumnFields? ColumnFields { get => GetFirstChild<ColumnFields>(); set => SetChild(value); }
    internal ColumnItems? ColumnItems { get => GetFirstChild<ColumnItems>(); set => SetChild(value); }
    internal PageFields? PageFields { get => GetFirstChild<PageFields>(); set => SetChild(value); }
    internal DataFields? DataFields { get => GetFirstChild<DataFields>(); set => SetChild(value); }
    internal PivotFilters? PivotFilters { get => GetFirstChild<PivotFilters>(); set => SetChild(value); }
}

internal sealed class PivotTableStyleInfo : Element {
    public PivotTableStyleInfo() : base(Main + "pivotTableStyleInfo") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "name", "showRowHeaders", "showColHeaders", "showRowStripes", "showColStripes", "showLastColumn" };
    internal string? Name { get => Text("name"); set => Set("name", value); }
    internal bool? ShowRowHeaders { get => ReadBool("showRowHeaders"); set => Set("showRowHeaders", value); }
    internal bool? ShowColumnHeaders { get => ReadBool("showColHeaders"); set => Set("showColHeaders", value); }
    internal bool? ShowRowStripes { get => ReadBool("showRowStripes"); set => Set("showRowStripes", value); }
    internal bool? ShowColumnStripes { get => ReadBool("showColStripes"); set => Set("showColStripes", value); }
    internal bool? ShowLastColumn { get => ReadBool("showLastColumn"); set => Set("showLastColumn", value); }
}

internal sealed class RowFields : Element {
    public RowFields() : base(Main + "rowFields") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "count" };
    internal uint? Count { get => ReadUint("count"); set => Set("count", value); }
}

internal sealed class RowItem : Element {
    public RowItem() : base(Main + "i") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "t", "r", "i" };
    internal string? ItemType { get => Text("t"); set => Set("t", value); }
    internal uint? Index { get => ReadUint("i"); set => Set("i", value); }
}

internal sealed class RowItems : Element {
    public RowItems() : base(Main + "rowItems") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "count" };
    internal uint? Count { get => ReadUint("count"); set => Set("count", value); }
}

internal sealed class Top10 : Element {
    public Top10() : base(Main + "top10") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "top", "percent", "val", "filterVal" };
    internal bool? Top { get => ReadBool("top"); set => Set("top", value); }
    internal bool? Percent { get => ReadBool("percent"); set => Set("percent", value); }
    internal double? Val { get => ReadDouble("val"); set => Set("val", value); }
    internal double? FilterValue { get => ReadDouble("filterVal"); set => Set("filterVal", value); }
}
