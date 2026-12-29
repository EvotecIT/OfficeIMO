using System.Xml.Linq;
using static OfficeIMO.Excel.PivotXml.Element;

namespace OfficeIMO.Excel.PivotXml;

internal sealed class BooleanItem : Element {
    public BooleanItem() : base(Main + "b") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "v", "u", "f", "c", "cp" };
    internal bool? Val { get => ReadBool("v"); set => Set("v", value); }
}

internal sealed class CacheField : Element {
    public CacheField() : base(Main + "cacheField") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "name", "caption", "propertyName", "serverField", "uniqueList", "numFmtId", "formula", "sqlType", "hierarchy", "level", "databaseField", "mappingCount", "memberPropertyField" };
    internal override string[] ChildOrder => ChildNames;
    private static readonly string[] ChildNames = { "sharedItems", "fieldGroup", "mpMap", "extLst" };
    internal string? Name { get => Text("name"); set => Set("name", value); }
    internal string? Caption { get => Text("caption"); set => Set("caption", value); }
    internal uint? NumberFormatId { get => ReadUint("numFmtId"); set => Set("numFmtId", value); }
    internal string? Formula { get => Text("formula"); set => Set("formula", value); }
    internal bool? DatabaseField { get => ReadBool("databaseField"); set => Set("databaseField", value); }
    internal SharedItems? SharedItems { get => GetFirstChild<SharedItems>(); set => SetChild(value); }
    internal FieldGroup? FieldGroup { get => GetFirstChild<FieldGroup>(); set => SetChild(value); }
}

internal sealed class CacheFields : Element {
    public CacheFields() : base(Main + "cacheFields") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "count" };
    internal uint? Count { get => ReadUint("count"); set => Set("count", value); }
}

internal sealed class CacheSource : Element {
    public CacheSource() : base(Main + "cacheSource") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "type", "connectionId" };
    internal override string[] ChildOrder => ChildNames;
    private static readonly string[] ChildNames = { "worksheetSource", "consolidation", "extLst" };
    internal string? Type { get => Text("type"); set => Set("type", value); }
    internal uint? ConnectionId { get => ReadUint("connectionId"); set => Set("connectionId", value); }
    internal WorksheetSource? WorksheetSource { get => GetFirstChild<WorksheetSource>(); set => SetChild(value); }
    internal Consolidation? Consolidation { get => GetFirstChild<Consolidation>(); set => SetChild(value); }
}

internal sealed class Consolidation : Element {
    public Consolidation() : base(Main + "consolidation") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "autoPage" };
    internal RangeSets? RangeSets { get => GetFirstChild<RangeSets>(); set => SetChild(value); }
}

internal sealed class DateTimeItem : Element {
    public DateTimeItem() : base(Main + "d") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "v", "u", "f", "c", "cp" };
    internal DateTime? Val { get => ReadDateTime("v"); set => Set("v", value); }
}

internal sealed class DiscreteProperties : Element {
    public DiscreteProperties() : base(Main + "discretePr") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "count" };
    internal uint? Count { get => ReadUint("count"); set => Set("count", value); }
}

internal sealed class ErrorItem : Element {
    public ErrorItem() : base(Main + "e") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "v", "u", "f", "c", "cp", "in", "bc", "fc", "i", "un", "st", "b" };
    internal string? Val { get => Text("v"); set => Set("v", value); }
}

internal sealed class FieldGroup : Element {
    public FieldGroup() : base(Main + "fieldGroup") { }
    internal FieldGroup(params Element[] children) : this() => Append(children);
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "par", "base" };
    internal uint? ParentId { get => ReadUint("par"); set => Set("par", value); }
    internal uint? Base { get => ReadUint("base"); set => Set("base", value); }
}

internal sealed class GroupItems : Element {
    public GroupItems() : base(Main + "groupItems") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "count" };
    internal uint? Count { get => ReadUint("count"); set => Set("count", value); }
}

internal sealed class MissingItem : Element {
    public MissingItem() : base(Main + "m") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "u", "f", "c", "cp", "in", "bc", "fc", "i", "un", "st", "b" };
}

internal sealed class NumberItem : Element {
    public NumberItem() : base(Main + "n") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "v", "u", "f", "c", "cp", "in", "bc", "fc", "i", "un", "st", "b" };
    internal double? Val { get => ReadDouble("v"); set => Set("v", value); }
}

internal sealed class PivotCacheDefinition : Element {
    public PivotCacheDefinition() : base(Main + "pivotCacheDefinition") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "id", "invalid", "saveData", "refreshOnLoad", "optimizeMemory", "enableRefresh", "refreshedBy", "refreshedDateIso", "refreshedDate", "backgroundQuery", "missingItemsLimit", "createdVersion", "refreshedVersion", "minRefreshableVersion", "recordCount", "upgradeOnRefresh", "tupleCache", "supportSubquery", "supportAdvancedDrill" };
    internal override string[] ChildOrder => ChildNames;
    private static readonly string[] ChildNames = {
        "cacheSource", "cacheFields", "cacheHierarchies", "kpis", "tupleCache", "calculatedItems",
        "calculatedMembers", "dimensions", "measureGroups", "maps", "extLst"
    };
    internal string? Id { get => Text(XName.Get("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")); set => Set(XName.Get("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"), value); }
    internal bool? SaveData { get => ReadBool("saveData"); set => Set("saveData", value); }
    internal bool? RefreshOnLoad { get => ReadBool("refreshOnLoad"); set => Set("refreshOnLoad", value); }
    internal uint? CreatedVersion { get => ReadUint("createdVersion"); set => Set("createdVersion", value); }
    internal uint? RefreshedVersion { get => ReadUint("refreshedVersion"); set => Set("refreshedVersion", value); }
    internal uint? MinRefreshableVersion { get => ReadUint("minRefreshableVersion"); set => Set("minRefreshableVersion", value); }
    internal uint? RecordCount { get => ReadUint("recordCount"); set => Set("recordCount", value); }
    internal CacheSource? CacheSource { get => GetFirstChild<CacheSource>(); set => SetChild(value); }
    internal CacheFields? CacheFields { get => GetFirstChild<CacheFields>(); set => SetChild(value); }
    internal PivotCacheDefinitionExtensionList? PivotCacheDefinitionExtensionList { get => GetFirstChild<PivotCacheDefinitionExtensionList>(); set => SetChild(value); }
}

internal sealed class PivotCacheDefinitionExtension : Element {
    public PivotCacheDefinitionExtension() : base(Main + "ext") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "uri" };
    internal string? Uri { get => Text("uri"); set => Set("uri", value); }
}

internal sealed class PivotCacheDefinitionExtensionList : Element {
    public PivotCacheDefinitionExtensionList() : base(Main + "extLst") { }
}

internal sealed class PivotCacheRecord : Element {
    public PivotCacheRecord() : base(Main + "r") { }
}

internal sealed class PivotCacheRecords : Element {
    /// <summary>Carries forward record-level extensions when the refresh replaces the source records.</summary>
    internal PivotCacheRecords PreserveExtensionPayload(PivotCacheRecords? previous) {
        if (previous == null) return this;
        XElement original = previous.Node;
        var payload = original.Nodes().Where(node => node is XElement child
            ? child.Name != Main + "r"
            : node is XComment or XProcessingInstruction).ToArray();
        var attributes = original.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration && attribute.Name != "count").ToArray();
        if (payload.Length == 0 && attributes.All(attribute => attribute.Name.Namespace == Compatibility)) return this;
        foreach (XAttribute attribute in original.Attributes().Where(attribute => attribute.IsNamespaceDeclaration).Concat(attributes))
            Node.SetAttributeValue(attribute.Name, attribute.Value);
        foreach (XNode node in payload) {
            Node.Add(node);
            if (Node.LastNode is XElement wrapper) RemoveWrappedRecords(wrapper);
        }
        return this;
    }

    // Cached rows can occur in either compatibility branch. Preserve the branch markup, but clear its
    // stale rows before the replacement adds one unconditional set of records for all target versions.
    private static void RemoveWrappedRecords(XElement wrapper) {
        var pending = new Stack<XElement>();
        XName alternate = Compatibility + "AlternateContent";
        XName choice = Compatibility + "Choice";
        XName fallback = Compatibility + "Fallback";
        XName record = Main + "r";
        AddContexts(wrapper);
        while (pending.Count > 0) {
            foreach (XElement child in pending.Pop().Elements().ToArray()) {
                if (child.Name == record) child.Remove();
                else AddContexts(child);
            }
        }

        void AddContexts(XElement node) {
            if (node.Name == alternate) {
                foreach (XElement branch in node.Elements().Where(child => child.Name == choice || child.Name == fallback))
                    pending.Push(branch);
            } else if (IsProcessContentWrapper(node)) {
                pending.Push(node);
            }
        }
    }

    public PivotCacheRecords() : base(Main + "pivotCacheRecords") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "count" };
    internal uint? Count { get => ReadUint("count"); set => Set("count", value); }
}

internal sealed class RangeProperties : Element {
    public RangeProperties() : base(Main + "rangePr") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "autoStart", "autoEnd", "groupBy", "startNum", "endNum", "startDate", "endDate", "groupInterval" };
    internal bool? AutoStart { get => ReadBool("autoStart"); set => Set("autoStart", value); }
    internal bool? AutoEnd { get => ReadBool("autoEnd"); set => Set("autoEnd", value); }
    internal string? GroupBy { get => Text("groupBy"); set => Set("groupBy", value); }
    internal double? StartNumber { get => ReadDouble("startNum"); set => Set("startNum", value); }
    internal double? EndNum { get => ReadDouble("endNum"); set => Set("endNum", value); }
    internal DateTime? StartDate { get => ReadDateTime("startDate"); set => Set("startDate", value); }
    internal DateTime? EndDate { get => ReadDateTime("endDate"); set => Set("endDate", value); }
    internal double? GroupInterval { get => ReadDouble("groupInterval"); set => Set("groupInterval", value); }
}

internal sealed class RangeSet : Element {
    public RangeSet() : base(Main + "rangeSet") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "i1", "i2", "i3", "i4", "ref", "name", "sheet", "id" };
    internal string? Reference { get => Text("ref"); set => Set("ref", value); }
    internal string? Sheet { get => Text("sheet"); set => Set("sheet", value); }
    internal string? Id { get => Text(XName.Get("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")); set => Set(XName.Get("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"), value); }
}

internal sealed class RangeSets : Element {
    public RangeSets() : base(Main + "rangeSets") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "count" };
}

internal sealed class SharedItems : Element {
    public SharedItems() : base(Main + "sharedItems") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "containsSemiMixedTypes", "containsNonDate", "containsDate", "containsString", "containsBlank", "containsMixedTypes", "containsNumber", "containsInteger", "minValue", "maxValue", "minDate", "maxDate", "count", "longText" };
    internal bool? ContainsSemiMixedTypes { get => ReadBool("containsSemiMixedTypes"); set => Set("containsSemiMixedTypes", value); }
    internal bool? ContainsNonDate { get => ReadBool("containsNonDate"); set => Set("containsNonDate", value); }
    internal bool? ContainsDate { get => ReadBool("containsDate"); set => Set("containsDate", value); }
    internal bool? ContainsString { get => ReadBool("containsString"); set => Set("containsString", value); }
    internal bool? ContainsBlank { get => ReadBool("containsBlank"); set => Set("containsBlank", value); }
    internal bool? ContainsMixedTypes { get => ReadBool("containsMixedTypes"); set => Set("containsMixedTypes", value); }
    internal bool? ContainsNumber { get => ReadBool("containsNumber"); set => Set("containsNumber", value); }
    internal bool? ContainsInteger { get => ReadBool("containsInteger"); set => Set("containsInteger", value); }
    internal double? MinValue { get => ReadDouble("minValue"); set => Set("minValue", value); }
    internal double? MaxValue { get => ReadDouble("maxValue"); set => Set("maxValue", value); }
    internal DateTime? MinDate { get => ReadDateTime("minDate"); set => Set("minDate", value); }
    internal DateTime? MaxDate { get => ReadDateTime("maxDate"); set => Set("maxDate", value); }
    internal uint? Count { get => ReadUint("count"); set => Set("count", value); }
}

internal sealed class StringItem : Element {
    public StringItem() : base(Main + "s") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "v", "u", "f", "c", "cp", "in", "bc", "fc", "i", "un", "st", "b" };
    internal string? Val { get => Text("v"); set => Set("v", value); }
}

internal sealed class WorksheetSource : Element {
    public WorksheetSource() : base(Main + "worksheetSource") { }
    internal override string[] AttributeOrder => Order;
    private static readonly string[] Order = { "ref", "name", "sheet", "id" };
    internal string? Reference { get => Text("ref"); set => Set("ref", value); }
    internal string? Name { get => Text("name"); set => Set("name", value); }
    internal string? Sheet { get => Text("sheet"); set => Set("sheet", value); }
    internal string? Id { get => Text(XName.Get("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")); set => Set(XName.Get("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"), value); }
}
