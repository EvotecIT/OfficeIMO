namespace OfficeIMO.OpenDocument;

public sealed partial class OdsDataPilotTable {
    /// <summary>Which grand totals the table shows: both, row, column or none.</summary>
    internal string GrandTotal {
        get => (string?)Element.Attribute(OdfNamespaces.Table + "grand-total") ?? "both";
        set {
            Element.SetAttributeValue(OdfNamespaces.Table + "grand-total", value == "both" ? null : value);
            _document.MarkPartDirty("content.xml");
        }
    }

    /// <summary>Appends a field whose names were already checked against the source range.</summary>
    internal void AppendField(string sourceFieldName, string orientation, string? function = null, OdsDataPilotFieldSettings? settings = null) {
        var element = new XElement(OdfNamespaces.Table + "data-pilot-field",
            new XAttribute(OdfNamespaces.Table + "source-field-name", sourceFieldName),
            new XAttribute(OdfNamespaces.Table + "orientation", orientation));
        // The schema requires the attribute on every page field; the empty name selects no single item.
        if (orientation == "page") element.SetAttributeValue(OdfNamespaces.Table + "selected-page", settings?.SelectedPage ?? string.Empty);
        if (function != null) element.SetAttributeValue(OdfNamespaces.Table + "function", function);
        if (settings != null) {
            if (settings.IsDataLayout) element.SetAttributeValue(OdfNamespaces.Table + "is-data-layout-field", "true");
            if (settings.HiddenMembers.Count > 0) {
                element.Add(new XElement(OdfNamespaces.Table + "data-pilot-level",
                    new XElement(OdfNamespaces.Table + "data-pilot-members",
                        settings.HiddenMembers.Select(name => new XElement(OdfNamespaces.Table + "data-pilot-member",
                            new XAttribute(OdfNamespaces.Table + "name", name),
                            new XAttribute(OdfNamespaces.Table + "display", "false"))))));
            }
            if (settings.Reference != null) element.Add(WriteReference(settings.Reference));
            if (settings.Groups != null) element.Add(WriteGroups(settings.Groups));
        }
        Element.Add(element);
        _document.MarkPartDirty("content.xml");
    }

    private static XElement WriteReference(OdsDataPilotFieldReference reference) {
        var element = new XElement(OdfNamespaces.Table + "data-pilot-field-reference",
            new XAttribute(OdfNamespaces.Table + "field-name", reference.FieldName),
            new XAttribute(OdfNamespaces.Table + "member-type", reference.MemberType));
        if (reference.MemberType == "named")
            element.SetAttributeValue(OdfNamespaces.Table + "member-name", reference.MemberName ?? string.Empty);
        element.SetAttributeValue(OdfNamespaces.Table + "type", reference.Type);
        return element;
    }

    private static XElement WriteGroups(OdsDataPilotFieldGroups groups) {
        var element = new XElement(OdfNamespaces.Table + "data-pilot-groups",
            new XAttribute(OdfNamespaces.Table + "source-field-name", groups.SourceFieldName));
        if (groups.HasBounds) {
            string prefix = groups.GroupedBy == null ? string.Empty : "date-";
            element.SetAttributeValue(OdfNamespaces.Table + (prefix + "start"), groups.Start ?? "auto");
            element.SetAttributeValue(OdfNamespaces.Table + (prefix + "end"), groups.End ?? "auto");
        }
        if (groups.Step.HasValue) element.SetAttributeValue(OdfNamespaces.Table + "step", groups.Step.Value);
        if (groups.GroupedBy != null) element.SetAttributeValue(OdfNamespaces.Table + "grouped-by", groups.GroupedBy);
        // The schema asks for the groups and their members in every case, not only for named groups.
        foreach (KeyValuePair<string, IReadOnlyList<string>> group in groups.Members) {
            element.Add(new XElement(OdfNamespaces.Table + "data-pilot-group",
                new XAttribute(OdfNamespaces.Table + "name", group.Key),
                group.Value.Select(member => new XElement(OdfNamespaces.Table + "data-pilot-group-member",
                    new XAttribute(OdfNamespaces.Table + "name", member)))));
        }
        return element;
    }

    /// <summary>Whether the table has settings that <see cref="OdsDataPilotField.ReadSettings"/> does not describe.</summary>
    internal bool HasUnreadSettings {
        get {
            XElement? source = Element.Element(OdfNamespaces.Table + "source-cell-range");
            return source == null || source.HasElements
                || HasOtherAttributes(source, OdfNamespaces.Table + "cell-range-address")
                || HasOtherAttributes(Element, OdfNamespaces.Table + "name", OdfNamespaces.Table + "target-range-address",
                    OdfNamespaces.Table + "show-filter-button", OdfNamespaces.Table + "buttons",
                    OdfNamespaces.Table + "grand-total", OdfNamespaces.Table + "application-data",
                    OdfNamespaces.Table + "drill-down-on-double-click")
                || Element.Elements().Any(child => child != source && child.Name != OdfNamespaces.Table + "data-pilot-field")
                || Element.Elements(OdfNamespaces.Table + "data-pilot-field").Any(HasUnreadFieldSettings);
        }
    }

    internal static bool? ReadBoolean(XElement element, string name) =>
        OdfBoolean.TryParseXml((string?)element.Attribute(OdfNamespaces.Table + name), out bool value) ? value : null;

    private static bool HasUnreadFieldSettings(XElement element) {
        if (HasOtherAttributes(element, OdfNamespaces.Table + "source-field-name", OdfNamespaces.Table + "orientation",
                OdfNamespaces.Table + "function", OdfNamespaces.Table + "selected-page",
                OdfNamespaces.Table + "is-data-layout-field", OdfNamespaces.Table + "used-hierarchy")) return true;
        foreach (XElement child in element.Elements()) {
            if (child.Name == OdfNamespaces.Table + "data-pilot-field-reference"
                || child.Name == OdfNamespaces.Table + "data-pilot-groups") continue;
            if (child.Name != OdfNamespaces.Table + "data-pilot-level"
                || ReadBoolean(child, "show-empty") == true) return true;
            foreach (XElement setting in child.Elements()) {
                if (setting.Name == OdfNamespaces.Table + "data-pilot-subtotals") {
                    if (setting.Elements().Any(item => (string?)item.Attribute(OdfNamespaces.Table + "function") != "auto")) return true;
                } else if (setting.Name == OdfNamespaces.Table + "data-pilot-sort-info") {
                    if ((string?)setting.Attribute(OdfNamespaces.Table + "order") == "descending"
                        || (string?)setting.Attribute(OdfNamespaces.Table + "sort-mode") == "data") return true;
                } else if (setting.Name == OdfNamespaces.Table + "data-pilot-display-info") {
                    if (ReadBoolean(setting, "enabled") != false) return true;
                } else if (setting.Name != OdfNamespaces.Table + "data-pilot-members"
                    && setting.Name != OdfNamespaces.Table + "data-pilot-layout-info") return true;
            }
        }
        return false;
    }
}

public sealed partial class OdsDataPilotField {
    internal bool IsDataLayout => OdsDataPilotTable.ReadBoolean(Element, "is-data-layout-field") == true;

    /// <summary>Reads the selection, display and grouping of the field; null when a value is missing or malformed.</summary>
    internal OdsDataPilotFieldSettings? ReadSettings() {
        string? selected = (string?)Element.Attribute(OdfNamespaces.Table + "selected-page");
        var settings = new OdsDataPilotFieldSettings {
            IsDataLayout = IsDataLayout,
            SelectedPage = string.IsNullOrEmpty(selected) ? null : selected,
            HiddenMembers = Element.Elements(OdfNamespaces.Table + "data-pilot-level")
                .Elements(OdfNamespaces.Table + "data-pilot-members")
                .Elements(OdfNamespaces.Table + "data-pilot-member")
                .Where(member => OdsDataPilotTable.ReadBoolean(member, "display") == false)
                .Select(member => (string?)member.Attribute(OdfNamespaces.Table + "name") ?? string.Empty).ToList()
        };
        XElement? reference = Element.Element(OdfNamespaces.Table + "data-pilot-field-reference");
        if (reference != null) {
            string? type = (string?)reference.Attribute(OdfNamespaces.Table + "type");
            string? memberType = (string?)reference.Attribute(OdfNamespaces.Table + "member-type");
            if (type == null) return null;
            if (type != "none") settings.Reference = new OdsDataPilotFieldReference(type,
                (string?)reference.Attribute(OdfNamespaces.Table + "field-name") ?? string.Empty, memberType ?? string.Empty,
                (string?)reference.Attribute(OdfNamespaces.Table + "member-name"));
        }
        XElement? groups = Element.Element(OdfNamespaces.Table + "data-pilot-groups");
        if (groups == null) return settings;
        string? groupSource = (string?)groups.Attribute(OdfNamespaces.Table + "source-field-name");
        if (string.IsNullOrEmpty(groupSource)) return null;
        string? groupedBy = (string?)groups.Attribute(OdfNamespaces.Table + "grouped-by");
        string prefix = groups.Attribute(OdfNamespaces.Table + "date-start") != null
            || groups.Attribute(OdfNamespaces.Table + "date-end") != null ? "date-" : string.Empty;
        string? start = (string?)groups.Attribute(OdfNamespaces.Table + (prefix + "start"));
        string? end = (string?)groups.Attribute(OdfNamespaces.Table + (prefix + "end"));
        string? step = (string?)groups.Attribute(OdfNamespaces.Table + "step");
        double stepValue = 0;
        if (step != null && !double.TryParse(step, NumberStyles.Float, CultureInfo.InvariantCulture, out stepValue)) return null;
        // Bounds of one kind and a date part belong together.
        if (prefix.Length > 0 != (groupedBy != null)) return null;
        settings.Groups = new OdsDataPilotFieldGroups(groupSource!) {
            GroupedBy = groupedBy,
            HasBounds = start != null || end != null,
            Start = start == "auto" ? null : start,
            End = end == "auto" ? null : end,
            Step = step == null ? null : stepValue,
            Members = groups.Elements(OdfNamespaces.Table + "data-pilot-group").Select(group =>
                new KeyValuePair<string, IReadOnlyList<string>>((string?)group.Attribute(OdfNamespaces.Table + "name") ?? string.Empty,
                    group.Elements(OdfNamespaces.Table + "data-pilot-group-member")
                        .Select(member => (string?)member.Attribute(OdfNamespaces.Table + "name") ?? string.Empty).ToList())).ToList()
        };
        return settings;
    }
}
