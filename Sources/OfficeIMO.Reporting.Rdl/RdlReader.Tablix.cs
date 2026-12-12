using System.Xml.Linq;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlReader {
    private ReportTableItem ReadTablix(XElement element, double? cellWidth, double? cellHeight,
        string? inheritedDataset, IReadOnlyList<string> containingScopes, bool nested) {
        Only(element, "TablixBody", "TablixColumnHierarchy", "TablixRowHierarchy", "DataSetName",
            "Left", "Top", "Width", "Height", "Style");
        CheckEmptyStyle(element);
        string? dataset = Optional(element, "DataSetName")?.Value ?? inheritedDataset;
        if (dataset is null || dataset.Length == 0) {
            throw Error(element, "RDL_SCOPE_AMBIGUOUS", "A tablix requires a dataset scope.");
        }
        if (nested && !StringComparer.Ordinal.Equals(dataset, inheritedDataset)) {
            throw Unsupported(Required(element, "DataSetName"));
        }

        if (!_datasets.ContainsKey(dataset)) {
            throw Error(element, "RDL_SCOPE_UNKNOWN", $"Dataset '{dataset}' is not declared.");
        }
        string tablixName = RegisterScope(element);
        string[] tableScopes = containingScopes.Concat(new[] { tablixName }).ToArray();

        XElement body = Required(element, "TablixBody");
        Only(body, "TablixColumns", "TablixRows");
        XElement columns = Required(body, "TablixColumns");
        Only(columns, "TablixColumn");
        double[] widths = columns.Elements(_ns + "TablixColumn").Select(column => {
            Only(column, "Width");
            return Length(column, "Width", null);
        }).ToArray();
        if (widths.Length == 0 || widths.Any(width => width <= 0)) {
            throw Error(columns, "RDL_TABLIX_COLUMNS", "A tablix requires positive column widths.");
        }

        IReadOnlyList<ReportRowGroup> columnMembers = ReadMembers(Required(element, "TablixColumnHierarchy"), dataset);
        if (columnMembers.Count != widths.Length || columnMembers.Any(member => member.IsGroup || member.Children.Count != 0)) {
            throw Unsupported(Required(element, "TablixColumnHierarchy"));
        }

        XElement rows = Required(body, "TablixRows");
        Only(rows, "TablixRow");
        XElement[] rowDefinitions = rows.Elements(_ns + "TablixRow").ToArray();
        IReadOnlyList<ReportRowGroup> rowMembers = ReadMembers(Required(element, "TablixRowHierarchy"), dataset);
        var rowScopes = rowMembers.SelectMany(member => member.LeafScopes(tableScopes)).ToArray();
        if (rowScopes.Length != rowDefinitions.Length || rowDefinitions.Length == 0) {
            throw Error(rows, "RDL_TABLIX_ROWS", "The tablix row hierarchy must match its body rows.");
        }

        ReportTableRow[] layoutRows = rowDefinitions.Select((row, i) =>
            ReadTablixRow(row, widths, dataset, rowScopes[i])).ToArray();
        return new ReportTableItem(Rectangle(element, cellWidth, cellHeight), tablixName,
            nested ? null : dataset, widths, layoutRows, rowMembers);
    }

    private ReportTableRow ReadTablixRow(XElement row, IReadOnlyList<double> widths, string dataset,
        IReadOnlyList<string> scopes) {
        Only(row, "Height", "TablixCells");
        double height = Length(row, "Height", null);
        if (height <= 0) {
            throw Error(row, "RDL_TABLIX_ROWS", "A tablix row requires a positive height.");
        }

        XElement cells = Required(row, "TablixCells");
        Only(cells, "TablixCell");
        XElement[] definitions = cells.Elements(_ns + "TablixCell").ToArray();
        if (definitions.Length != widths.Count) {
            throw Error(row, "RDL_TABLIX_CELLS", "A tablix row must have one cell per column.");
        }

        var items = new ReportItem[definitions.Length];
        for (int i = 0; i < items.Length; i++) {
            Only(definitions[i], "CellContents");
            XElement contents = Required(definitions[i], "CellContents");
            Only(contents, "Textbox", "Tablix");
            XElement[] children = contents.Elements().Where(child => child.Name.Namespace == _ns).ToArray();
            if (children.Length != 1) {
                throw Error(contents, "RDL_TABLIX_CELLS", "A cell requires one supported report item.");
            }

            items[i] = ReadItem(children[0], widths[i], height, dataset, scopes, nested: true);
        }

        return new ReportTableRow(height, items);
    }

    private IReadOnlyList<ReportRowGroup> ReadMembers(XElement hierarchy, string dataset) {
        Only(hierarchy, "TablixMembers");
        XElement collection = Required(hierarchy, "TablixMembers");
        return ReadMemberCollection(collection, dataset);
    }

    private IReadOnlyList<ReportRowGroup> ReadMemberCollection(XElement collection, string dataset) {
        Only(collection, "TablixMember");
        return collection.Elements(_ns + "TablixMember").Select(member => ReadMember(member, dataset)).ToArray();
    }

    private ReportRowGroup ReadMember(XElement member, string dataset) {
        Only(member, "Group", "TablixMembers", "KeepTogether", "SortExpressions");
        XElement? group = Optional(member, "Group");
        ReportExpression? key = null;
        if (group is not null) {
            Only(group, "GroupExpressions");
            if (Optional(group, "GroupExpressions") is { } expressions) {
                Only(expressions, "GroupExpression");
                key = ReadValue(Required(expressions, "GroupExpression"), dataset, Array.Empty<string>(), allowField: true, allowAggregate: false);
            }
        }

        IReadOnlyList<ReportRowGroup> children = Optional(member, "TablixMembers") is { } collection
            ? ReadMemberCollection(collection, dataset)
            : Array.Empty<ReportRowGroup>();
        bool keep = HasTrueValue(member, "KeepTogether");
        if (keep && group is null) throw Unsupported(member);
        ReportDetailSort? sort = null;
        if (Optional(member, "SortExpressions") is { } sorts) {
            if (group is null || key is not null || children.Count != 0) throw Unsupported(sorts);
            Only(sorts, "SortExpression");
            // Multiple sort keys are valid RDL. Preserve data-only outputs for this wider profile.
            if (sorts.Elements(_ns + "SortExpression").Skip(1).Any()) throw Unsupported(sorts);
            var order = Required(sorts, "SortExpression");
            Only(order, "Value", "Direction");
            var expression = ReadValue(Required(order, "Value"), dataset, Array.Empty<string>(), allowField: true, allowAggregate: false);
            var direction = Optional(order, "Direction");
            if (expression.Definition is not ReportExpressionDefinition.Field || direction is { HasElements: true }
                || direction?.Value is not (null or "Ascending" or "Descending")) throw Unsupported(order);
            sort = new ReportDetailSort(expression, direction?.Value == "Descending");
        }
        return new ReportRowGroup(group is null ? null : RegisterScope(group), key, children) { KeepTogether = keep, Sort = sort };
    }
}
