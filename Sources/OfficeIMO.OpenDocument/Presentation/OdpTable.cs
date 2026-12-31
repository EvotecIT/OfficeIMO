namespace OfficeIMO.OpenDocument;

/// <summary>An XML-backed presentation table frame.</summary>
public sealed class OdpTable : OdpShape {
    internal OdpTable(OdpDocument presentation, XElement element) : base(presentation, element) { }
    private XElement TableElement => Element.Element(OdfNamespaces.Table + "table") ?? throw new InvalidDataException("ODP table frame has no table:table.");
    /// <summary>Table rows.</summary>
    public IReadOnlyList<OdpTableRow> Rows {
        get {
            List<XElement> elements = OdfTableRowElements.Enumerate(TableElement).ToList();
            IReadOnlyDictionary<XElement, long> starts = LogicalStarts(elements,
                OdfNamespaces.Table + "number-rows-repeated");
            return new OdfRepeatedElementCollection<OdpTableRow>(elements, OdfNamespaces.Table + "number-rows-repeated",
                (element, offset) => {
                    long logicalIndex = checked(starts[element] + offset);
                    return new OdpTableRow(Presentation, element, offset, () => ResolveRowElement(logicalIndex));
                });
        }
    }
    /// <summary>Gets a zero-based table cell.</summary>
    public OdpTableCell Cell(int row, int column) {
        ArgumentOutOfRangeException.ThrowIfNegative(row);
        ArgumentOutOfRangeException.ThrowIfNegative(column);
        OdpTableRow tableRow = Rows.ElementAtOrDefault(row) ?? throw new ArgumentOutOfRangeException(nameof(row));
        return tableRow.Cells.ElementAtOrDefault(column) ?? throw new ArgumentOutOfRangeException(nameof(column));
    }
    /// <summary>Merges a rectangular table range.</summary>
    public OdpTableCell MergeCells(int row, int column, int rowSpan, int columnSpan) {
        ArgumentOutOfRangeException.ThrowIfLessThan(rowSpan, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(columnSpan, 1);
        OdpTableCell anchor = Cell(row, column); anchor.SetSpans(rowSpan, columnSpan);
        for (int y = 0; y < rowSpan; y++) for (int x = 0; x < columnSpan; x++) if (x != 0 || y != 0) Cell(row + y, column + x).ReplaceWithCoveredCell();
        return anchor;
    }
    internal static OdpTable Create(OdpDocument presentation, OfficeRect bounds, int rows, int columns, string name) {
        ArgumentOutOfRangeException.ThrowIfLessThan(rows, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(columns, 1);
        var table = new XElement(OdfNamespaces.Table + "table", new XAttribute(OdfNamespaces.Table + "name", name));
        table.Add(new XElement(OdfNamespaces.Table + "table-column", new XAttribute(OdfNamespaces.Table + "number-columns-repeated", columns)));
        for (int row = 0; row < rows; row++) {
            var rowElement = new XElement(OdfNamespaces.Table + "table-row");
            for (int column = 0; column < columns; column++) rowElement.Add(OdpTableCell.CreateElement());
            table.Add(rowElement);
        }
        var frame = new XElement(OdfNamespaces.Draw + "frame", new XAttribute(OdfNamespaces.Draw + "name", name), table);
        ApplyBounds(frame, bounds); return new OdpTable(presentation, frame);
    }
    /// <summary>Writes column widths and row heights. Viewers squeeze the columns of a table that names none.</summary>
    internal void SetSizes(IReadOnlyList<OfficeLength?> columnWidths, IReadOnlyList<OfficeLength?> rowHeights) {
        XElement[] columns = columnWidths.Select(_ => new XElement(OdfNamespaces.Table + "table-column")).ToArray();
        TableElement.Elements(OdfNamespaces.Table + "table-column").Remove();
        TableElement.AddFirst(columns);
        for (int column = 0; column < columns.Length; column++)
            SetSize(columns[column], columnWidths[column], OdfStyleFamily.TableColumn, "ofC", "table-column-properties", "column-width");
        XElement[] rows = TableElement.Elements(OdfNamespaces.Table + "table-row").ToArray();
        for (int row = 0; row < rows.Length && row < rowHeights.Count; row++)
            SetSize(rows[row], rowHeights[row], OdfStyleFamily.TableRow, "ofR", "table-row-properties", "row-height");
    }
    /// <summary>Column widths and row heights, null where the table names none.</summary>
    internal (List<OfficeLength?> Columns, List<OfficeLength?> Rows) ReadSizes(int columns, int rows) {
        XElement table = TableElement;
        return (Read(table.Descendants(OdfNamespaces.Table + "table-column").Where(column => column.Ancestors(OdfNamespaces.Table + "table").First() == table),
                "number-columns-repeated", columns, OdfStyleFamily.TableColumn, "table-column-properties", "column-width"),
            Read(OdfTableRowElements.Enumerate(table), "number-rows-repeated", rows, OdfStyleFamily.TableRow, "table-row-properties", "row-height"));

        List<OfficeLength?> Read(IEnumerable<XElement> elements, string repeat, int count, OdfStyleFamily family, string properties, string attribute) {
            var sizes = new List<OfficeLength?>();
            foreach (XElement element in elements) {
                if (sizes.Count >= count) break;
                string? style = (string?)element.Attribute(OdfNamespaces.Table + "style-name");
                OfficeLength? size = style == null ? null : OdfLength.ParseOfficeLength((string?)Presentation.Styles.Find(family, style)?.Element
                    .Element(OdfNamespaces.Style + properties)?.Attribute(OdfNamespaces.Style + attribute));
                int copies = int.TryParse((string?)element.Attribute(OdfNamespaces.Table + repeat), out int repeated) ? Math.Min(repeated, count - sizes.Count) : 1;
                for (int copy = 0; copy < copies; copy++) sizes.Add(size);
            }
            return sizes;
        }
    }
    private void SetSize(XElement element, OfficeLength? size, OdfStyleFamily family, string prefix, string properties, string attribute) {
        if (size is not { } length || length.ToPoints() <= 0) return;
        Presentation.Styles.EnsureAutomaticStyle(element, OdfNamespaces.Table + "style-name", family, prefix)
            .SetProperty(OdfNamespaces.Style + properties, OdfNamespaces.Style + attribute, OdfLength.Format(length));
    }
    private OdfRepeatedElementPosition ResolveRowElement(long logicalIndex) => OdsRepeatModel.Resolve(
        OdfTableRowElements.Enumerate(TableElement).ToList(), OdfNamespaces.Table + "number-rows-repeated", logicalIndex);
    internal static IReadOnlyDictionary<XElement, long> LogicalStarts(IReadOnlyList<XElement> elements, XName repeatAttribute) {
        var starts = new Dictionary<XElement, long>();
        long index = 0;
        foreach (XElement element in elements) {
            starts.Add(element, index);
            index = OdfRepeatedElementCollection<XElement>.AddCount(index, OdsRepeatModel.Read(element, repeatAttribute));
        }
        return starts;
    }
}

/// <summary>An XML-backed presentation table row.</summary>
public sealed class OdpTableRow {
    private readonly OdpDocument _presentation; private XElement _element; private long _repeatOffset;
    private Func<OdfRepeatedElementPosition>? _resolveRow;
    internal OdpTableRow(OdpDocument presentation, XElement element, long repeatOffset = 0,
        Func<OdfRepeatedElementPosition>? resolveRow = null) {
        _presentation = presentation; _element = element; _repeatOffset = repeatOffset; _resolveRow = resolveRow;
    }
    /// <summary>Cells, including covered merged positions.</summary>
    public IReadOnlyList<OdpTableCell> Cells {
        get {
            List<XElement> elements = _element.Elements()
                .Where(element => element.Name == OdfNamespaces.Table + "table-cell" || element.Name == OdfNamespaces.Table + "covered-table-cell")
                .ToList();
            IReadOnlyDictionary<XElement, long> starts = OdpTable.LogicalStarts(elements,
                OdfNamespaces.Table + "number-columns-repeated");
            return new OdfRepeatedElementCollection<OdpTableCell>(elements, OdfNamespaces.Table + "number-columns-repeated",
                (element, offset) => {
                    long logicalIndex = checked(starts[element] + offset);
                    return new OdpTableCell(_presentation, element, offset, () => ResolveCellElement(logicalIndex));
                });
        }
    }
    private void EnsureMaterialized() {
        if (_resolveRow != null) {
            OdfRepeatedElementPosition position = _resolveRow();
            _element = position.Element;
            _repeatOffset = position.Offset;
            _resolveRow = null;
        }
        if (_element.Attribute(OdfNamespaces.Table + "number-rows-repeated") == null) return;
        _element = OdsRepeatModel.Split(_element, OdfNamespaces.Table + "number-rows-repeated", _repeatOffset);
    }
    private OdfRepeatedElementPosition ResolveCellElement(long logicalIndex) {
        EnsureMaterialized();
        return OdsRepeatModel.Resolve(_element.Elements()
            .Where(element => element.Name == OdfNamespaces.Table + "table-cell" || element.Name == OdfNamespaces.Table + "covered-table-cell")
            .ToList(), OdfNamespaces.Table + "number-columns-repeated", logicalIndex);
    }
}

/// <summary>An XML-backed presentation table cell.</summary>
[PowerForge.Fluent.Fluent]
public sealed partial class OdpTableCell {
    private readonly OdpDocument _presentation; private XElement _element; private long _repeatOffset;
    internal OdpDocument Presentation => _presentation;
    private Func<OdfRepeatedElementPosition>? _resolveRowCell;
    internal OdpTableCell(OdpDocument presentation, XElement element, long repeatOffset = 0,
        Func<OdfRepeatedElementPosition>? resolveRowCell = null) {
        _presentation = presentation; _element = element; _repeatOffset = repeatOffset; _resolveRowCell = resolveRowCell;
    }
    internal XElement Element => _element;
    /// <summary>True when covered by a merged cell.</summary>
    public bool IsCovered => _element.Name == OdfNamespaces.Table + "covered-table-cell";
    /// <summary>Number of rows spanned by a merged-cell anchor.</summary>
    public int RowSpan => ReadSpan(OdfNamespaces.Table + "number-rows-spanned");
    /// <summary>Number of columns spanned by a merged-cell anchor.</summary>
    public int ColumnSpan => ReadSpan(OdfNamespaces.Table + "number-columns-spanned");
    /// <summary>Paragraphs directly stored in this cell.</summary>
    public IReadOnlyList<OdpParagraph> Paragraphs {
        get {
            return _element.Elements()
                .Where(element => element.Name == OdfNamespaces.Text + "p" || element.Name == OdfNamespaces.Text + "h")
                .Select((element, index) => new OdpParagraph(_presentation, element, () => ResolveParagraphForEdit(index))).ToList();
        }
    }
    private XElement ResolveParagraphForEdit(int index) {
        EnsureMaterialized();
        Dirty();
        return _element.Elements().Where(element => element.Name == OdfNamespaces.Text + "p" || element.Name == OdfNamespaces.Text + "h").ElementAt(index);
    }
    /// <summary>Decoded cell text.</summary>
    public string Text {
        get => OdfTextCodec.ReadJoined(_element.Elements()
            .Where(element => element.Name == OdfNamespaces.Text + "p" || element.Name == OdfNamespaces.Text + "h"));
        set {
            if (IsCovered) throw new InvalidOperationException("Covered table cells cannot contain text.");
            EnsureMaterialized();
            _element.RemoveNodes(); var paragraph = new XElement(OdfNamespaces.Text + "p"); OdfTextCodec.Append(paragraph, value); _element.Add(paragraph); Dirty();
        }
    }
    /// <summary>Adds a paragraph to the cell.</summary>
    public OdpParagraph AddParagraph(string? text = null) {
        if (IsCovered) throw new InvalidOperationException("Covered table cells cannot contain paragraphs.");
        EnsureMaterialized();
        var paragraph = new XElement(OdfNamespaces.Text + "p");
        OdfTextCodec.Append(paragraph, text);
        _element.Add(paragraph);
        Dirty();
        return new OdpParagraph(_presentation, paragraph);
    }
    internal static XElement CreateElement() => new XElement(OdfNamespaces.Table + "table-cell", new XElement(OdfNamespaces.Text + "p"));
    internal void SetSpans(int rows, int columns) {
        EnsureMaterialized();
        // Excel ignores a merge that gives only one of the two counts.
        bool spans = rows > 1 || columns > 1;
        _element.SetAttributeValue(OdfNamespaces.Table + "number-rows-spanned", spans ? rows : (int?)null);
        _element.SetAttributeValue(OdfNamespaces.Table + "number-columns-spanned", spans ? columns : (int?)null); Dirty();
    }
    internal void ReplaceWithCoveredCell() { EnsureMaterialized(); var covered = new XElement(OdfNamespaces.Table + "covered-table-cell"); _element.ReplaceWith(covered); _element = covered; Dirty(); }
    private int ReadSpan(XName name) {
        string? lexical = (string?)_element.Attribute(name);
        return int.TryParse(lexical, NumberStyles.None, CultureInfo.InvariantCulture, out int value) && value > 0 ? value : 1;
    }
    private void EnsureMaterialized() {
        if (_resolveRowCell != null) {
            OdfRepeatedElementPosition position = _resolveRowCell();
            _element = position.Element;
            _repeatOffset = position.Offset;
            _resolveRowCell = null;
        }
        if (_element.Attribute(OdfNamespaces.Table + "number-columns-repeated") == null) return;
        _element = OdsRepeatModel.Split(_element, OdfNamespaces.Table + "number-columns-repeated", _repeatOffset);
    }
    private void Dirty() => _presentation.MarkPartDirty(_presentation.GetPartPath(_element));
}
