using OfficeIMO.Drawing;

namespace OfficeIMO.OpenDocument;

/// <summary>Text that the typed paragraph, cell and table views do not return.</summary>
internal readonly struct OdfOutsideText {
    internal OdfOutsideText(XElement source, string? label, string text, OdfOutsideTextKind kind, long row, long column) {
        Source = source;
        Label = label;
        Text = text;
        Kind = kind;
        Row = row;
        Column = column;
    }

    /// <summary>The paragraph, field or object that holds the text.</summary>
    internal XElement Source { get; }
    /// <summary>What the text belongs to, or null for the ordinary text of a drawing shape.</summary>
    internal string? Label { get; }
    internal string Text { get; }
    internal OdfOutsideTextKind Kind { get; }
    /// <summary>The zero-based spreadsheet cell that holds the text, or -1.</summary>
    internal long Row { get; }
    internal long Column { get; }
}

internal enum OdfOutsideTextKind { Other, Note, Shape }

/// <summary>
/// Reads the words a document shows outside its typed blocks: comments, notes, indexes, shapes, formulas, charts,
/// form fields, ruby text and alternative text. One pass over the XML, in document order and without recursion.
/// </summary>
internal static class OdfTextOutsideBlocks {
    private const int MaximumFormulaDepth = 64;

    private enum Region { Blocks, Inline, Outside }

    private readonly struct State {
        internal State(Region region, string? label, OdfOutsideTextKind kind = OdfOutsideTextKind.Other, long row = -1, long column = -1) {
            Region = region;
            Label = label;
            Kind = kind;
            Row = row;
            Column = column;
        }
        internal Region Region { get; }
        internal string? Label { get; }
        internal OdfOutsideTextKind Kind { get; }
        internal long Row { get; }
        internal long Column { get; }
        internal string? Cell => Row < 0 || Column < 0 ? null : CellName(Row, Column);
        internal State With(Region region, string? label, OdfOutsideTextKind kind) => new(region, label, kind, Row, Column);
        internal State InCell(long row, long column) => new(Region, Label, Kind, row, column);
    }

    /// <summary>Reads what <see cref="OdtDocument.EnumerateContentBlocks"/> leaves out of a body, header or footer.</summary>
    internal static IEnumerable<OdfOutsideText> ReadTextStory(OdfDocument document, XElement story, CancellationToken token) =>
        Read(document, story, new State(Region.Blocks, null), IsTextContainer, null, token);

    /// <summary>Reads what the cell values of a sheet leave out.</summary>
    internal static IEnumerable<OdfOutsideText> ReadSheet(OdsDocument document, XElement sheet, CancellationToken token) =>
        Read(document, sheet, new State(Region.Blocks, null), IsTablePart, null, token);

    /// <summary>Reads all text of a slide, page or master in drawing order, except the paragraphs and table cells in <paramref name="read"/>.</summary>
    internal static IEnumerable<OdfOutsideText> ReadDrawingPage(OdfDocument document, XElement page,
        ICollection<XElement> read, CancellationToken token) =>
        Read(document, page, new State(Region.Outside, null, OdfOutsideTextKind.Shape), IsTablePart, read, token);

    /// <summary>Reads a header, footer or note without assuming that any of it was read before.</summary>
    internal static IEnumerable<OdfOutsideText> ReadAll(OdfDocument document, XElement story, string label, CancellationToken token) =>
        Read(document, story, new State(Region.Outside, label), IsTablePart, null, token);

    /// <summary>Finds the master page a page or sheet names, or the first one when it names none.</summary>
    internal static XElement? FindMasterPage(OdfDocument document, string? name) {
        List<XElement> masters = document.GetExistingXml("styles.xml")?.Root?.Element(OdfNamespaces.Office + "master-styles")?
            .Elements(OdfNamespaces.Style + "master-page").ToList() ?? new List<XElement>();
        return masters.FirstOrDefault(master => (string?)master.Attribute(OdfNamespaces.Style + "name") == name) ?? masters.FirstOrDefault();
    }

    /// <summary>Finds the master page that holds the header and footer of a sheet.</summary>
    internal static XElement? FindMasterPage(OdsDocument document, XElement sheet) {
        string? styleName = (string?)sheet.Attribute(OdfNamespaces.Table + "style-name");
        XElement? style = styleName == null ? null : (document.GetExistingXml("content.xml")?.Root?.Element(OdfNamespaces.Office + "automatic-styles")?.Elements() ?? Enumerable.Empty<XElement>())
            .Concat(document.GetExistingXml("styles.xml")?.Root?.Element(OdfNamespaces.Office + "styles")?.Elements() ?? Enumerable.Empty<XElement>())
            .FirstOrDefault(element => element.Name == OdfNamespaces.Style + "style" && (string?)element.Attribute(OdfNamespaces.Style + "name") == styleName &&
                (string?)element.Attribute(OdfNamespaces.Style + "family") == "table");
        return FindMasterPage(document, (string?)style?.Attribute(OdfNamespaces.Style + "master-page-name"));
    }

    internal static bool IsTextContainer(XElement element) => IsTablePart(element) ||
        element.Name == OdfNamespaces.Table + "table" || element.Name == OdfNamespaces.Text + "list" ||
        element.Name == OdfNamespaces.Text + "section" || element.Name == OdfNamespaces.Text + "list-item" ||
        element.Name == OdfNamespaces.Text + "list-header";

    private static bool IsTablePart(XElement element) => element.Name.Namespace == OdfNamespaces.Table &&
        element.Name.LocalName is "table-header-rows" or "table-row-group" or "table-rows" or "table-row" or "table-cell" or "covered-table-cell";

    private static IEnumerable<OdfOutsideText> Read(OdfDocument document, XElement root, State start,
        Func<XElement, bool> isContainer, ICollection<XElement>? read, CancellationToken token) {
        bool spreadsheet = document is OdsDocument;
        bool drawing = document is OdpDocument || document is OdgDocument;
        bool master = root.Name == OdfNamespaces.Style + "master-page";
        long row = -1, nextRow = 0, nextColumn = 0;
        var pending = new Stack<(IEnumerator<XElement> Children, State State)>();
        pending.Push(((document is OdgDocument page ? InPaintOrder(page, root) : root.Elements()).GetEnumerator(), start));
        try {
            while (pending.Count > 0) {
                (IEnumerator<XElement> children, State state) = pending.Peek();
                if (!children.MoveNext()) {
                    pending.Pop().Children.Dispose();
                    continue;
                }
                token.ThrowIfCancellationRequested();
                XElement element = children.Current;
                if (IsIgnored(element)) continue;
                // The placeholders of a master hold prompts such as "Click to add a title".
                if (master && element.Attribute(OdfNamespaces.Presentation + "class") != null) continue;
                State next = state;
                string? text = null;

                if (state.Region == Region.Blocks && isContainer(element)) {
                    if (spreadsheet && element.Name == OdfNamespaces.Table + "table-row") {
                        row = nextRow;
                        nextRow += OdsRepeatModel.Read(element, OdfNamespaces.Table + "number-rows-repeated");
                        nextColumn = 0;
                    } else if (spreadsheet && element.Name.LocalName is "table-cell" or "covered-table-cell") {
                        next = state.InCell(row, nextColumn);
                        nextColumn += OdsRepeatModel.Read(element, OdfNamespaces.Table + "number-columns-repeated");
                        if (HoldsOnlyPlainParagraphs(element)) continue;
                    }
                } else if (OdfTextTraversal.IsParagraph(element)) {
                    if (state.Region == Region.Outside && read?.Contains(element) != true) text = OdfTextCodec.ReadDisplayed(element);
                    next = state.With(Region.Inline, state.Label, state.Kind);
                } else if (state.Region == Region.Inline && !OdfTextCodec.IsNonVisibleTextElement(element)) {
                    // Paragraph text already includes its spans, fields and text boxes.
                } else if (read?.Contains(element) == true) {
                    next = state.With(Region.Blocks, "Table cell", OdfOutsideTextKind.Shape);
                } else {
                    next = Enter(element, state, drawing);
                    if (element.Name == OdfNamespaces.Draw + "object") {
                        if (ReadObject(document, element) is (string label, string content) && content.Length > 0)
                            yield return new OdfOutsideText(element, label, content, OdfOutsideTextKind.Shape, next.Row, next.Column);
                        continue;
                    }
                    if (element.Name == OdfNamespaces.Text + "ruby-text" || element.Name == OdfNamespaces.Svg + "title" ||
                        element.Name == OdfNamespaces.Svg + "desc") text = element.Value;
                    else if (element.Name.Namespace == OdfNamespaces.Form) text = ReadFormField(element);
                }

                if (!string.IsNullOrWhiteSpace(text)) yield return new OdfOutsideText(element, next.Label, text!.Trim(), next.Kind, next.Row, next.Column);
                // The paragraphs of a text area are its value, which was read above.
                if (element.HasElements && element.Name != OdfNamespaces.Form + "textarea") pending.Push((element.Elements().GetEnumerator(), next));
            }
        } finally {
            while (pending.Count > 0) pending.Pop().Children.Dispose();
        }
    }

    /// <summary>The children of a page or master as they are painted, followed by those that are no shapes.</summary>
    private static IEnumerable<XElement> InPaintOrder(OdgDocument document, XElement root) {
        if (root.Name != OdfNamespaces.Draw + "page" && root.Name != OdfNamespaces.Style + "master-page") return root.Elements();
        List<XElement> shapes = new OdgShapes(document, root).InPaintOrder().Select(static shape => shape.Element).ToList();
        return shapes.Concat(root.Elements().Except(shapes));
    }

    /// <summary>Most cells: their text is read with the cell, so there is nothing else to look for.</summary>
    private static bool HoldsOnlyPlainParagraphs(XElement cell) {
        for (XNode? node = cell.FirstNode; node != null; node = node.NextNode)
            if (node is XElement child && (child.HasElements || !OdfTextTraversal.IsParagraph(child))) return false;
        return true;
    }

    /// <summary>Content that is no visible text of its own: deleted text, index templates, scripts and notes read elsewhere.</summary>
    private static bool IsIgnored(XElement element) =>
        element.Name.Namespace == OdfNamespaces.Text && (element.Name.LocalName is "tracked-changes" or "note-citation" ||
            element.Name.LocalName.EndsWith("-source", StringComparison.Ordinal) || element.Name.LocalName.EndsWith("-decls", StringComparison.Ordinal)) ||
        element.Name.Namespace == OdfNamespaces.Table && element.Name.LocalName is "tracked-changes" or "content-validations" ||
        element.Name == OdfNamespaces.Office + "scripts" || element.Name == OdfNamespaces.Office + "event-listeners" ||
        element.Name == OdfNamespaces.Office + "binary-data" || element.Name == OdfNamespaces.Presentation + "notes";

    private static State Enter(XElement element, State state, bool drawing) {
        string? cell = state.Cell;
        if (element.Name == OdfNamespaces.Office + "annotation") {
            string? author = ((string?)element.Element(OdfNamespaces.Dc + "creator"))?.Trim();
            string label = cell == null ? "Comment" : "Note " + cell;
            return state.With(Region.Outside, string.IsNullOrEmpty(author) ? label : label + " (" + author + ")", OdfOutsideTextKind.Other);
        }
        if (element.Name == OdfNamespaces.Text + "note") {
            string label = (string?)element.Attribute(OdfNamespaces.Text + "note-class") == "endnote" ? "Endnote" : "Footnote";
            XElement? mark = element.Element(OdfNamespaces.Text + "note-citation");
            string citation = ((string?)mark?.Attribute(OdfNamespaces.Text + "label") ?? mark?.Value ?? string.Empty).Trim();
            return state.With(Region.Outside, citation.Length == 0 ? label : label + " " + citation, OdfOutsideTextKind.Note);
        }
        if (element.Name.Namespace == OdfNamespaces.Text) {
            string? label = element.Name.LocalName switch {
                "table-of-content" => "Table of contents",
                "bibliography" => "Bibliography",
                "alphabetical-index" or "user-index" or "object-index" => "Index",
                "illustration-index" => "List of figures",
                "table-index" => "List of tables",
                "ruby-text" => "Ruby text",
                _ => null
            };
            if (label != null) return state.With(Region.Outside, label, OdfOutsideTextKind.Other);
        }
        if (element.Name == OdfNamespaces.Svg + "title" || element.Name == OdfNamespaces.Svg + "desc")
            return state.With(Region.Outside, "Alternative text", OdfOutsideTextKind.Shape);
        if (element.Name.Namespace == OdfNamespaces.Form || element.Name == OdfNamespaces.Office + "forms")
            return state.With(Region.Outside, "Form field", OdfOutsideTextKind.Other);
        // On a slide or page the shapes are the content, so only text outside them needs a label.
        if (element.Name.Namespace == OdfNamespaces.Draw && !drawing)
            return state.With(Region.Outside, "Shape", OdfOutsideTextKind.Shape);
        return state.With(Region.Outside, state.Label ?? (cell == null ? null : "Cell " + cell), state.Kind);
    }

    /// <summary>
    /// What a form control shows: its value or label, with the state of a check box or radio button. The chosen entries of a
    /// list are its option elements.
    /// </summary>
    internal static string? ReadFormField(XElement field) {
        XNamespace form = OdfNamespaces.Form;
        string? Attribute(string name) => (string?)field.Attribute(form + name);
        bool IsSelected() => OdfBoolean.ReadCompatible(Attribute("current-selected") ?? Attribute("selected"), false);
        switch (field.Name.LocalName) {
            case "textarea":
                return Attribute("current-value") ?? Attribute("value") ?? OdfTextCodec.ReadJoined(field.Elements(OdfNamespaces.Text + "p"));
            case "text":
            case "formatted-text":
            case "number":
            case "date":
            case "time":
            case "combobox":
            case "file":
                return Attribute("current-value") ?? Attribute("value");
            case "button":
            case "fixed-text":
            case "frame":
                return Attribute("label");
            case "checkbox":
                return OdfTextCodec.CheckBoxText((Attribute("current-state") ?? Attribute("state")) == "checked") + " " + Attribute("label");
            case "radio":
                return (IsSelected() ? "\u25C9 " : "\u25CB ") + Attribute("label");
            case "option":
                return IsSelected() ? Attribute("label") ?? Attribute("value") : null;
            default:
                return null;
        }
    }

    /// <summary>Reads an embedded formula or the titles and labels of an embedded chart.</summary>
    private static (string Label, string Text)? ReadObject(OdfDocument document, XElement element) {
        // Other children, such as an empty paragraph, do not replace the linked content.
        XElement? content = element.Elements().FirstOrDefault(static child => child.Name == OdfNamespaces.Office + "document" || child.Name.LocalName == "math");
        string? href = (string?)element.Attribute(OdfNamespaces.XLink + "href");
        if (content == null && !string.IsNullOrWhiteSpace(href) && !href!.Contains(":") && !href.Contains("..") &&
            !href.StartsWith("/", StringComparison.Ordinal))
            content = document.GetExistingXml(OdfPackagePath.NormalizeHref(href).TrimEnd('/') + "/content.xml")?.Root;
        if (content == null) return null;
        if (content.Name.LocalName == "math") return ("Formula", ReadFormula(content));
        XElement? chart = content.DescendantsAndSelf(OdfNamespaces.Chart + "chart").FirstOrDefault();
        if (chart == null) return null;
        var words = new List<string>();
        foreach (XElement paragraph in chart.Descendants().Where(OdfTextTraversal.IsParagraph)) {
            XElement? cell = paragraph.Ancestors(OdfNamespaces.Table + "table-cell").FirstOrDefault();
            // A spreadsheet already shows the data; elsewhere the chart holds the only series and category names.
            if (cell != null && (document is OdsDocument || (string?)cell.Attribute(OdfNamespaces.Office + "value-type") != "string")) continue;
            string word = OdfTextCodec.Read(paragraph).Trim();
            if (word.Length > 0) words.Add(word);
        }
        return ("Chart", string.Join("; ", words.Distinct(StringComparer.Ordinal)));
    }

    /// <summary>Writes a formula on one line, such as <c>x=(a+b)/2</c>.</summary>
    private static string ReadFormula(XElement math) => ReadFormulaPart(math, 0).Trim();

    private static string ReadFormulaPart(XElement part, int depth) {
        if (depth > MaximumFormulaDepth) return part.Value.Trim();
        string[] parts = part.Elements().Where(static child => child.Name.LocalName is not ("annotation" or "annotation-xml" or "mphantom" or "mspace"))
            .Select(child => ReadFormulaPart(child, depth + 1)).ToArray();
        string At(int index) => index < parts.Length ? parts[index] : string.Empty;
        switch (part.Name.LocalName) {
            case "mfrac": return Operand(At(0)) + "/" + Operand(At(1));
            case "msup" or "mover": return Operand(At(0)) + Script("^", At(1));
            case "msub" or "munder": return Operand(At(0)) + Script("_", At(1));
            case "msubsup" or "munderover": return Operand(At(0)) + Script("_", At(1)) + Script("^", At(2));
            case "msqrt": return "\u221A" + Operand(Join(parts));
            case "mroot": return At(1) + "\u221A" + Operand(At(0));
            case "mfenced": return ((string?)part.Attribute("open") ?? "(") + string.Join((string?)part.Attribute("separators") ?? ",", parts) + ((string?)part.Attribute("close") ?? ")");
            case "mtable": return string.Join("; ", parts);
            case "mtr" or "mlabeledtr": return string.Join(", ", parts);
        }
        // U+2061 to U+2064 are the invisible signs for function use, multiplication, separation and addition.
        return part.HasElements ? Join(parts) : new string(part.Value.Where(static character => character is < '\u2061' or > '\u2064').ToArray()).Trim();

        static string Script(string mark, string text) => text.Length == 0 ? string.Empty : mark + Operand(text);

        static string Operand(string text) => text.Length < 2 || text.All(char.IsLetterOrDigit) || text[0] == '(' && text.IndexOf(')') == text.Length - 1 ? text : "(" + text + ")";

        // A name such as "sin" and an exponent need a space before the next letter.
        static string Join(string[] parts) {
            var line = new StringBuilder();
            string previous = string.Empty;
            foreach (string next in parts) {
                if (next.Length == 0) continue;
                if (previous.Length > 0 && char.IsLetterOrDigit(next[0]) && (previous.IndexOfAny(new[] { '^', '_' }) >= 0 ||
                    char.IsLetter(previous[previous.Length - 1]) && char.IsLetter(next[0]) && (previous.Length > 1 || next.Length > 1))) line.Append(' ');
                line.Append(next);
                previous = next;
            }
            return line.ToString();
        }
    }

    private static string CellName(long row, long column) {
        string letters = string.Empty;
        for (long value = column + 1; value > 0; value /= 26) {
            value--;
            letters = (char)('A' + value % 26) + letters;
        }
        return letters + (row + 1).ToString(CultureInfo.InvariantCulture);
    }
}
