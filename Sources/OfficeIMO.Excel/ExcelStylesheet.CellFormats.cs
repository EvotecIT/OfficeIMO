using System.Runtime.CompilerServices;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel;

internal sealed partial class ExcelStylesheet {
    private static readonly string[] BorderSides = { "start", "end", "left", "right", "top", "bottom", "diagonal", "vertical", "horizontal" };
    private static readonly OfficeXmlChildOrder BorderOrder = StyleOrder(BorderSides);
    private static readonly string[] FormatAttributes = {
        "numFmtId", "fontId", "fillId", "borderId", "xfId", "quotePrefix", "pivotButton", "applyNumberFormat", "applyFont",
        "applyFill", "applyBorder", "applyAlignment", "applyProtection"
    };
    private static readonly string[] AlignmentAttributes = {
        "horizontal", "vertical", "textRotation", "wrapText", "indent", "relativeIndent", "justifyLastLine", "shrinkToFit", "readingOrder", "mergeCell"
    };
    private static readonly string[] ProtectionAttributes = { "locked", "hidden" };
    private readonly Dictionary<(uint, ExcelStyleOperation.StyleKey), uint> _cellStyleOperations = new();
    // Code that formats row by row repeats a few operations, and hashing their texts costs more than the rest of the lookup.
    // The first operations are found by reference, with one more than the style each of the first base styles took.
    private const int DirectOperations = 8, DirectBaseStyles = 64;
    private readonly ExcelStyleOperation?[] _directOperations = new ExcelStyleOperation?[DirectOperations];
    private readonly uint[][] _directStyles = new uint[DirectOperations][];
    private int _directCount;
    private readonly Dictionary<(OfficeXmlNode, string), StyleEntries> _styleEntries = new();
    private bool _cellStylePrimitivesEnsured;
    private bool _stableCellIndexes;

    internal void EnsureStableCellStyleIndexes() {
        if (_stableCellIndexes) return;
        VerifyStableStyleIndexes("numFmts", "numFmt");
        VerifyStableStyleIndexes("fonts", "font");
        VerifyStableStyleIndexes("fills", "fill");
        VerifyStableStyleIndexes("borders", "border");
        VerifyStableStyleIndexes("cellStyleXfs", "xf");
        VerifyStableStyleIndexes("cellXfs", "xf");
        _stableCellIndexes = true;
    }

    private void VerifyStableStyleIndexes(string collection, string entry) {
        OfficeXmlNode table = StyleCollection(Root, collection);
        bool conditionalTable = HasCompatibilityStyleChildren(Root);
        bool conditionalEntries = HasCompatibilityStyleChildren(table);
        if (!conditionalTable && !conditionalEntries) return;
        OfficeXmlNode[] entries = conditionalEntries ? StyleChildren(table, entry).ToArray() : Array.Empty<OfficeXmlNode>();
        for (int ordinal = (int)OfficeOpenXmlFileFormatVersion.Office2007;
                ordinal <= (int)OfficeOpenXmlFileFormatVersion.Microsoft365; ordinal++) {
            var version = (OfficeOpenXmlFileFormatVersion)ordinal;
            OfficeXmlNode candidate = conditionalTable ? StyleChildren(Root, collection, version).FirstOrDefault() : table;
            if (candidate != table || conditionalEntries && !StyleChildren(candidate, entry, version).SequenceEqual(entries)) {
                throw new NotSupportedException("Cannot append Excel cell styles while the " + collection
                    + " collection has different entries across its markup-compatibility branches.");
            }
        }
    }

    private static bool HasCompatibilityStyleChildren(OfficeXmlNode parent) {
        foreach (OfficeXmlNode child in parent.Children()) {
            if (child.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) return true;
            if (child.NamespaceId != Spreadsheet && ProcessesContent(child) && HasCompatibilityStyleChildren(child)) return true;
        }
        return false;
    }

    internal uint ApplyCellStyle(uint baseStyle, ExcelStyleOperation operation) {
        EnsureStableCellStyleIndexes();
        var key = (baseStyle, operation.DerivationKey);
        if (_cellStyleOperations.TryGetValue(key, out uint known)) return known;
        uint result = ApplyCellStyleCore(baseStyle, operation);
        _cellStyleOperations.Add(key, result);
        return result;
    }

    /// <summary>The style an operation already derived from <paramref name="baseStyle"/>, without changing the stylesheet.</summary>
    internal bool TryGetAppliedCellStyle(uint baseStyle, ExcelStyleOperation operation, out uint style) {
        uint[]? styles = null;
        if (baseStyle < DirectBaseStyles) {
            int index = 0;
            while (index < _directCount && !ReferenceEquals(_directOperations[index], operation)) index++;
            if (index < _directCount) {
                styles = _directStyles[index];
                style = styles[baseStyle];
                if (style-- != 0U) return true;
            } else if (index < DirectOperations) {
                _directOperations[index] = operation;
                styles = _directStyles[index] = new uint[DirectBaseStyles];
                _directCount++;
            }
        }

        if (!_cellStyleOperations.TryGetValue((baseStyle, operation.DerivationKey), out style)) return false;
        if (styles != null) styles[baseStyle] = style + 1U;
        return true;
    }

    /// <summary>Changes when styles derived before no longer stand for the operation they came from.</summary>
    internal int DerivationVersion { get; private set; }

    private void ForgetCellStyleOperations() {
        DerivationVersion++;
        _cellStyleOperations.Clear();
        Array.Clear(_directOperations, 0, _directCount);
        _directCount = 0;
    }

    /// <summary>Defers borders with compatibility or unknown children to the worksheet model.</summary>
    internal uint? TryApplyDeferredCellStyle(uint baseStyle, ExcelStyleOperation operation) {
        if (_cellStyleOperations.TryGetValue((baseStyle, operation.DerivationKey), out uint known)) return known;
        if (operation.Kind == ExcelStyleOperationKind.Border) {
            OfficeXmlNode format = PreflightEntry("cellXfs", "xf", baseStyle);
            OfficeXmlNode border = PreflightEntry("borders", "border", format.UInt32Attribute("borderId") ?? 0U);
            if (HasNonstandardBorderChildren(border)) return null;
        }
        return ApplyCellStyle(baseStyle, operation);
    }

    private OfficeXmlNode PreflightEntry(string collection, string name, uint index) {
        OfficeXmlNode table = StyleCollection(Root, collection);
        // Initialization can still insert a default entry into an empty table.
        return _cellStylePrimitivesEnsured ? IndexedEntry(table, name, index) : EntryAt(table, name, index);
    }

    private uint ApplyCellStyleCore(uint baseStyle, ExcelStyleOperation operation) {
        switch (operation.Kind) {
            case ExcelStyleOperationKind.Date:
                OfficeXmlNode current = CellFormat(baseStyle);
                uint id = current.UInt32Attribute("numFmtId") ?? 0U;
                if (baseStyle != 0U && id != 0U
                    && ExcelNumberFormatClassifier.ClassifySerialDateStyle(id, NumberFormatCode(Root, id)) == ExcelSerialDateStyle.Calendar) {
                    return baseStyle;
                }
                return DeriveNumberFormat(baseStyle, 14);
            case ExcelStyleOperationKind.Bold: return DeriveFont(baseStyle, font => SetFontProperty(font, "b", operation.Flag));
            case ExcelStyleOperationKind.Italic: return DeriveFont(baseStyle, font => SetFontProperty(font, "i", operation.Flag));
            case ExcelStyleOperationKind.Strike: return DeriveFont(baseStyle, font => SetFontProperty(font, "strike", operation.Flag));
            case ExcelStyleOperationKind.Underline:
                return DeriveFont(baseStyle, font => {
                    if (operation.Text == string.Empty) {
                        OfficeXmlNode existing = font.Child(Spreadsheet, "u");
                        if (existing.Exists && existing.Attribute("val") != "none") return;
                    }
                    SetFontProperty(font, "u", operation.Text != null, string.IsNullOrEmpty(operation.Text) ? null : operation.Text);
                });
            case ExcelStyleOperationKind.VerticalTextAlignment:
                return DeriveFont(baseStyle, font => SetFontProperty(font, "vertAlign", true, operation.Text));
            case ExcelStyleOperationKind.ClearFontProperty:
                return DeriveFont(baseStyle, font => SetFontProperty(font, operation.Text!, false));
            case ExcelStyleOperationKind.FontName:
                ExcelTextValidation.ThrowIfUnpairedSurrogate(operation.Text!, "fontName", "Font name");
                return DeriveFont(baseStyle, font => {
                    SetFontProperty(font, "scheme", false);
                    SetFontProperty(font, "name", true, operation.Text!.Trim());
                });
            case ExcelStyleOperationKind.FontSize:
                return DeriveFont(baseStyle, font => SetFontProperty(font, "sz", true, XmlConvert.ToString(operation.Number)));
            case ExcelStyleOperationKind.FontColor:
                return DeriveFont(baseStyle, font => SetFontColor(font, operation.Color!.Value));
            case ExcelStyleOperationKind.Fill:
                return DeriveFill(baseStyle, SolidFill(operation.Color!.Value));
            case ExcelStyleOperationKind.Border:
                return DeriveBorder(baseStyle, border => {
                    if ((operation.Borders & ExcelCellBorders.Left) != 0) SetBorderSide(border, "left", operation.Text, operation.Color);
                    if ((operation.Borders & ExcelCellBorders.Right) != 0) SetBorderSide(border, "right", operation.Text, operation.Color);
                    if ((operation.Borders & ExcelCellBorders.Top) != 0) SetBorderSide(border, "top", operation.Text, operation.Color);
                    if ((operation.Borders & ExcelCellBorders.Bottom) != 0) SetBorderSide(border, "bottom", operation.Text, operation.Color);
                });
            case ExcelStyleOperationKind.NumberFormat: return DeriveCustomNumberFormat(baseStyle, operation.Text!);
            case ExcelStyleOperationKind.HorizontalAlignment:
                return DeriveAlignment(baseStyle, alignment => alignment.SetAttribute("horizontal", operation.Text));
            case ExcelStyleOperationKind.VerticalAlignment:
                return DeriveAlignment(baseStyle, alignment => alignment.SetAttribute("vertical", operation.Text));
            case ExcelStyleOperationKind.WrapText:
                return DeriveAlignment(baseStyle, alignment => alignment.SetBooleanAttribute("wrapText", operation.Flag ? true : null));
            case ExcelStyleOperationKind.ShrinkToFit:
                return DeriveAlignment(baseStyle, alignment => alignment.SetBooleanAttribute("shrinkToFit", operation.Flag));
            case ExcelStyleOperationKind.TextRotation:
                return DeriveAlignment(baseStyle, alignment => alignment.SetUInt32Attribute("textRotation", (uint)operation.Number));
            case ExcelStyleOperationKind.Indent:
                return DeriveAlignment(baseStyle, alignment => SetIndent(alignment, (uint)operation.Number));
            case ExcelStyleOperationKind.Locked:
                return DeriveProtection(baseStyle, protection => protection.SetBooleanAttribute("locked", operation.Flag ? null : false));
            case ExcelStyleOperationKind.FormulaHidden:
                return DeriveProtection(baseStyle, protection => protection.SetBooleanAttribute("hidden", operation.Flag ? true : null));
            default:
                throw new InvalidOperationException("Unknown Excel cell style operation.");
        }
    }

    internal OfficeXmlNode CellFormat(uint index) => StyleEntry(Root, "cellXfs", "xf", index);

    internal static OfficeXmlNode StyleEntry(OfficeXmlNode stylesheet, string collection, string name, uint index) {
        if (stylesheet.IsNone) return default;
        List<OfficeXmlNode> entries = Lookup(stylesheet).Entries(collection, name);
        if (index < (uint)entries.Count) return entries[(int)index];
        return default;
    }

    internal static OfficeXmlNode IndexedPalette(OfficeXmlNode stylesheet) =>
        StyleCollection(StyleCollection(stylesheet, "colors"), "indexedColors");

    internal static string? NumberFormatCode(OfficeXmlNode stylesheet, uint id) {
        if (stylesheet.Exists && Lookup(stylesheet).NumberFormatCodes().TryGetValue(id, out string? code)) return code;
        return ExcelBuiltInNumberFormats.GetCode(id);
    }

    // Entries and number format codes listed from a stylesheet tree, kept until the tree is edited. Walking the
    // entries for every cell made reading formatted text or rendering a sheet slow in proportion to its styles.
    private static readonly ConditionalWeakTable<OfficeXmlTree, StrongBox<StyleLookup?>> StyleLookups = new();

    private static StyleLookup Lookup(OfficeXmlNode stylesheet) {
        OfficeXmlTree tree = stylesheet.Tree!;
        StrongBox<StyleLookup?> slot = StyleLookups.GetValue(tree, static _ => new StrongBox<StyleLookup?>());
        StyleLookup? lookup = Volatile.Read(ref slot.Value);
        // The compatibility version picks which alternate content counts as an entry, and is set apart from edits.
        OfficeOpenXmlFileFormatVersion compatibility = CompatibilityVersion(stylesheet);
        if (lookup == null || lookup.Stylesheet != stylesheet || lookup.Version != tree.Version
            || lookup.Compatibility != compatibility) {
            lookup = new StyleLookup(stylesheet, tree.Version, compatibility);
            Volatile.Write(ref slot.Value, lookup);
        }
        return lookup;
    }

    private sealed class StyleLookup {
        private readonly Dictionary<(string, string), List<OfficeXmlNode>> _entries = new();
        private Dictionary<uint, string>? _numberFormatCodes;

        internal StyleLookup(OfficeXmlNode stylesheet, int version, OfficeOpenXmlFileFormatVersion compatibility) {
            Stylesheet = stylesheet;
            Version = version;
            Compatibility = compatibility;
        }

        internal OfficeXmlNode Stylesheet { get; }
        internal int Version { get; }
        internal OfficeOpenXmlFileFormatVersion Compatibility { get; }

        internal List<OfficeXmlNode> Entries(string collection, string name) {
            lock (_entries) {
                if (!_entries.TryGetValue((collection, name), out List<OfficeXmlNode>? entries)) {
                    entries = StyleChildren(StyleCollection(Stylesheet, collection), name).ToList();
                    _entries.Add((collection, name), entries);
                }
                return entries;
            }
        }

        internal Dictionary<uint, string> NumberFormatCodes() {
            lock (_entries) {
                if (_numberFormatCodes == null) {
                    var codes = new Dictionary<uint, string>();
                    foreach (OfficeXmlNode entry in StyleChildren(StyleCollection(Stylesheet, "numFmts"), "numFmt")) {
                        // The first entry with a code wins, as it did for a scan from the start.
                        if (entry.UInt32Attribute("numFmtId") is uint id && entry.Attribute("formatCode") is string code
                            && !codes.ContainsKey(id)) {
                            codes.Add(id, code);
                        }
                    }
                    _numberFormatCodes = codes;
                }
                return _numberFormatCodes;
            }
        }
    }

    internal uint DeriveCellFormat(uint baseStyle, Action<OfficeXmlNode> edit) {
        EnsureStylePrimitives();
        OfficeXmlNode format = CloneCellFormat(baseStyle);
        edit(format);
        OrderStyleAttributes(format, FormatAttributes);
        return FindOrAppend(StyleCollection(Root, "cellXfs"), "xf", format);
    }

    internal OfficeXmlNode CloneCellFormat(uint baseStyle) {
        OfficeXmlNode format = IndexedEntry(StyleCollection(Root, "cellXfs"), "xf", baseStyle);
        return format.Exists ? CloneStyleForEdit(format) : CreateDefaultFormat(cellFormat: true, detached: true);
    }

    internal uint DeriveAlignment(uint baseStyle, Action<OfficeXmlNode> edit) =>
        DeriveCellFormat(baseStyle, format => {
            OfficeXmlNode alignment = StyleCollection(format, "alignment");
            if (alignment.IsNone) alignment = format.AddOrdered(Spreadsheet, "alignment", FormatOrder);
            edit(alignment);
            OrderStyleAttributes(alignment, AlignmentAttributes);
            format.SetBooleanAttribute("applyAlignment", true);
        });

    /// <summary>
    /// Sets the indent level. Excel indents only left, right and distributed text, so a positive indent on text without
    /// an explicit horizontal alignment also aligns it left, as Excel's Increase Indent command does.
    /// </summary>
    internal static void SetIndent(OfficeXmlNode alignment, uint indent) {
        alignment.SetUInt32Attribute("indent", indent == 0U ? null : indent);
        if (indent != 0U && alignment.Attribute("horizontal") is null or "general") alignment.SetAttribute("horizontal", "left");
    }

    /// <summary>
    /// Derives a cell format whose <c>protection</c> element is edited. Attributes left at Excel's defaults (locked,
    /// formula visible) are removed, and so is an element that no longer holds any.
    /// </summary>
    internal uint DeriveProtection(uint baseStyle, Action<OfficeXmlNode> edit) =>
        DeriveCellFormat(baseStyle, format => {
            OfficeXmlNode protection = StyleCollection(format, "protection");
            if (protection.IsNone) protection = format.AddOrdered(Spreadsheet, "protection", FormatOrder);
            edit(protection);
            OrderStyleAttributes(protection, ProtectionAttributes);
            if (!protection.HasAttribute("locked") && !protection.HasAttribute("hidden")) {
                protection.Remove();
                format.RemoveAttribute("applyProtection");
            } else {
                format.SetBooleanAttribute("applyProtection", true);
            }
        });

    internal uint DeriveFont(uint baseStyle, Action<OfficeXmlNode> edit) =>
        DeriveCellFormat(baseStyle, format => {
            uint id = DerivePrimitive(format, "fonts", "font", "fontId", edit);
            format.SetUInt32Attribute("fontId", id);
            format.SetBooleanAttribute("applyFont", true);
        });

    internal uint DeriveBorder(uint baseStyle, Action<OfficeXmlNode> edit) =>
        DeriveCellFormat(baseStyle, format => {
            uint id = DerivePrimitive(format, "borders", "border", "borderId", edit);
            format.SetUInt32Attribute("borderId", id);
            format.SetBooleanAttribute("applyBorder", true);
        });

    private uint DerivePrimitive(OfficeXmlNode format, string collection, string entry, string idAttribute, Action<OfficeXmlNode> edit) {
        OfficeXmlNode table = GetOrAddCollection(collection);
        OfficeXmlNode primitive = IndexedEntry(table, entry, format.UInt32Attribute(idAttribute) ?? 0U);
        primitive = primitive.IsNone
            ? CreateStyleCandidate(entry)
            : CloneStyleForEdit(primitive);
        edit(primitive);
        return FindOrAppend(table, entry, primitive);
    }

    internal uint DeriveFill(uint baseStyle, OfficeXmlNode fill) => DeriveCellFormat(baseStyle, format => {
        format.SetUInt32Attribute("fillId", FindOrAppend(GetOrAddCollection("fills"), "fill", fill));
        format.SetBooleanAttribute("applyFill", true);
    });

    internal OfficeXmlNode SolidFill(ExcelStyleColor color) {
        OfficeXmlNode fill = CreateStyleCandidate("fill");
        OfficeXmlNode pattern = AddStyleElement(fill, "patternFill");
        pattern.SetAttribute("patternType", "solid");
        AddStyleElement(pattern, "fgColor").SetAttribute(color.Attribute, color.Value);
        AddStyleElement(pattern, "bgColor").SetAttribute(color.Attribute, color.Value);
        return fill;
    }

    /// <summary>
    /// A pattern fill: <paramref name="foreground"/> draws the pattern and <paramref name="background"/> fills behind it.
    /// A missing colour is left to Excel's default (automatic pattern colour, no background).
    /// </summary>
    internal OfficeXmlNode PatternFill(string patternType, ExcelStyleColor? foreground, ExcelStyleColor? background) {
        OfficeXmlNode fill = CreateStyleCandidate("fill");
        OfficeXmlNode pattern = AddStyleElement(fill, "patternFill");
        pattern.SetAttribute("patternType", patternType);
        if (foreground is { } fg) AddStyleElement(pattern, "fgColor").SetAttribute(fg.Attribute, fg.Value);
        if (background is { } bg) AddStyleElement(pattern, "bgColor").SetAttribute(bg.Attribute, bg.Value);
        return fill;
    }

    internal OfficeXmlNode GradientFill(ExcelStyleColor start, ExcelStyleColor end, double angle) {
        OfficeXmlNode fill = CreateStyleCandidate("fill");
        OfficeXmlNode gradient = AddStyleElement(fill, "gradientFill");
        gradient.SetAttribute("type", "linear");
        gradient.SetDoubleAttribute("degree", angle);
        GradientStop(gradient, 0, start);
        GradientStop(gradient, 1, end);
        return fill;
    }

    private static void GradientStop(OfficeXmlNode gradient, double position, ExcelStyleColor color) {
        OfficeXmlNode stop = AddStyleElement(gradient, "stop");
        stop.SetDoubleAttribute("position", position);
        AddStyleElement(stop, "color").SetAttribute(color.Attribute, color.Value);
    }

    internal static void SetFontProperty(OfficeXmlNode font, string name, bool enabled, string? value = null) {
        OfficeXmlNode element = enabled ? font.CreateElement(Spreadsheet, name) : default;
        if (value != null && element.Exists) element.SetAttribute("val", value);
        ReplaceStyleChild(font, name, element, FontOrder);
    }

    internal static void SetFontColor(OfficeXmlNode font, ExcelStyleColor color) {
        OfficeXmlNode element = font.CreateElement(Spreadsheet, "color");
        element.SetAttribute(color.Attribute, color.Value);
        ReplaceStyleChild(font, "color", element, FontOrder);
    }

    internal static void SetBorderSide(OfficeXmlNode border, string name, string? style, ExcelStyleColor? color) {
        OfficeXmlNode[] existing = StableBorderChildren(border, name);
        OfficeXmlNode side;
        if (existing.Length == 0) {
            side = InsertBorderSide(border, border.CreateElement(Spreadsheet, name));
        } else {
            side = existing[0];
            for (int index = 1; index < existing.Length; index++) existing[index].Remove();
        }

        side.SetAttribute("style", style);
        OfficeXmlNode[] colors = StableBorderChildren(side, "color");
        if (color is { } replacement) {
            OfficeXmlNode target = colors.Length == 0 ? side.InsertBefore(side.CreateElement(Spreadsheet, "color"), side.FirstChild) : colors[0];
            target.RemoveAttribute("auto");
            target.RemoveAttribute("indexed");
            target.RemoveAttribute("rgb");
            target.RemoveAttribute("theme");
            target.RemoveAttribute("tint");
            target.SetAttribute(replacement.Attribute, replacement.Value);
            for (int index = 1; index < colors.Length; index++) colors[index].Remove();
        } else {
            foreach (OfficeXmlNode previousColor in colors) previousColor.Remove();
        }
    }

    private static OfficeXmlNode[] StableBorderChildren(OfficeXmlNode parent, string name) {
        OfficeXmlNode[] selected = StyleChildren(parent, name).ToArray();
        if (!HasCompatibilityStyleChildren(parent)) return selected;

        for (int ordinal = (int)OfficeOpenXmlFileFormatVersion.Office2007;
                ordinal <= (int)OfficeOpenXmlFileFormatVersion.Microsoft365; ordinal++) {
            if (!StyleChildren(parent, name, (OfficeOpenXmlFileFormatVersion)ordinal).SequenceEqual(selected)) {
                throw new NotSupportedException("Cannot edit an Excel border when its " + name
                    + " elements differ across markup-compatibility branches.");
            }
        }
        return selected;
    }

    private static bool HasNonstandardBorderChildren(OfficeXmlNode border) {
        foreach (OfficeXmlNode child in border.Children()) {
            if (BorderOrder.RankOf(child.NamespaceId, child.LocalName) < 0) return true;
        }
        return false;
    }

    // Order the new edge against effective siblings while retaining their physical compatibility wrappers.
    private static OfficeXmlNode InsertBorderSide(OfficeXmlNode border, OfficeXmlNode side) {
        int rank = BorderOrder.RankOf(side.NamespaceId, side.LocalName);
        if (rank < 0 || !HasNonstandardBorderChildren(border)) return border.InsertOrdered(side, BorderOrder);

        var insertion = FindBorderSideInsertion(border, rank, CompatibilityVersion(border));
        if (HasCompatibilityStyleChildren(border)) {
            for (int ordinal = (int)OfficeOpenXmlFileFormatVersion.Office2007;
                    ordinal <= (int)OfficeOpenXmlFileFormatVersion.Microsoft365; ordinal++) {
                if (FindBorderSideInsertion(border, rank, (OfficeOpenXmlFileFormatVersion)ordinal) != insertion) {
                    throw new NotSupportedException("Cannot insert an Excel border side at different positions across markup-compatibility branches.");
                }
            }
        }
        return insertion.Parent.InsertBefore(side, insertion.Before);
    }

    private static (OfficeXmlNode Parent, OfficeXmlNode Before) FindBorderSideInsertion(
        OfficeXmlNode border, int rank, OfficeOpenXmlFileFormatVersion version) {
        OfficeXmlNode previous = default;
        for (int index = rank - 1; index >= 0 && previous.IsNone; index--) {
            previous = StyleChildren(border, BorderSides[index], version).FirstOrDefault();
        }

        for (int index = rank + 1; index < BorderSides.Length; index++) {
            OfficeXmlNode following = StyleChildren(border, BorderSides[index], version).FirstOrDefault();
            if (following.IsNone) continue;
            OfficeXmlNode anchor = DirectBorderChild(border, following);
            return previous.Exists && DirectBorderChild(border, previous) == anchor
                ? (following.Parent, following)
                : (border, anchor);
        }

        if (previous.Exists) return (border, DirectBorderChild(border, previous).NextSibling);
        foreach (OfficeXmlNode sibling in border.Children()) {
            int siblingRank = BorderOrder.RankOf(sibling.NamespaceId, sibling.LocalName);
            if (siblingRank < 0 || siblingRank > rank) return (border, sibling);
        }
        return (border, default);
    }

    private static OfficeXmlNode DirectBorderChild(OfficeXmlNode border, OfficeXmlNode descendant) {
        while (descendant.Parent != border) descendant = descendant.Parent;
        return descendant;
    }

    private static void ReplaceStyleChild(OfficeXmlNode parent, string name, OfficeXmlNode element, OfficeXmlChildOrder order) {
        OfficeXmlNode[] existing = StyleChildren(parent, name).ToArray();
        if (element.Exists) {
            if (existing.Length > 0) existing[0].Parent.InsertBefore(element, existing[0]);
            else parent.InsertOrdered(element, order);
        }
        foreach (OfficeXmlNode child in existing) child.Remove();
    }

    internal static OfficeXmlNode AddStyleElement(OfficeXmlNode parent, string name) =>
        parent.Append(parent.CreateElement(Spreadsheet, name));

    private OfficeXmlNode IndexedEntry(OfficeXmlNode table, string name, uint index) {
        List<OfficeXmlNode> entries = GetStyleEntries(table, name).Nodes;
        return index < (uint)entries.Count ? entries[(int)index] : default;
    }

    private uint FindOrAppend(OfficeXmlNode table, string name, OfficeXmlNode entry) {
        StyleEntries index = GetStyleEntries(table, name);
        string key = StyleEntryKey(entry);
        if (index.Keys.TryGetValue(key, out uint existing)) return existing;
        uint position = (uint)index.Nodes.Count;
        OfficeXmlNode extension = TerminalExtension(table);
        OfficeXmlNode attached = entry.Tree is { } fragment && fragment != table.Tree && entry.Node == fragment.Root
            && ReferenceEquals(fragment.Namespaces, table.Tree!.Namespaces)
            ? table.InsertFragment(fragment, extension, default)
            : table.InsertBefore(entry, extension);
        index.Nodes.Add(attached);
        index.Keys.Add(key, position);
        table.SetUInt32Attribute("count", position + 1U);
        return position;
    }

    private StyleEntries GetStyleEntries(OfficeXmlNode table, string name) {
        if (!_styleEntries.TryGetValue((table, name), out StyleEntries? entries)) {
            entries = new StyleEntries(StyleChildren(table, name).ToList());
            _styleEntries.Add((table, name), entries);
        }
        return entries;
    }

    private static string StyleEntryKey(OfficeXmlNode entry) {
        if (entry.Is(Spreadsheet, "border")) return Encoding.UTF8.GetString(entry.OuterXmlPreservingMarkup());
        if (entry.Tree is not { } tree || entry.Node != tree.Root) return Encoding.UTF8.GetString(entry.OuterXml());

        // The root of a detached fragment can carry raw gaps; use its element-only form, as for attached entries.
        OfficeXmlTree copy = OfficeXmlTree.CopyElement(tree, entry.Node);
        return copy.WriteElementText(copy.Root);
    }

    private sealed class StyleEntries {
        internal readonly List<OfficeXmlNode> Nodes;
        internal readonly Dictionary<string, uint> Keys = new(StringComparer.Ordinal);

        internal StyleEntries(List<OfficeXmlNode> nodes) {
            Nodes = nodes;
            for (int index = 0; index < nodes.Count; index++) {
                string key = StyleEntryKey(nodes[index]);
                if (!Keys.ContainsKey(key)) Keys.Add(key, (uint)index);
            }
        }
    }

    private static OfficeXmlChildOrder StyleOrder(params string[] names) =>
        new(Enumerable.Repeat(Spreadsheet, names.Length).ToArray(), names, Enumerable.Range(0, names.Length).ToArray());

    private static void OrderStyleAttributes(OfficeXmlNode node, string[] names) {
        var attributes = node.Attributes();
        int previous = -1;
        foreach (var attribute in attributes) {
            if (attribute.NamespaceUri.Length != 0) continue;
            int rank = Array.IndexOf(names, attribute.LocalName);
            if (rank < 0) continue;
            if (rank < previous) {
                foreach (string name in names) node.RemoveAttribute(name);
                foreach (string name in names) {
                    string? value = attributes.FirstOrDefault(attribute => attribute.NamespaceUri.Length == 0 && attribute.LocalName == name).Value;
                    if (value != null) node.SetAttribute(name, value);
                }
                return;
            }
            previous = rank;
        }
    }
}
