using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using System.Text;
using System.Xml;
using static OfficeIMO.Excel.ExcelStylesheet;

namespace OfficeIMO.Excel.LegacyXls.Write;

/// <summary>Admits native cell edits when the projected workbook's other contracts remain unchanged.</summary>
internal sealed partial class LegacyXlsPreservationSnapshot {
    private const int Ns = OfficeXmlNamespaces.SpreadsheetML;

    private readonly Dictionary<string, string> _parts;
    private readonly Dictionary<(string Sheet, string Cell), CellValueSnapshot> _cells;
    private readonly LegacyXlsPreservingWorkbook _source;
    private readonly ExcelLegacySheetBindings _bindings;
    private readonly string _sheetBindings;
    private readonly OfficeXmlNode _definedNames;
    private readonly Dictionary<string, HashSet<string>> _partOwners;
    private readonly string _customProperties;
    private readonly string _coreProperties;
    private readonly string _calculation;

    private LegacyXlsPreservationSnapshot(ExcelDocument document, LegacyXlsWorkbook workbook, CancellationToken cancellationToken) {
        _source = new LegacyXlsPreservingWorkbook(workbook, cancellationToken);
        _bindings = new ExcelLegacySheetBindings(document, _source.NativeIndexes);
        OfficeXmlNode workbookRoot = ExcelPartRef.Workbook(document).Root;
        _sheetBindings = MarkupText(workbookRoot.Child(Ns, "sheets"));
        _definedNames = workbookRoot.Child(Ns, "definedNames").Clone();
        _partOwners = CapturePartOwners(document);
        _customProperties = CaptureCustomProperties(document);
        _coreProperties = document.GetLegacyXlsCorePropertiesSnapshot();
        _calculation = CaptureCalculation(document);
        _parts = CaptureParts(document, cancellationToken);
        _cells = CaptureCells(document, cancellationToken);
    }

    internal static LegacyXlsPreservationSnapshot? Capture(ExcelDocument document, LegacyXlsWorkbook workbook, CancellationToken cancellationToken) {
        if (workbook.SourceCompoundFile == null
            || workbook.CompoundFeatureRecords.Any(item => item.Kind == XlsCompoundFeatureRecordKind.DigitalSignature)
            || workbook.ExternalReferences.Any(reference =>
                reference.Kind is LegacyXlsExternalReferenceKind.AddIn or LegacyXlsExternalReferenceKind.DdeOrOle
                || reference.Kind == LegacyXlsExternalReferenceKind.ExternalWorkbook && !workbook.PreserveExternalWorkbookLinks)) return null;
        try { return new LegacyXlsPreservationSnapshot(document, workbook, cancellationToken); }
        catch (NotSupportedException) { return null; }
    }

    internal bool TryCreatePlan(ExcelDocument document, out LegacyXlsPreservationPlan? plan, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        plan = null;
        if (document.GetLegacyXlsCorePropertiesSnapshot() != _coreProperties || CaptureCustomProperties(document) != _customProperties) return false;
        var bindings = _bindings.ReadCurrent(document);
        var renames = _bindings.GetReverseRenames(document);
        bool calculationChanged = _calculation != CaptureCalculation(document);
        bool structureChanged = _sheetBindings != MarkupText(ExcelPartRef.Workbook(document).Root.Child(Ns, "sheets"));
        if (!ValidateDefinedNames(document, bindings, renames)) return false;
        var currentParts = CaptureParts(document, cancellationToken, renames);
        if (!PartsMatch(currentParts, bindings)) return false;
        var currentCells = CaptureCells(document, cancellationToken, renames);
        var changes = new List<LegacyXlsLiteralEdit>();
        var edits = new List<LegacyXlsCellEdit>();
        bool literalOnly = !structureChanged && !calculationChanged;
        var currentSheetUris = new HashSet<string>(bindings.Select(binding => binding.Part.Uri.OriginalString), StringComparer.Ordinal);
        foreach (var key in _cells.Keys.Union(currentCells.Keys)) {
            bool existed = _cells.TryGetValue(key, out var previous);
            bool exists = currentCells.TryGetValue(key, out var current);
            if (existed && exists && current!.Text == previous!.Text && current.Kind == previous.Kind && current.Metadata == previous.Metadata && current.Style == previous.Style && current.Formatting == previous.Formatting) continue;
            if (!exists && !currentSheetUris.Contains(key.Item1)) continue;
            string name = exists ? current!.SheetName : bindings.Single(binding => binding.Part.Uri.OriginalString == key.Item1).Name;
            bool preserveFormula = existed && exists && previous!.CacheMetadata == current!.CacheMetadata
                && (previous.IsFormula && current.IsFormula || previous.Text == current.Text && previous.Kind == current.Kind);
            bool cacheOnly = preserveFormula && previous!.IsFormula && previous.Style == current!.Style;
            edits.Add(new LegacyXlsCellEdit(name, key.Item2, exists ? (ExcelGridCell)current!.Cell.Clone() : null,
                cacheOnly, preserveFormula, existed && exists && previous!.Style == current!.Style));
            if (!existed || !exists || previous!.Metadata != current!.Metadata || previous.Style != current.Style || previous.IsFormula || current.IsFormula || current.Formatting.Length != 0) { literalOnly = false; continue; }
            var change = new LegacyXlsLiteralEdit(name, key.Item2, current.Text, current.Kind);
            if (!_source.CanApply(change)) literalOnly = false;
            changes.Add(change);
        }
        plan = new LegacyXlsPreservationPlan(_source, document, edits, literalOnly ? changes : null, structureChanged ? bindings : null, calculationChanged);
        return true;
    }

    private static string CaptureCalculation(ExcelDocument document) =>
        MarkupText(ExcelPartRef.Workbook(document).Root.Child(Ns, "calcPr")) +
        string.Join("\0", document.Sheets.Select(sheet => ExcelPartRef.Worksheet(sheet))
            .Select(part => (part.Name, Calculation: part.Root.Child(Ns, "sheetCalcPr")))
            .Where(item => item.Calculation.Exists).OrderBy(item => item.Name, StringComparer.Ordinal)
            .Select(item => item.Name + MarkupText(item.Calculation)));

    // Compare values rather than a dirty flag: import can populate pending properties before this baseline.
    private static string CaptureCustomProperties(ExcelDocument document) {
        const string customProperties = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";
        OfficeXmlNode root = ExcelGridMarkup.Parse("<Properties xmlns='" + customProperties + "'/>");
        return string.Join("\0", document.CustomPropertyStore.Entries.OrderBy(item => item.Key, StringComparer.Ordinal)
            .Select(item => MarkupText(item.Value.CreateXmlNode(item.Key, root)) + "\0" +
                (item.Value.Property.PropertyType == OfficeCustomPropertyType.DateTime
                    ? Convert.ToDateTime(item.Value.Property.RawValue, System.Globalization.CultureInfo.InvariantCulture)
                        .ToUniversalTime().ToString("O", System.Globalization.CultureInfo.InvariantCulture)
                    : string.Empty)));
    }

    private static string MarkupText(OfficeXmlNode node) =>
        node.IsNone ? string.Empty : Encoding.UTF8.GetString(node.OuterXmlPreservingMarkup());

    private static Dictionary<string, string> CaptureParts(ExcelDocument document, CancellationToken cancellationToken, IReadOnlyDictionary<string, string>? renames = null) {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        var visited = new HashSet<ExcelPartRef>();
        var queue = new Queue<ExcelPartRef>(document.ReadPackageRootParts());
        while (queue.Count != 0) {
            cancellationToken.ThrowIfCancellationRequested();
            ExcelPartRef part = queue.Dequeue();
            if (!visited.Add(part)) continue;
            foreach (var item in part.Parts) queue.Enqueue(item.Part);
            if (part.Kind is ExcelPartKind.SharedStrings or ExcelPartKind.WorkbookStyles) continue;
            ExcelWorksheetGrid? grid = part.Kind == ExcelPartKind.Worksheet ? document.GetWorksheetForPart(part).GetOrCreateSheetData() : null;
            OfficeXmlNode root = part.Root;
            result.Add(part.Name, ExcelPackagePartFingerprint.Compute(part,
                writeContent: root.IsNone ? null : writer => {
                    if (part.Kind == ExcelPartKind.Worksheet) WriteWorksheetMetadata(writer, root, grid!, cancellationToken, renames);
                    else {
                        OfficeXmlNode copy = ExcelPackageReferenceNormalizer.Copy(root, renames);
                        if (part.Kind == ExcelPartKind.Workbook) {
                            copy.Child(Ns, "sheets").Remove();
                            copy.Child(Ns, "definedNames").Remove();
                            copy.Child(Ns, "calcPr").Remove();
                        }
                        ExcelPartRef.WriteMarkup(copy, writer);
                    }
                }, includeChildPart: child => part.Kind != ExcelPartKind.Workbook || child.Kind != ExcelPartKind.Worksheet));
        }
        return result;
    }

    private static void WriteWorksheetMetadata(XmlWriter writer, OfficeXmlNode worksheet, ExcelWorksheetGrid grid, CancellationToken cancellationToken, IReadOnlyDictionary<string, string>? renames) {
        writer.WriteStartElement("worksheetSnapshot"); WriteAttributes(writer, worksheet);
        ExcelPartRef.WriteMaterializedChildren(worksheet, writer, child => {
            if (child.Is(Ns, "sheetCalcPr")) return;
            if (!child.Is(Ns, "sheetData")) {
                ExcelPartRef.WriteMarkup(ExcelPackageReferenceNormalizer.Copy(child, renames), writer);
                return;
            }
            writer.WriteStartElement("data");
            WriteAttributes(writer, child);
            foreach (ExcelGridRow row in grid.Rows) {
                cancellationToken.ThrowIfCancellationRequested();
                OfficeXmlNode metadata = row.Markup.Clone();
                for (OfficeXmlNode childNode = metadata.FirstChild; childNode.Exists;) {
                    OfficeXmlNode next = childNode.NextSibling;
                    if (childNode.Is(OfficeXmlNamespaces.SpreadsheetML, "c")) childNode.Remove();
                    childNode = next;
                }
                metadata.RemoveAttribute("r");
                metadata.RemoveAttribute("spans");
                if (metadata.HasAttributes || metadata.FirstChild.Exists) {
                    metadata.SetUInt32Attribute("r", row.RowIndex);
                    writer.WriteRaw(Encoding.UTF8.GetString(metadata.OuterXmlPreservingMarkup()));
                }
            }
            writer.WriteEndElement();
        });
        writer.WriteEndElement();
    }

    private static void WriteAttributes(XmlWriter writer, OfficeXmlNode element) {
        foreach (var attribute in element.Attributes().OrderBy(item => item.NamespaceUri, StringComparer.Ordinal).ThenBy(item => item.LocalName, StringComparer.Ordinal)) {
            writer.WriteStartElement("attribute"); writer.WriteAttributeString("namespace", attribute.NamespaceUri);
            writer.WriteAttributeString("name", attribute.LocalName); writer.WriteAttributeString("value", attribute.Value); writer.WriteEndElement();
        }
    }

    private static Dictionary<(string, string), CellValueSnapshot> CaptureCells(ExcelDocument document, CancellationToken cancellationToken, IReadOnlyDictionary<string, string>? renames = null) {
        var cells = new Dictionary<(string, string), CellValueSnapshot>();
        ExcelPartRef workbook = ExcelPartRef.Workbook(document);
        using var sharedText = SharedStringCache.Build(workbook, new ExcelReaderOptions());
        List<OfficeXmlNode> sharedItems = workbook.WorkbookSharedStrings.Root.Children(Ns, "si").ToList();
        var formats = new Dictionary<int, string>();
        OfficeXmlNode stylesheet = ExcelDocument.ReadWorkbookStyles(workbook, cancellationToken);
        var styles = new Dictionary<uint, string>();
        string Style(uint index) {
            if (!styles.TryGetValue(index, out string? value)) {
                styles.Add(index, value = CaptureStyle(stylesheet, index));
            }
            return value;
        }
        foreach (var sheet in document.Sheets) {
            string partName = ExcelPartRef.Worksheet(sheet).Name;
            foreach (var cell in ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())) {
                cancellationToken.ThrowIfCancellationRequested();
                LegacyXlsWritePreflight.ValidateCellScalars(sheet, cell.Markup);
                string address = cell.Reference ?? throw new NotSupportedException("Native XLS preservation requires explicit cell addresses.");
                var type = cell.ValueType;
                string kind = type == ExcelCellValueType.SharedString || type == ExcelCellValueType.InlineString || type == ExcelCellValueType.String ? "text"
                    : type == ExcelCellValueType.Boolean ? "boolean" : type == ExcelCellValueType.Error ? "error" : type == ExcelCellValueType.Date ? "date" : "number";
                cells.Add((partName, address), new CellValueSnapshot(type == ExcelCellValueType.SharedString && int.TryParse(cell.ValueText, out int stringIndex) ? sharedText.Get(stringIndex) ?? string.Empty : sheet.GetCellText(cell), kind, cell.CellFormula != null, GetTextFormatting(cell, sharedItems, formats), CaptureCellMetadata(NormalizeCellReferences(cell, renames)), Style(cell.StyleIndex ?? 0), cell, sheet.Name, CaptureFormulaCacheMetadata(NormalizeCellReferences(cell, renames))));
            }
        }
        return cells;
    }

    private static string GetTextFormatting(ExcelGridCell cell, IReadOnlyList<OfficeXmlNode> sharedItems, Dictionary<int, string> formats) {
        OfficeXmlNode value = cell.InlineString;
        int? sharedIndex = null;
        if (cell.ValueType == ExcelCellValueType.SharedString && int.TryParse(cell.ValueText, out int index) && index >= 0 && index < sharedItems.Count) {
            if (formats.TryGetValue(index, out string? existing)) return existing;
            sharedIndex = index;
            value = ExcelGridMarkup.Parse(MarkupText(sharedItems[index]));
        }
        if (value.IsNone) return string.Empty;
        const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        var result = new StringBuilder();
        foreach (OfficeXmlNode child in value.Children()) {
            if (child.Is(spreadsheet, "t")) continue;
            OfficeXmlNode clone = child.Clone();
            foreach (OfficeXmlNode text in clone.Descendants(spreadsheet, "t")) text.Remove();
            result.Append(Encoding.UTF8.GetString(clone.OuterXmlPreservingMarkup()));
        }
        string format = result.ToString();
        if (sharedIndex.HasValue) formats[sharedIndex.Value] = format;
        return format;
    }

    private static string CaptureStyle(OfficeXmlNode stylesheet, uint index) {
        OfficeXmlNode format = StyleEntry(stylesheet, "cellXfs", "xf", index);
        if (format.IsNone) return string.Empty;

        OfficeXmlNode parent = StyleEntry(stylesheet, "cellStyleXfs", "xf", format.ReadUInt32Attribute("xfId") ?? 0U);
        var result = new StringBuilder();
        AppendFormat(format);
        if (parent.Exists) AppendFormat(parent);
        return result.ToString();

        void AppendFormat(OfficeXmlNode xf) {
            AppendMarkup(xf);
            AppendMarkup(StyleEntry(stylesheet, "fonts", "font", xf.ReadUInt32Attribute("fontId") ?? 0U));
            AppendMarkup(StyleEntry(stylesheet, "fills", "fill", xf.ReadUInt32Attribute("fillId") ?? 0U));
            AppendMarkup(StyleEntry(stylesheet, "borders", "border", xf.ReadUInt32Attribute("borderId") ?? 0U));
            uint? numberFormatId = xf.ReadUInt32Attribute("numFmtId");
            AppendMarkup(StyleChildren(StyleCollection(stylesheet, "numFmts"), "numFmt")
                .FirstOrDefault(item => item.ReadUInt32Attribute("numFmtId") == numberFormatId));
        }

        void AppendMarkup(OfficeXmlNode node) {
            if (node.Exists) result.Append(Encoding.UTF8.GetString(node.OuterXmlPreservingMarkup()));
        }
    }

    private static ExcelGridCell NormalizeCellReferences(ExcelGridCell cell, IReadOnlyDictionary<string, string>? names) {
        if (names == null || names.Count == 0 || cell.CellFormula == null) return cell;
        ExcelGridCell copy = cell.Clone();
        ExcelGridFormula formula = copy.CellFormula!;
        formula.Text = ExcelDocument.ReplaceSheetNameReferences(formula.Text, names);
        return copy;
    }

    private static string CaptureCellMetadata(ExcelGridCell cell) {
        var clone = cell.Clone(); clone.ValueText = null; clone.InlineString = default; clone.ValueType = null;
        return Encoding.UTF8.GetString(clone.Markup.OuterXmlPreservingMarkup());
    }

    private static string CaptureFormulaCacheMetadata(ExcelGridCell cell) {
        var clone = cell.Clone(); clone.ValueText = null; clone.InlineString = default; clone.ValueType = null; clone.ValueMetadataIndex = null; clone.StyleIndex = null;
        if (clone.CellFormula != null) clone.CellFormula.CalculateCell = null;
        return Encoding.UTF8.GetString(clone.Markup.OuterXmlPreservingMarkup());
    }

    private sealed record CellValueSnapshot(string Text, string Kind, bool IsFormula, string Formatting, string Metadata, string Style, ExcelGridCell Cell, string SheetName, string CacheMetadata);
}

internal sealed record LegacyXlsLiteralEdit(string Sheet, string Cell, string Text, string Kind);

internal sealed class LegacyXlsPreservationPlan {
    private readonly LegacyXlsPreservingWorkbook _source;
    private readonly ExcelDocument _document;
    private readonly IReadOnlyList<LegacyXlsLiteralEdit>? _changes;
    private readonly IReadOnlyList<LegacyXlsCellEdit> _edits;
    private readonly IReadOnlyList<ExcelLegacySheetBindings.Binding>? _bindings;
    private readonly bool _calculationChanged;
    internal LegacyXlsPreservationPlan(LegacyXlsPreservingWorkbook source, ExcelDocument document, IReadOnlyList<LegacyXlsCellEdit> edits,
        IReadOnlyList<LegacyXlsLiteralEdit>? changes, IReadOnlyList<ExcelLegacySheetBindings.Binding>? bindings, bool calculationChanged) {
        _source = source; _document = document; _edits = edits; _changes = changes; _bindings = bindings; _calculationChanged = calculationChanged;
    }
    internal byte[] Write(byte[]? filePass, long maximumBytes, CancellationToken token, ExcelNativeCalculationPolicy calculation = default) =>
        _changes != null && !calculation.ClearCachedResults && !calculation.RecalculateOnOpen ? _source.Write(_changes, filePass, maximumBytes, token)
            : _source.WriteEdits(_document, _edits, filePass, maximumBytes, token, bindings: _bindings, calculationChanged: _calculationChanged, calculation: calculation);
    internal byte[] WriteEncrypted(byte[] filePass, Func<byte[], byte[]> encrypt, long maximumBytes, ExcelNativeCalculationPolicy calculation = default) {
        return _changes != null && !calculation.ClearCachedResults && !calculation.RecalculateOnOpen
            ? _source.Write(_changes, filePass, maximumBytes, CancellationToken.None, encrypt)
            : _source.WriteEdits(_document, _edits, filePass, maximumBytes, CancellationToken.None, encrypt, _bindings, _calculationChanged, calculation);
    }
}
