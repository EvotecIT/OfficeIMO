using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.SpreadsheetXml.SpreadsheetXmlContext;

namespace OfficeIMO.Excel.SpreadsheetXml;

internal static class SpreadsheetXmlWriter {
    private const int Ns = OfficeXmlNamespaces.SpreadsheetML;
    private const string RelationshipPrefix = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;

    private static bool IsSpreadsheetElement(OfficeXmlNode node, params string[] names) =>
        node.NamespaceId == Ns && names.Contains(node.LocalName);
    internal static OfficeConversionResult<byte[], ExcelSpreadsheetXmlReport> Write(byte[] input, ExcelSpreadsheetXmlOptions options, long sourceMaxCharactersInPart) {
        if (input.Length > options.MaxInputBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxInputBytes", options.MaxInputBytes, message: "Workbook snapshot exceeds MaxInputBytes.");
        SpreadsheetXmlSnapshotPreflight validation = SpreadsheetXmlSnapshotPreflight.Validate(input, options, sourceMaxCharactersInPart);
        using var source = new MemoryStream(input, writable: false);
        using OfficeOpcPackage package = OfficeOpcPackage.Open(source, leaveOpen: true);
        using var snapshot = new SpreadsheetXmlPackage(package, validation);
        OfficeXmlNode workbook = snapshot.Read(snapshot.WorkbookName);
        var context = new SpreadsheetXmlContext(options);
        OfficeXmlNode stylesheet = snapshot.Styles();
        var colors = new SpreadsheetXmlColors(stylesheet, snapshot.ColorScheme());
        var styles = SpreadsheetXmlStyles.Export(stylesheet, colors, context);
        List<OfficeXmlNode> sheets = workbook.Child(Ns, "sheets").Children(Ns, "sheet").ToList();
        if (sheets.Count == 0) throw new InvalidDataException("Workbook has no worksheets.");
        if (sheets.Count > options.MaxWorksheets) throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, nameof(options.MaxWorksheets), options.MaxWorksheets, message: "The workbook exceeds MaxWorksheets.");
        foreach (OfficeXmlNode child in workbook.Children()) {
            if (!IsSpreadsheetElement(child, "sheets", "workbookPr", "bookViews", "calcPr", "definedNames"))
                context.Omitted("workbook " + child.LocalName);
        }

        OfficeXmlNode properties = workbook.Child(Ns, "workbookPr");
        if (properties.Exists) context.InspectAttributes(properties, "date1904");
        if (workbook.Child(Ns, "calcPr").HasAttributes) context.Omitted("workbook calculation settings");
        if (workbook.Child(Ns, "bookViews").Children().ToList().Any(view => view.HasAttributes)) context.Omitted("workbook views");
        if (snapshot.HasCoreProperties()) context.Omitted("core document properties");
        IReadOnlyList<OfficeOpcRelationship> workbookRelationships = snapshot.Relationships(snapshot.WorkbookName);
        foreach (OfficeOpcRelationship relation in workbookRelationships) {
            if (relation.TargetPartName is { } name
                && relation.Type is not (RelationshipPrefix + "worksheet" or RelationshipPrefix + "styles"
                    or RelationshipPrefix + "sharedStrings" or RelationshipPrefix + "theme" or RelationshipPrefix + "calcChain"))
                context.Omitted("package part " + snapshot.ContentType(name));
        }
        if (snapshot.RelatedPart(null, "extended-properties") != null || snapshot.RelatedPart(null, "custom-properties") != null)
            context.Omitted("extended or custom document properties");
        using var output = new OfficeBoundedMemoryStream(options.MaxOutputBytes);
        using (var writer = XmlWriter.Create(output, new XmlWriterSettings {
            Encoding = new UTF8Encoding(false), CloseOutput = false, NewLineHandling = NewLineHandling.Entitize
        })) {
            writer.WriteStartDocument();
            writer.WriteStartElement("Workbook", Ss.NamespaceName);
            writer.WriteAttributeString("xmlns", "ss", null, Ss.NamespaceName);
            writer.WriteAttributeString("xmlns", "x", null, X.NamespaceName);
            if (properties.BooleanAttribute("date1904") == true) {
                writer.WriteStartElement("x", "ExcelWorkbook", X.NamespaceName);
                writer.WriteElementString("x", "Date1904", X.NamespaceName, string.Empty);
                writer.WriteEndElement();
            }
            writer.WriteStartElement("Styles", Ss.NamespaceName);
            for (int index = 0; index < styles.Count; index++) {
                styles[index].WriteTo(writer);
            }
            writer.WriteEndElement();
            SpreadsheetXmlMetadata.WriteNames(writer, workbook, null, context);
            var strings = snapshot.Read(snapshot.RelatedPart(snapshot.WorkbookName, "sharedStrings")).Children(Ns, "si").ToList();
            var worksheets = workbookRelationships.Where(item => item.Type == RelationshipPrefix + "worksheet")
                .ToDictionary(item => item.Id, item => item.TargetPartName, StringComparer.Ordinal);
            for (int index = 0; index < sheets.Count; index++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                OfficeXmlNode sheet = sheets[index];
                string name = sheet.Attribute("name") ?? string.Empty;
                string? id = sheet.Attribute(OfficeXmlNamespaces.Relationships, "id");
                string? partName = id != null && worksheets.TryGetValue(id, out string? target) ? target : null;
                OfficeXmlNode worksheet = snapshot.Read(partName);
                if (partName != null && !worksheet.Is(Ns, "worksheet"))
                    throw new InvalidDataException("A worksheet relationship does not target worksheet markup.");
                writer.WriteStartElement("Worksheet", Ss.NamespaceName);
                Attribute(writer, "Name", name);
                if (worksheet.Child(Ns, "sheetProtection").BooleanAttribute("sheet") == true) Attribute(writer, "Protected", "1");
                if (worksheet.Child(Ns, "sheetViews").Child(Ns, "sheetView").BooleanAttribute("rightToLeft") == true)
                    Attribute(writer, "RightToLeft", "1");
                SpreadsheetXmlMetadata.WriteNames(writer, workbook, (uint)index, context);
                if (partName == null) {
                    context.Omitted("non-worksheet sheet " + name);
                    writer.WriteStartElement("Table", Ss.NamespaceName);
                    writer.WriteEndElement();
                } else {
                    WriteTable(writer, snapshot, worksheet, partName, stylesheet, strings, styles.Count - 1, colors, context);
                }
                SpreadsheetXmlOptionsCodec.Write(writer, sheet, worksheet, context);
                writer.WriteEndElement();
            }
            writer.WriteEndElement(); writer.WriteEndDocument();
        }
        return new(output.ToArray(), context.Report());
    }

    private static void WriteTable(XmlWriter writer, SpreadsheetXmlPackage snapshot, OfficeXmlNode worksheet,
        string partName, OfficeXmlNode stylesheet, IReadOnlyList<OfficeXmlNode> strings, int styleCount,
        SpreadsheetXmlColors colors, SpreadsheetXmlContext context) {
        SpreadsheetXmlOptionsCodec.InspectNested(worksheet, context);
        foreach (OfficeXmlNode child in worksheet.Children()) {
            if (!IsSpreadsheetElement(child, "sheetData", "dimension", "sheetViews", "sheetFormatPr", "cols", "mergeCells",
                "hyperlinks", "legacyDrawing", "pageMargins", "pageSetup", "printOptions", "headerFooter", "sheetPr", "sheetProtection"))
                context.Omitted("worksheet " + child.LocalName);

            if (child.Is(Ns, "sheetViews") && child.Children(Ns, "sheetView").ToList().Any(view =>
                    view.Attributes().Any(attribute => attribute.LocalName is not ("workbookViewId" or "showGridLines" or "showRowColHeaders" or "zoomScale" or "tabSelected" or "rightToLeft"))))
                context.Omitted("worksheet view settings");
        }

        IReadOnlyList<OfficeOpcRelationship> relationships = snapshot.Relationships(partName);
        foreach (OfficeOpcRelationship relation in relationships) {
            if (relation.TargetPartName is { } target && relation.Type is not (RelationshipPrefix + "comments" or RelationshipPrefix + "vmlDrawing"))
                context.Omitted("worksheet part " + snapshot.ContentType(target));
        }
        if (relationships.Any(relation => relation.IsExternal && relation.Type != RelationshipPrefix + "hyperlink"))
            context.Omitted("worksheet external relationships");
        writer.WriteStartElement("Table", Ss.NamespaceName);
        SpreadsheetXmlGeometry.WriteColumns(writer, worksheet, stylesheet, styleCount, context);
        var metadata = SpreadsheetXmlMetadata.WriteCellMetadata(snapshot, worksheet, partName, relationships, colors, context);
        var merges = SpreadsheetXmlMerges.Build(worksheet, metadata.Keys, context, out var rows);
        var columnStyles = new uint?[257];
        foreach (OfficeXmlNode definition in worksheet.Child(Ns, "cols").Children(Ns, "col")) {
            if (definition.UInt32Attribute("style") is uint style) {
                for (uint index = definition.UInt32Attribute("min") ?? 1; index <= Math.Min(256, definition.UInt32Attribute("max") ?? 256); index++)
                    columnStyles[index] = style;
            }
        }

        foreach (SpreadsheetXmlMerges.ExportRow source in rows) {
            context.Options.CancellationToken.ThrowIfCancellationRequested();
            OfficeXmlNode row = source.Element;
            int rowIndex = source.Index;
            writer.WriteStartElement("Row", Ss.NamespaceName);
            Attribute(writer, "Index", rowIndex.ToString(CultureInfo.InvariantCulture));
            context.InspectAttributes(row, "r", "ht", "customHeight", "hidden", "spans", "s", "customFormat");
            if (row.BooleanAttribute("hidden") == true) Attribute(writer, "Hidden", "1");
            if (row.DoubleAttribute("ht") is double height && (height != 0 || row.BooleanAttribute("customHeight") == true))
                Attribute(writer, "Height", OfficeRoundTripText.Format(height, CultureInfo.InvariantCulture));
            uint? rowStyle = row.UInt32Attribute("s");
            if (rowStyle is uint format) {
                if (format >= styleCount) throw new InvalidDataException("Invalid row style.");
                Attribute(writer, "StyleID", SpreadsheetXmlStyles.StyleId(format));
            }
            if (row.UInt32Attribute("outlineLevel") > 0) context.Omitted("row outlining");

            foreach (KeyValuePair<int, OfficeXmlNode> item in source.Cells) {
                int column = item.Key;
                OfficeXmlNode cell = item.Value;
                context.InspectAttributes(cell, "r", "s", "t");
                writer.WriteStartElement("Cell", Ss.NamespaceName); Attribute(writer, "Index", column.ToString(CultureInfo.InvariantCulture));
                uint? explicitStyle = cell.UInt32Attribute("s");
                uint style = explicitStyle ?? 0;
                if (style >= styleCount) throw new InvalidDataException("Cell refers to a missing style.");
                if (explicitStyle != null || rowStyle == null && columnStyles[column] == null)
                    Attribute(writer, "StyleID", SpreadsheetXmlStyles.StyleId(style));
                if (cell.Child(Ns, "f") is { Exists: true } formulaNode) {
                    context.InspectAttributes(formulaNode, "t");
                    if (formulaNode.Attribute("t") is not (null or "normal")) {
                        context.Omitted("shared, array or data-table formula structures");
                    } else {
                        string formula = formulaNode.InnerText;
                        if (formula.Length > 8192) throw new InvalidDataException("Formula exceeds XML Spreadsheet's supported length.");
                        var syntax = ExcelFormulaSyntaxTree.Parse(formula);
                        if (syntax.Nodes.OfType<ExcelFormulaStructuredReferenceSyntax>().Any()) context.Omitted("table-structured formula expressions");
                        else Attribute(writer, "Formula", "=" + syntax.ConvertReferences(ExcelReferenceStyle.R1C1, rowIndex, column));
                    }
                }
                string reference = ExcelA1.CellReference(rowIndex, column);
                if (merges.TryGetValue(reference, out var merge)) {
                    if (merge.across > 0) Attribute(writer, "MergeAcross", merge.across.ToString(CultureInfo.InvariantCulture));
                    if (merge.down > 0) Attribute(writer, "MergeDown", merge.down.ToString(CultureInfo.InvariantCulture));
                }
                if (metadata.TryGetValue(reference, out var extra))
                    foreach (var attribute in extra.Attributes()) writer.WriteAttributeString(attribute.Name.Namespace == X ? "x" : "ss", attribute.Name.LocalName, attribute.Name.NamespaceName, attribute.Value);
                WriteValue(writer, cell, strings, colors, context);
                if (extra != null) foreach (var child in extra.Elements()) child.WriteTo(writer);
                writer.WriteEndElement();
            }
            writer.WriteEndElement();
        }
        writer.WriteEndElement();
    }

    private static void WriteValue(XmlWriter writer, OfficeXmlNode cell, IReadOnlyList<OfficeXmlNode> strings,
        SpreadsheetXmlColors colors, SpreadsheetXmlContext context) {
        string? value = cell.ChildText(Ns, "v");
        string type = "Number";
        OfficeXmlNode rich = default;
        switch (cell.Attribute("t")) {
            case "s":
                if (!int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int index) || index < 0 || index >= strings.Count)
                    throw new InvalidDataException("Invalid shared string index.");
                rich = strings[index];
                value = VisibleText(rich, context);
                type = "String";
                break;
            case "inlineStr":
                rich = cell.Child(Ns, "is");
                value = VisibleText(rich, context);
                type = "String";
                break;
            case "str":
                value = value == null ? null : Utilities.ExcelSanitizer.DecodeXString(value);
                type = "String";
                break;
            case "b": type = "Boolean"; break;
            case "e": type = "Error"; break;
            case "d": type = "DateTime"; break;
        }
        if (value == null) return;
        if (value.Length > 32767) throw new InvalidDataException("Cell value exceeds Excel's text limit.");
        if (type == "String") VerifyText(value);
        if (type == "Number" && (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
                || double.IsNaN(number) || double.IsInfinity(number))) throw new InvalidDataException("Invalid numeric cell value.");
        if (type == "Boolean" && value != "0" && value != "1") throw new InvalidDataException("Invalid Boolean cell value.");
        writer.WriteStartElement("Data", Ss.NamespaceName); Attribute(writer, "Type", type);
        if (type == "String") writer.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve");
        if (rich.Child(Ns, "r").Exists) SpreadsheetXmlRichText.Write(writer, rich, colors, context);
        else writer.WriteString(value);
        writer.WriteEndElement();
    }

    private static string VisibleText(OfficeXmlNode source, SpreadsheetXmlContext context) {
        if (source.Child(Ns, "rPh").Exists) context.Omitted("phonetic guidance");
        var text = new StringBuilder();
        foreach (OfficeXmlNode child in source.Children()) {
            if (child.Is(Ns, "t")) text.Append(Utilities.ExcelSanitizer.DecodeXString(child.InnerText));
            else if (child.Is(Ns, "r")) {
                foreach (OfficeXmlNode run in child.Children(Ns, "t")) text.Append(Utilities.ExcelSanitizer.DecodeXString(run.InnerText));
            }
        }
        return text.ToString();
    }

    /// <summary>XML Spreadsheet has no xstring escape mechanism for XML-illegal semantic text.</summary>
    internal static void VerifyText(string value) {
        try { XmlConvert.VerifyXmlChars(value); }
        catch (XmlException exception) {
            throw new InvalidDataException("XML Spreadsheet cannot represent cell text containing XML-illegal characters or isolated surrogate units.", exception);
        }
    }

    private static void Attribute(XmlWriter writer, string name, string value) => writer.WriteAttributeString("ss", name, Ss.NamespaceName, value);
}
