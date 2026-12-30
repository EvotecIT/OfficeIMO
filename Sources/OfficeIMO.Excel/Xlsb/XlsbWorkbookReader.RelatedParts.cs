using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Package;

namespace OfficeIMO.Excel.Xlsb;

internal static partial class XlsbWorkbookReader {
    private static void ReadChartSheet(XlsbPackagePartReader parts, string partName, XlsbSheet sheet,
        XlsbImportOptions options, XlsbWorkbook workbook, XlsbRecordReadBudget recordBudget) {
        var records = ReadRecords(parts.ReadPart(partName, options.CancellationToken), options, recordBudget);
        if (records.Count < 2 || records[0].Type != BrtBeginSheet || records[records.Count - 1].Type != BrtEndSheet)
            throw new InvalidDataException($"Chart sheet '{sheet.Name}' lacks its BIFF12 sheet boundaries.");
        foreach (var record in records) {
            options.CancellationToken.ThrowIfCancellationRequested();
            if (record.Type == 651) { // BrtCsProp: flags, tab color, CodeName
                if (sheet.ChartCodeName != null) throw new InvalidDataException("Duplicate chart-sheet properties record.");
                var cursor = new XlsbBinaryCursor(record.Data);
                for (int i = 0; i < 10; i++) cursor.ReadByte();
                sheet.ChartCodeName = cursor.ReadWideString(options);
                if (cursor.Remaining != 0) throw new InvalidDataException("Unexpected chart properties payload.");
                // The host identity is projected; remaining properties stay in the native source.
                PreserveRecord(options, workbook, partName, record);
            } else if (record.Type == 550) { // BrtDrawing
                if (sheet.DrawingRelationshipId != null) throw new InvalidDataException("Duplicate chart-sheet drawing record.");
                var cursor = new XlsbBinaryCursor(record.Data);
                sheet.DrawingRelationshipId = cursor.ReadWideString(options);
                if (cursor.Remaining != 0) throw new InvalidDataException("Unexpected chart drawing payload.");
            } else if (record.Type is not BrtBeginSheet and not BrtEndSheet) {
                PreserveRecord(options, workbook, partName, record);
            }
        }
        if (sheet.DrawingRelationshipId == null || !sheet.Relationships.TryGetValue(sheet.DrawingRelationshipId, out var drawing)
            || drawing.IsExternal || drawing.Type != "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing")
            throw new InvalidDataException($"Chart sheet '{sheet.Name}' lacks its internal drawing relationship.");
        ReadRelatedGraph(parts, XlsbPackagePartReader.ResolveTarget(partName, drawing.Target), options, workbook, 0);
    }

    // A worksheet's BrtDrawing names a relationship to an ordinary DrawingML drawing part; its graph is read like a chart sheet's.
    private static void ReadWorksheetDrawingGraph(XlsbPackagePartReader parts, string partName, XlsbSheet sheet,
        XlsbImportOptions options, XlsbWorkbook workbook) {
        if (sheet.DrawingRelationshipId == null) return;
        if (!sheet.Relationships.TryGetValue(sheet.DrawingRelationshipId, out var drawing)
            || drawing.IsExternal || drawing.Type != "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing")
            throw new InvalidDataException($"Worksheet '{sheet.Name}' refers to a missing or invalid drawing relationship.");
        string drawingPartName = XlsbPackagePartReader.ResolveTarget(partName, drawing.Target);
        if (parts.GetContentType(drawingPartName) != "application/vnd.openxmlformats-officedocument.drawing+xml")
            throw new InvalidDataException($"Worksheet '{sheet.Name}' links a drawing part with an invalid content type.");
        sheet.DrawingPartName = drawingPartName;
        ReadRelatedGraph(parts, drawingPartName, options, workbook, 0);
    }

    private static void ReadVbaProjectGraph(XlsbPackagePartReader parts, string workbookPartName,
        IReadOnlyDictionary<string, XlsbPackageRelationship> relationships, XlsbImportOptions options, XlsbWorkbook workbook) {
        var matches = relationships.Values.Where(item => item.Type == "http://schemas.microsoft.com/office/2006/relationships/vbaProject").ToArray();
        if (matches.Length == 0) return;
        if (matches.Length != 1 || matches[0].IsExternal) throw new InvalidDataException("The XLSB VBA project must have one internal relationship.");
        string partName = XlsbPackagePartReader.ResolveTarget(workbookPartName, matches[0].Target);
        if (parts.GetContentType(partName) != "application/vnd.ms-office.vbaProject") throw new InvalidDataException("Invalid VBA project content type.");
        workbook.VbaProjectPartName = partName;
        ReadRelatedGraph(parts, partName, options, workbook, 0);
    }

    private static void ReadThemeGraph(XlsbPackagePartReader parts, string workbookPartName,
        IReadOnlyDictionary<string, XlsbPackageRelationship> relationships, XlsbImportOptions options, XlsbWorkbook workbook) {
        var matches = relationships.Values.Where(item => item.Type == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme").ToArray();
        if (matches.Length == 0) return;
        if (matches.Length != 1 || matches[0].IsExternal) throw new InvalidDataException("The XLSB theme must have one internal relationship.");
        string partName = XlsbPackagePartReader.ResolveTarget(workbookPartName, matches[0].Target);
        if (parts.GetContentType(partName) != "application/vnd.openxmlformats-officedocument.theme+xml")
            throw new InvalidDataException("Invalid XLSB theme content type.");
        workbook.ThemePartName = partName;
        ReadRelatedGraph(parts, partName, options, workbook, 0);
    }

    // Custom XML data (document properties, content types, add-in state) is plain XML in both formats.
    private static void ReadCustomXmlGraphs(XlsbPackagePartReader parts, string workbookPartName,
        IReadOnlyDictionary<string, XlsbPackageRelationship> relationships, XlsbImportOptions options, XlsbWorkbook workbook) {
        foreach (var relationship in relationships.Values) {
            if (relationship.Type != Write.XlsbWorkbookRelatedPartWriter.CustomXmlRelationshipType || relationship.IsExternal) continue;
            string partName = XlsbPackagePartReader.ResolveTarget(workbookPartName, relationship.Target);
            ReadRelatedGraph(parts, partName, options, workbook, 0);
            workbook.CustomXmlParts.Add(partName);
        }
    }

    /// <summary>Reads the related parts that are the same XML in both formats and that no record names.</summary>
    private static void ReadLinkedParts(XlsbPackagePartReader parts, string ownerPartName, IReadOnlyDictionary<string, XlsbPackageRelationship> relationships,
        string relationshipType, List<(string Id, string PartName)> found, XlsbImportOptions options, XlsbWorkbook workbook) {
        foreach (XlsbPackageRelationship relationship in relationships.Values) {
            if (relationship.Type != relationshipType || relationship.IsExternal) continue;
            string partName = XlsbPackagePartReader.ResolveTarget(ownerPartName, relationship.Target);
            ReadRelatedGraph(parts, partName, options, workbook, 0);
            found.Add((relationship.Id, partName));
        }
    }

    /// <summary>Decodes the links to other workbooks before the formulas that refer to them. A link that can't be decoded stays in its native part.</summary>
    private static void ReadExternalLinks(XlsbPackagePartReader parts, string workbookPartName, IReadOnlyDictionary<string, XlsbPackageRelationship> relationships,
        XlsbImportOptions options, XlsbWorkbook workbook, XlsbRecordReadBudget recordBudget) {
        foreach (string? id in workbook.SupportingLinkIds) {
            if (id == null || workbook.ExternalLinks.Exists(link => link.RelationshipId == id)) continue;
            string partName = workbookPartName;
            try {
                if (!relationships.TryGetValue(id, out XlsbPackageRelationship? relationship) || relationship.IsExternal || relationship.Type != XlsbExternalLinkCodec.RelationshipType) {
                    throw new InvalidDataException($"the relationship '{id}' is missing or of another type.");
                }
                partName = XlsbPackagePartReader.ResolveTarget(workbookPartName, relationship.Target);
                XlsbExternalLink link = XlsbExternalLinkCodec.Read(ReadRecords(parts.ReadPart(partName, options.CancellationToken), options, recordBudget), options);
                link.PartName = partName;
                link.RelationshipId = id;
                link.Number = workbook.ExternalLinks.Count + 1;
                link.Relationships = parts.ReadRelationships(partName, options.CancellationToken).Values.ToArray();
                workbook.ExternalLinks.Add(link);
            } catch (Exception exception) when (exception is InvalidDataException or EndOfStreamException or ArgumentException) {
                workbook.AddDiagnostic(new XlsbImportDiagnostic("xlsb-external-link-preserved", OfficeDiagnosticSeverity.Warning,
                    $"Kept external link part '{partName}' native because it could not be decoded: {exception.Message}", partName));
            }
        }
    }

    private static void ReadPrinterSettings(XlsbPackagePartReader parts, string sheetPartName, XlsbSheet sheet, XlsbImportOptions options, XlsbWorkbook workbook) {
        if (sheet.PageSetup?.PrinterSettingsRelationshipId is not string id) return;
        sheet.PrinterSettingsPartName = XlsbPackagePartReader.ResolveTarget(sheetPartName, sheet.Relationships[id].Target);
        ReadRelatedGraph(parts, sheet.PrinterSettingsPartName, options, workbook, 0);
    }

    private static void ReadHeaderPictures(XlsbPackagePartReader parts, string sheetPartName, XlsbSheet sheet, XlsbImportOptions options, XlsbWorkbook workbook) {
        if (sheet.HeaderPicturesRelationshipId is not string id) return;
        sheet.HeaderPicturesPartName = XlsbPackagePartReader.ResolveTarget(sheetPartName, sheet.Relationships[id].Target);
        ReadRelatedGraph(parts, sheet.HeaderPicturesPartName, options, workbook, 0);
    }

    /// <summary>
    /// Reads which array formulas are dynamic and which cells show an error such as #SPILL!, a picture or linked data. When any of these parts is damaged,
    /// the file still opens, its cells keep the plain value they store, and a save adds nothing to the parts. Cancellation and
    /// the limits of the caller still end the load.
    /// </summary>
    private static void ReadCellMetadata(XlsbPackagePartReader parts, string workbookPartName,
        IReadOnlyDictionary<string, XlsbPackageRelationship> relationships, XlsbImportOptions options, XlsbWorkbook workbook, XlsbRecordReadBudget recordBudget) {
        try {
            var richValues = new List<uint?>();
            if (Find(XlsbCellMetadata.RelationshipType) is string metadata) {
                if (parts.GetContentType(metadata) != XlsbCellMetadata.ContentType) throw new InvalidDataException("The XLSB metadata part has an invalid content type.");
                workbook.MetadataPartName = metadata;
                workbook.HasOtherValueMetadata = XlsbCellMetadata.Read(ReadRecords(parts.ReadPart(metadata, options.CancellationToken), options, recordBudget), options, workbook.DynamicArrayBlocks, richValues, out uint cellBlocks);
                workbook.CellMetadataBlocks = cellBlocks;
            }
            workbook.RichValuesPartName = Find(ExcelPackagePartTypes.Get(ExcelPartKind.RichValues).RelationshipType);
            workbook.RichStructuresPartName = Find(ExcelPackagePartTypes.Get(ExcelPartKind.RichValueStructures).RelationshipType);
            foreach (XlsbPackageRelationship item in relationships.Values.Where(static item => !item.IsExternal && RichValueParts.IsRichValuePart(item.Type))) {
                string name = XlsbPackagePartReader.ResolveTarget(workbookPartName, item.Target);
                ReadRelatedGraph(parts, name, options, workbook, 0);
                workbook.RichValueParts.Add((item.Id, item.Type, name));
            }
            Func<uint, RichValueError?> decode = static _ => throw new InvalidDataException("The XLSB metadata names a rich value, but the workbook has none.");
            if (workbook.RichValuesPartName != null || workbook.RichStructuresPartName != null) {
                OfficeXmlNode values = ReadRichPart(workbook.RichValuesPartName), structures = ReadRichPart(workbook.RichStructuresPartName);
                RichValueErrorLookup.CheckReferences(values, structures, richValues);
                decode = RichValueErrorLookup.CreateDecoder(values, structures);
                if (!RichValueParts.HoldOnlyErrors(workbook.RichValueParts.Select(static part => part.Type), structures)
                    && workbook.RichValueParts.TrueForAll(part => RichValueParts.CanCopy(workbook, part.PartName))) workbook.CarriedRichValues = new List<uint>();
            }

            var positions = new Dictionary<string, uint>(StringComparer.Ordinal);
            // Many blocks can name one rich value.
            var resolved = new Dictionary<uint, uint>();
            foreach (uint? richValue in richValues) {
                uint position = 0;
                if (richValue is uint index && !resolved.TryGetValue(index, out position)) {
                    if (workbook.CarriedRichValues is { } carried) {
                        carried.Add(index);
                        position = (uint)carried.Count;
                    } else if (decode(index) is { IsSelfContained: true } error && !positions.TryGetValue(error.Key, out position)) {
                        workbook.RichErrors.Add(error);
                        positions.Add(error.Key, position = (uint)workbook.RichErrors.Count);
                    }
                    resolved.Add(index, position);
                }
                workbook.ValueMetadataBlocks.Add(position);
            }
            // Errors are projected into new parts, so the display settings stay where they are.
            if (workbook.CarriedRichValues == null) workbook.RichValueParts.RemoveAll(part => part.PartName != workbook.RichValuesPartName && part.PartName != workbook.RichStructuresPartName);
        } catch (Exception exception) when (exception is InvalidDataException or EndOfStreamException or System.Xml.XmlException) {
            workbook.HasUnreadableRichValues = true;
            workbook.CellMetadataBlocks = null;
            workbook.RichErrors.Clear();
            workbook.CarriedRichValues = null;
            workbook.RichValueParts.Clear();
            workbook.ValueMetadataBlocks.Clear();
        }

        string? Find(string type) => relationships.Values.FirstOrDefault(item => item.Type == type && !item.IsExternal) is { } found
            ? XlsbPackagePartReader.ResolveTarget(workbookPartName, found.Target) : null;

        OfficeXmlNode ReadRichPart(string? name) {
            byte[]? content = name == null ? null : workbook.RelatedParts[name].Bytes;
            if (content == null || content.Length > RichValueErrorLookup.MaximumPartBytes) throw new InvalidDataException("A rich value part of the XLSB workbook is missing or too large.");
            return ParseRichData(content);
        }
    }

    internal static OfficeXmlNode ParseRichData(byte[] xml) {
        OfficeXmlTree tree = OfficeXmlTree.Parse(xml, xml.Length, new OfficeXmlNamespaces.Table());
        return new OfficeXmlNode(tree, tree.Root);
    }

    /// <summary>
    /// Decodes the worksheet's Comments part and loads the VML drawing its BrtLegacyDrawing record names, with that
    /// drawing's own related parts, for projection.
    /// </summary>
    private static void ReadComments(XlsbPackagePartReader parts, string sheetPartName, XlsbSheet sheet,
        XlsbImportOptions options, XlsbWorkbook workbook, XlsbRecordReadBudget recordBudget) {
        var matches = sheet.Relationships.Values.Where(item => item.Type == Read.XlsbCommentRelationships.Comments).ToArray();
        if (matches.Length == 0) return;
        if (matches.Length != 1 || matches[0].IsExternal) throw new InvalidDataException($"The XLSB worksheet '{sheet.Name}' must have at most one internal comments relationship.");
        string partName = XlsbPackagePartReader.ResolveTarget(sheetPartName, matches[0].Target);
        if (parts.GetContentType(partName) != Read.XlsbCommentRelationships.CommentsContentType) throw new InvalidDataException($"The XLSB comments part '{partName}' has an invalid content type.");
        if (parts.ReadRelationships(partName, options.CancellationToken).Count != 0) throw new InvalidDataException($"The XLSB comments part '{partName}' must not have relationships.");
        var records = ReadRecords(parts.ReadPart(partName, options.CancellationToken), options, recordBudget);
        XlsbComments comments = Read.XlsbWorksheetCommentReader.Read(records, partName, matches[0].Id);
        if (sheet.LegacyDrawingRelationshipId != null) {
            string vmlPartName = XlsbPackagePartReader.ResolveTarget(sheetPartName, sheet.Relationships[sheet.LegacyDrawingRelationshipId].Target);
            if (parts.GetContentType(vmlPartName) != Read.XlsbCommentRelationships.VmlDrawingContentType) throw new InvalidDataException($"The XLSB VML drawing part '{vmlPartName}' has an invalid content type.");
            ReadRelatedGraph(parts, vmlPartName, options, workbook, 0);
            comments.VmlPartName = vmlPartName;
            comments.VmlRelationshipId = sheet.LegacyDrawingRelationshipId;
        }
        sheet.Comments = comments;
    }

    private static void ReadRelatedGraph(XlsbPackagePartReader parts, string partName,
        XlsbImportOptions options, XlsbWorkbook workbook, int depth) {
        if (workbook.RelatedParts.ContainsKey(partName)) return;
        if (depth > options.MaxRelationshipDepth) throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxRelationshipDepth", options.MaxRelationshipDepth, message: "The XLSB related-part graph exceeds MaxRelationshipDepth.");
        if (workbook.RelatedParts.Count >= options.MaxRelatedParts) throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxRelatedParts", options.MaxRelatedParts, message: "The XLSB related-part graph exceeds MaxRelatedParts.");
        options.CancellationToken.ThrowIfCancellationRequested();
        var relationships = parts.ReadRelationships(partName, options.CancellationToken);
        workbook.RelatedParts.Add(partName, new(parts.GetContentType(partName), parts.ReadPart(partName, options.CancellationToken), relationships));
        foreach (var relationship in relationships.Values) {
            if (!relationship.IsExternal) ReadRelatedGraph(parts, XlsbPackagePartReader.ResolveTarget(partName, relationship.Target), options, workbook, depth + 1);
        }
    }
}
