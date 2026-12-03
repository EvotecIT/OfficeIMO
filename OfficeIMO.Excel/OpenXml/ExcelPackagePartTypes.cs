namespace OfficeIMO.Excel.OpenXml {
    /// <summary>
    /// How a new part of one kind is named and typed: the folder relative to the part it is added to, the file name
    /// before its sequence number, whether the first part of the kind is numbered, its extension, its content type when
    /// the kind has a fixed one, and its relationship type.
    /// </summary>
    internal sealed class ExcelPackagePartType {
        internal ExcelPackagePartType(ExcelPartKind kind, string folder, string name, bool numberFirst, string extension,
            string? contentType, string relationshipType) {
            Kind = kind;
            Folder = folder;
            Name = name;
            NumberFirst = numberFirst;
            Extension = extension;
            ContentType = contentType;
            RelationshipType = relationshipType;
        }

        internal ExcelPartKind Kind { get; }
        internal string Folder { get; }
        internal string Name { get; }
        internal bool NumberFirst { get; }
        internal string Extension { get; }
        internal string? ContentType { get; }
        internal string RelationshipType { get; }
    }

    /// <summary>The part kinds the workbook package adds, named as Office and earlier OfficeIMO versions name them.</summary>
    internal static class ExcelPackagePartTypes {
        private const string Officedocument = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        private const string SpreadsheetMl = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
        private const string DrawingMl = "application/vnd.openxmlformats-officedocument.drawingml.";

        internal const string WorkbookContentType = SpreadsheetMl + "sheet.main+xml";
        internal const string TemplateContentType = SpreadsheetMl + "template.main+xml";
        internal const string MacroEnabledWorkbookContentType = "application/vnd.ms-excel.sheet.macroEnabled.main+xml";
        internal const string MacroEnabledTemplateContentType = "application/vnd.ms-excel.template.macroEnabled.main+xml";
        internal const string AddInContentType = "application/vnd.ms-excel.addin.macroEnabled.main+xml";
        internal const string OfficeDocumentRelationshipType = Officedocument + "officeDocument";
        internal const string HyperlinkRelationshipType = Officedocument + "hyperlink";
        internal const string CorePropertiesRelationshipType = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
        internal const string DigitalSignatureOriginRelationshipType = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin";
        internal const string DigitalSignatureRelationshipType = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature";
        internal const string ThumbnailRelationshipType = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail";

        private static readonly ExcelPackagePartType[] Types = {
            new(ExcelPartKind.Workbook, "xl", "workbook", false, ".xml", WorkbookContentType, OfficeDocumentRelationshipType),
            new(ExcelPartKind.Worksheet, "worksheets", "sheet", true, ".xml", SpreadsheetMl + "worksheet+xml", Officedocument + "worksheet"),
            new(ExcelPartKind.Chartsheet, "chartsheets", "sheet", true, ".xml", SpreadsheetMl + "chartsheet+xml", Officedocument + "chartsheet"),
            new(ExcelPartKind.DialogSheet, "dialogsheets", "sheet", true, ".xml", SpreadsheetMl + "dialogsheet+xml", Officedocument + "dialogsheet"),
            new(ExcelPartKind.MacroSheet, "macrosheets", "sheet", false, ".xml", "application/vnd.ms-excel.macrosheet+xml", "http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet"),
            new(ExcelPartKind.InternationalMacroSheet, "macrosheets", "intlsheet", false, ".xml", "application/vnd.ms-excel.intlmacrosheet+xml", "http://schemas.microsoft.com/office/2006/relationships/xlIntlMacrosheet"),
            new(ExcelPartKind.Drawings, "../drawings", "drawing", true, ".xml", "application/vnd.openxmlformats-officedocument.drawing+xml", Officedocument + "drawing"),
            new(ExcelPartKind.Chart, "charts", "chart", true, ".xml", DrawingMl + "chart+xml", Officedocument + "chart"),
            new(ExcelPartKind.ExtendedChart, "extendedCharts", "chart", false, ".xml", "application/vnd.ms-office.chartex+xml", "http://schemas.microsoft.com/office/2014/relationships/chartEx"),
            new(ExcelPartKind.ChartStyle, ".", "style", false, ".xml", "application/vnd.ms-office.chartstyle+xml", "http://schemas.microsoft.com/office/2011/relationships/chartStyle"),
            new(ExcelPartKind.ChartColorStyle, ".", "colors", false, ".xml", "application/vnd.ms-office.chartcolorstyle+xml", "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle"),
            new(ExcelPartKind.ChartDrawing, "../drawings", "drawing", true, ".xml", DrawingMl + "chartshapes+xml", Officedocument + "chartUserShapes"),
            new(ExcelPartKind.Image, "../media", "image", false, ".bin", null, Officedocument + "image"),
            new(ExcelPartKind.EmbeddedPackage, "embeddings", "package", false, ".bin", null, Officedocument + "package"),
            new(ExcelPartKind.EmbeddedObject, "embeddings", "embeddedObject", false, ".bin", null, Officedocument + "oleObject"),
            new(ExcelPartKind.Theme, "theme", "theme", true, ".xml", "application/vnd.openxmlformats-officedocument.theme+xml", Officedocument + "theme"),
            new(ExcelPartKind.ThemeOverride, "theme", "themeoverride", true, ".xml", "application/vnd.openxmlformats-officedocument.themeOverride+xml", Officedocument + "themeOverride"),
            new(ExcelPartKind.Pivot, "../pivotTables", "pivotTable", false, ".xml", SpreadsheetMl + "pivotTable+xml", Officedocument + "pivotTable"),
            new(ExcelPartKind.PivotCacheDefinition, "../pivotCache", "pivotCacheDefinition", true, ".xml", SpreadsheetMl + "pivotCacheDefinition+xml", Officedocument + "pivotCacheDefinition"),
            new(ExcelPartKind.PivotCacheRecords, ".", "pivotCacheRecords", true, ".xml", SpreadsheetMl + "pivotCacheRecords+xml", Officedocument + "pivotCacheRecords"),
            new(ExcelPartKind.SlicerCache, "slicerCaches", "slicerCache", false, ".xml", "application/vnd.ms-excel.slicerCache+xml", "http://schemas.microsoft.com/office/2007/relationships/slicerCache"),
            new(ExcelPartKind.TimelineCache, "timelineCaches", "timelineCache", false, ".xml", "application/vnd.ms-excel.timelineCache+xml", "http://schemas.microsoft.com/office/2011/relationships/timelineCache"),
            new(ExcelPartKind.Slicers, "../slicers", "slicer", false, ".xml", "application/vnd.ms-excel.slicer+xml", "http://schemas.microsoft.com/office/2007/relationships/slicer"),
            new(ExcelPartKind.Timeline, "../timelines", "timeline", false, ".xml", "application/vnd.ms-excel.timeline+xml", "http://schemas.microsoft.com/office/2011/relationships/timeline"),
            new(ExcelPartKind.Table, "../tables", "table", true, ".xml", SpreadsheetMl + "table+xml", Officedocument + "table"),
            new(ExcelPartKind.SingleCellTable, "../tables", "tableSingleCells", true, ".xml", SpreadsheetMl + "tableSingleCells+xml", Officedocument + "tableSingleCells"),
            new(ExcelPartKind.QueryTable, "../queryTables", "queryTable", true, ".xml", SpreadsheetMl + "queryTable+xml", Officedocument + "queryTable"),
            new(ExcelPartKind.WorksheetComments, "..", "comments", true, ".xml", SpreadsheetMl + "comments+xml", Officedocument + "comments"),
            new(ExcelPartKind.ThreadedComments, "../threadedcomments", "threadedcomment", false, ".xml", "application/vnd.ms-excel.threadedcomments+xml", "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment"),
            new(ExcelPartKind.WorkbookPeople, "persons", "person", false, ".xml", "application/vnd.ms-excel.person+xml", "http://schemas.microsoft.com/office/2017/10/relationships/person"),
            new(ExcelPartKind.VmlDrawing, "../drawings", "vmldrawing", false, ".vml", "application/vnd.openxmlformats-officedocument.vmlDrawing", Officedocument + "vmlDrawing"),
            new(ExcelPartKind.ExternalWorkbook, "externalReferences", "externalReference", true, ".xml", SpreadsheetMl + "externalLink+xml", Officedocument + "externalLink"),
            new(ExcelPartKind.Connections, ".", "connections", false, ".xml", SpreadsheetMl + "connections+xml", Officedocument + "connections"),
            new(ExcelPartKind.CustomXml, "../customXml", "item", false, ".xml", "application/xml", Officedocument + "customXml"),
            new(ExcelPartKind.CustomXmlMappings, ".", "xmlMaps", false, ".xml", "application/xml", Officedocument + "xmlMaps"),
            new(ExcelPartKind.CustomXmlProperties, ".", "itemProps", true, ".xml", "application/vnd.openxmlformats-officedocument.customXmlProperties+xml", Officedocument + "customXmlProps"),
            new(ExcelPartKind.ApplicationProperties, "docProps", "app", false, ".xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml", Officedocument + "extended-properties"),
            new(ExcelPartKind.CustomProperties, "docProps", "custom", false, ".xml", "application/vnd.openxmlformats-officedocument.custom-properties+xml", Officedocument + "custom-properties"),
            new(ExcelPartKind.CoreProperties, "docProps", "core", false, ".xml", "application/vnd.openxmlformats-package.core-properties+xml", CorePropertiesRelationshipType),
            new(ExcelPartKind.ControlProperties, "../ctrlProps", "ctrlProp", false, ".xml", "application/vnd.ms-excel.controlproperties+xml", Officedocument + "ctrlProp"),
            new(ExcelPartKind.WorkbookRevisionHeader, "revisions", "revisionHeaders", false, ".xml", SpreadsheetMl + "revisionHeaders+xml", Officedocument + "revisionHeaders"),
            new(ExcelPartKind.VbaProject, ".", "vbaProject", false, ".bin", "application/vnd.ms-office.vbaProject", "http://schemas.microsoft.com/office/2006/relationships/vbaProject"),
            new(ExcelPartKind.WorkbookStyles, ".", "styles", false, ".xml", SpreadsheetMl + "styles+xml", Officedocument + "styles"),
            new(ExcelPartKind.SharedStrings, ".", "sharedStrings", false, ".xml", SpreadsheetMl + "sharedStrings+xml", Officedocument + "sharedStrings"),
            new(ExcelPartKind.CellMetadata, ".", "metadata", true, ".xml", SpreadsheetMl + "sheetMetadata+xml", Officedocument + "sheetMetadata"),
            new(ExcelPartKind.RichValues, "richData", "rdrichvalue", false, ".xml", "application/vnd.ms-excel.rdrichvalue+xml", "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue"),
            new(ExcelPartKind.RichValueStructures, "richData", "rdrichvaluestructure", false, ".xml", "application/vnd.ms-excel.rdrichvaluestructure+xml", "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure"),
            new(ExcelPartKind.DiagramColors, "../graphics", "colors", true, ".xml", DrawingMl + "diagramColors+xml", Officedocument + "diagramColors"),
            new(ExcelPartKind.DiagramData, "../graphics", "data", true, ".xml", DrawingMl + "diagramData+xml", Officedocument + "diagramData"),
            new(ExcelPartKind.DiagramLayout, "../graphics", "layout", true, ".xml", DrawingMl + "diagramLayout+xml", Officedocument + "diagramLayout"),
            new(ExcelPartKind.DiagramStyle, "../graphics", "quickStyle", true, ".xml", DrawingMl + "diagramStyle+xml", Officedocument + "diagramQuickStyle"),
            new(ExcelPartKind.DiagramPersistLayout, "../diagrams", "drawing", false, ".xml", "application/vnd.ms-office.drawingml.diagramDrawing+xml", "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing"),
            new(ExcelPartKind.CalculationChain, ".", "calcChain", false, ".xml", SpreadsheetMl + "calcChain+xml", Officedocument + "calcChain"),
            new(ExcelPartKind.NamedSheetViews, "../namedSheetViews", "namedSheetView", false, ".xml", "application/vnd.ms-excel.namedsheetviews+xml", "http://schemas.microsoft.com/office/2019/04/relationships/namedSheetView"),
            new(ExcelPartKind.PrinterSettings, "../printerSettings", "printerSettings", true, ".bin", SpreadsheetMl + "printerSettings", Officedocument + "printerSettings"),
            new(ExcelPartKind.WebExtension, "../webextensions", "webextension", false, ".xml", "application/vnd.ms-office.webextension+xml", "http://schemas.microsoft.com/office/2011/relationships/webextension"),
            new(ExcelPartKind.DigitalSignatureOrigin, "_xmlsignatures", "origin", false, ".sigs", "application/vnd.openxmlformats-package.digital-signature-origin", DigitalSignatureOriginRelationshipType),
            new(ExcelPartKind.DigitalSignature, ".", "sig", true, ".xml", "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml", DigitalSignatureRelationshipType),
            new(ExcelPartKind.Thumbnail, "docProps", "thumbnail", false, ".bin", null, ThumbnailRelationshipType),
            new(ExcelPartKind.Extended, "udata", "data", false, ".bin", null, string.Empty)
        };

        private static readonly Dictionary<ExcelPartKind, ExcelPackagePartType> ByKind = Types.ToDictionary(type => type.Kind);

        private static readonly Dictionary<string, ExcelPartKind> ByRelationshipType = CreateRelationshipIndex();

        private static Dictionary<string, ExcelPartKind> CreateRelationshipIndex() {
            var index = new Dictionary<string, ExcelPartKind>(StringComparer.Ordinal);
            foreach (ExcelPackagePartType type in Types) {
                if (type.RelationshipType.Length == 0) continue;
                // Several kinds share a relationship type only where the parent part tells them apart; the first wins.
                if (!index.ContainsKey(type.RelationshipType)) index.Add(type.RelationshipType, type.Kind);
            }
            index[Officedocument + "drawing"] = ExcelPartKind.Drawings;
            return index;
        }

        internal static ExcelPackagePartType Get(ExcelPartKind kind) =>
            ByKind.TryGetValue(kind, out ExcelPackagePartType? type)
                ? type
                : throw new NotSupportedException("Parts of kind " + kind + " are not added by the workbook package.");

        /// <summary>
        /// The kind of a part reached through a relationship of <paramref name="relationshipType"/> from a part of
        /// <paramref name="parentKind"/>, with the part's content type telling kinds that share a relationship type apart.
        /// </summary>
        internal static ExcelPartKind KindOf(string? relationshipType, ExcelPartKind parentKind, string? contentType) {
            if (relationshipType != null) {
                // A part the workbook does not know relates only parts it does not know either, whatever their type.
                if (parentKind == ExcelPartKind.Extended) return ExcelPartKind.Extended;
                string normalized = Core.Internal.OpenXml.OfficeXmlNamespaces.NormalizeRelationshipType(relationshipType);
                if (string.Equals(normalized, Officedocument + "drawing", StringComparison.Ordinal)) {
                    // A chart's drawing relationship leads to its user shapes; everything else draws on a sheet.
                    return parentKind is ExcelPartKind.Chart or ExcelPartKind.ExtendedChart ? ExcelPartKind.ChartDrawing : ExcelPartKind.Drawings;
                }
                if (string.Equals(normalized, Officedocument + "chartUserShapes", StringComparison.Ordinal)) return ExcelPartKind.ChartDrawing;
                if (ByRelationshipType.TryGetValue(normalized, out ExcelPartKind kind)) {
                    if (kind == ExcelPartKind.MacroSheet && contentType != null
                        && contentType.IndexOf("intlmacrosheet", StringComparison.OrdinalIgnoreCase) >= 0) return ExcelPartKind.InternationalMacroSheet;
                    return kind;
                }
                return ExcelPartKind.Extended;
            }
            return KindOfContentType(contentType);
        }

        /// <summary>The kind a content type names, for a part no relationship led to.</summary>
        internal static ExcelPartKind KindOfContentType(string? contentType) {
            if (string.IsNullOrEmpty(contentType)) return ExcelPartKind.Other;
            switch (contentType) {
                case WorkbookContentType:
                case TemplateContentType:
                case MacroEnabledWorkbookContentType:
                case MacroEnabledTemplateContentType:
                case AddInContentType:
                    return ExcelPartKind.Workbook;
            }
            foreach (ExcelPackagePartType type in Types) {
                if (type.ContentType != null && type.ContentType != "application/xml"
                    && string.Equals(type.ContentType, contentType, StringComparison.OrdinalIgnoreCase)) return type.Kind;
            }
            if (contentType!.StartsWith("image/", StringComparison.OrdinalIgnoreCase)) return ExcelPartKind.Image;
            return ExcelPartKind.Other;
        }

        /// <summary>The relationship type a part of this kind is related under.</summary>
        internal static string RelationshipTypeOf(ExcelPartKind kind) => ByKind.TryGetValue(kind, out ExcelPackagePartType? type) ? type.RelationshipType : string.Empty;

        /// <summary>The extension an image part gets for its content type when none is given.</summary>
        internal static string ImageExtension(string contentType) => contentType.ToLowerInvariant() switch {
            "image/png" => ".png",
            "image/jpeg" => ".jpeg",
            "image/gif" => ".gif",
            "image/bmp" => ".bmp",
            "image/tiff" => ".tiff",
            "image/x-emf" => ".emf",
            "image/x-wmf" => ".wmf",
            "image/svg+xml" => ".svg",
            "image/x-icon" => ".ico",
            "image/x-pcx" => ".pcx",
            _ => ".bin"
        };
    }
}
