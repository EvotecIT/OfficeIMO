using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint.LegacyPpt.Internal;

using Xml = OfficeXmlNamespaces;

/// <summary>The part types the binary writer recognizes, including typed parts it cannot export.</summary>
internal static class LegacyPptPackageParts {
    private const string R = Xml.TransitionalRelationshipTypePrefix;
    private const string Ms = "http://schemas.microsoft.com/office/";
    private const string Ppt = "application/vnd.openxmlformats-officedocument.presentationml.";
    private const string Sheet = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
    private const string Drawing = "application/vnd.openxmlformats-officedocument.drawingml.";
    private const string MsOffice = "application/vnd.ms-office.";
    private const string MsExcel = "application/vnd.ms-excel.";
    private const string ChartEx = MsOffice + "chartex+xml";
    private const string Worksheet = Sheet + "worksheet+xml";
    private const string SheetDrawing = "application/vnd.openxmlformats-officedocument.drawing+xml";
    private const string ChartDrawing = Drawing + "chartshapes+xml";
    private const string CustomXml = R + "customXml";

    internal const int MaximumParts = 100000;
    internal const int MaximumDepth = 256;
    internal const int MaximumRelationships = 1000000;

    internal readonly record struct Part(LegacyPptPartView View, string RelationshipType, Definition Definition) {
        internal bool IsExtension => !Definition.Typed;

        internal OfficeXmlNode ReadRoot() {
            if (!Definition.Markup) return default;
            OfficeXmlNode root = View.Root;
            if (Definition.RootName is { Length: > 0 } localName &&
                !(Definition.NamespaceUri != null ? root.Is(Definition.NamespaceUri, localName) : root.Is(Definition.NamespaceId, localName))) {
                throw new System.Xml.XmlException("The part '" + View.Name + "' does not have the expected '" + localName + "' root element.");
            }
            return root;
        }
    }

    internal readonly record struct Definition(bool Typed, string? RootName = null, int NamespaceId = 0, string? NamespaceUri = null) {
        internal bool Markup => RootName != null;
    }

    internal static IReadOnlyList<Part> Collect(LegacyPptPackageView view, bool presentationOnly) {
        var positions = new Dictionary<string, int>(OfficeAsciiIgnoreCaseComparer.Instance);
        var parts = new List<Part>();
        var pending = new Stack<(Part Part, int Depth)>();
        int relationshipCount = 0;
        PushChildren(default, view.PackageRelationships, 1, count: true);
        while (pending.Count > 0) {
            (Part part, int depth) = pending.Pop();
            bool added = !positions.TryGetValue(part.View.Name, out int position);
            if (added) {
                if (parts.Count >= MaximumParts) throw new IOException("The presentation part count exceeds the package graph limit.");
                positions.Add(part.View.Name, parts.Count);
                parts.Add(part);
            } else {
                // A part can also be referenced by an opaque extension. Its recognized typed relationship
                // takes precedence, and determines how its outgoing relationships are classified.
                if (part.IsExtension || !parts[position].IsExtension) continue;
                parts[position] = part;
            }
            if (depth > MaximumDepth) throw new IOException("The presentation part depth exceeds the package graph limit.");

            if (!presentationOnly || !part.IsExtension) {
                PushChildren(part, part.View.Relationships, depth + 1, count: added || presentationOnly);
            }
        }
        return parts;

        void PushChildren(Part owner, IReadOnlyList<LegacyPptRelationshipView> relationships, int depth, bool count) {
            foreach (LegacyPptRelationshipView relationship in relationships) {
                if (count && ++relationshipCount > MaximumRelationships)
                    throw new IOException("The presentation relationship count exceeds the package graph limit.");
                if (!LegacyPptPackageFingerprint.IsPartRelationship(relationship)) continue;
                string type = Xml.NormalizeRelationshipType(relationship.Type);
                if (presentationOnly && owner.View.IsNone && type != LegacyPptPackageView.OfficeDocumentRelationshipType) continue;
                var part = new Part(relationship.TargetPart, type, Describe(owner, relationship.TargetPart, type));
                pending.Push((part, depth));
            }
        }
    }

    private static Definition Describe(Part owner, LegacyPptPartView target, string relationship) {
        if (owner.IsExtension && !owner.View.IsNone || target.Name.IndexOf("/udata/data", StringComparison.OrdinalIgnoreCase) >= 0)
            return default;

        string contentType = target.ContentType ?? string.Empty;
        string ownerType = owner.View.ContentType ?? string.Empty;
        bool package = owner.View.IsNone;
        bool presentation = owner.RelationshipType == LegacyPptPackageView.OfficeDocumentRelationshipType;
        bool drawing = ownerType is Ppt + "slide+xml" or Ppt + "slideLayout+xml" or Ppt + "slideMaster+xml"
            or Ppt + "notesSlide+xml" or Ppt + "notesMaster+xml" or Ppt + "handoutMaster+xml" or SheetDrawing or ChartDrawing;
        bool chart = ownerType is Drawing + "chart+xml" or ChartEx;
        bool diagram = ownerType == Drawing + "diagramData+xml";
        bool sheet = ownerType == Worksheet;

        // These relationship names are shared by schemas. Use the owner and exact MIME type before reading XML.
        switch (relationship) {
            case R + "comments" when sheet && contentType == Sheet + "comments+xml":
                return Markup(Xml.SpreadsheetML, "comments");
            case R + "comments" when ownerType == Ppt + "slide+xml" && contentType == Ppt + "comments+xml":
                return Markup(Xml.PresentationML, "cmLst");
            case R + "comments":
                return default;
            case R + "slideUpdateInfo" when ownerType == Ppt + "slide+xml" && contentType == Ppt + "slideUpdateInfo+xml":
                return Markup(Xml.PresentationML, "sldSyncPr");
            case Ms + "2014/relationships/chartEx" when drawing && contentType == ChartEx:
                return Markup(Ms + "drawing/2014/chartex", "chartSpace");
            case R + "chartUserShapes" when chart && contentType == ChartDrawing:
                return Markup(Xml.Chart, "userShapes");
            case R + "worksheet" when diagram && contentType == Worksheet:
                return Markup(Xml.SpreadsheetML, "worksheet");
            case R + "drawing" when sheet && contentType == SheetDrawing:
                return Markup(Xml.SpreadsheetDrawing, "wsDr");
            case R + "table" when sheet && contentType == Sheet + "table+xml":
                return Markup(Xml.SpreadsheetML, "table");
            case R + "tableSingleCells" when sheet && contentType == Sheet + "tableSingleCells+xml":
                return Markup(Xml.SpreadsheetML, "singleXmlCells");
            case R + "pivotTable" when sheet && contentType == Sheet + "pivotTable+xml":
                return Markup(Xml.SpreadsheetML, "pivotTableDefinition");
            case R + "pivotCacheDefinition" when ownerType == Sheet + "pivotTable+xml" && contentType == Sheet + "pivotCacheDefinition+xml":
                return Markup(Xml.SpreadsheetML, "pivotCacheDefinition");
            case R + "pivotCacheRecords" when ownerType == Sheet + "pivotCacheDefinition+xml" && contentType == Sheet + "pivotCacheRecords+xml":
                return Markup(Xml.SpreadsheetML, "pivotCacheRecords");
            case R + "queryTable" when (sheet || ownerType == Sheet + "table+xml") && contentType == Sheet + "queryTable+xml":
                return Markup(Xml.SpreadsheetML, "queryTable");
            case R + "ctrlProp" when sheet && contentType == MsExcel + "controlproperties+xml":
                return Markup(Ms + "spreadsheetml/2009/9/main", "formControlPr");
            case Ms + "2006/relationships/wsSortMap" when sheet && contentType == MsExcel + "wsSortMap+xml":
                return Markup(Ms + "excel/2006/main", "worksheetSortMap");
            case Ms + "2007/relationships/slicer" when sheet && contentType == MsExcel + "slicer+xml":
                return Markup(Ms + "spreadsheetml/2009/9/main", "slicers");
            case Ms + "2011/relationships/timeline" when sheet && contentType == MsExcel + "timeline+xml":
                return Markup(Ms + "spreadsheetml/2010/11/main", "timelines");
            case Ms + "2017/10/relationships/threadedComment" when sheet && contentType == MsExcel + "threadedcomments+xml":
                return Markup(Ms + "spreadsheetml/2018/threadedcomments", "ThreadedComments");
            case Ms + "2019/04/relationships/namedSheetView" when sheet && contentType == MsExcel + "namedsheetviews+xml":
                return Markup(Ms + "spreadsheetml/2019/namedsheetviews", "namedSheetViews");
            case R + "customXmlProps" when owner.RelationshipType == CustomXml &&
                    contentType == "application/vnd.openxmlformats-officedocument.customXmlProperties+xml":
                return Markup(Xml.CustomXml, "datastoreItem");
            case Ms + "2006/relationships/wordVbaData" when owner.RelationshipType == LegacyPptPackageView.VbaProjectRelationshipType &&
                    contentType == "application/vnd.ms-word.vbaData+xml":
                return Markup(Ms + "word/2006/wordml", "vbaSuppData");
            case Ms + "2011/relationships/webextension" when (drawing || owner.RelationshipType == Ms + "2011/relationships/webextensiontaskpanes") &&
                    contentType == MsOffice + "webextension+xml":
                return Markup(Ms + "webextensions/webextension/2010/11", "webextension");
            case Ms + "2011/relationships/webextensiontaskpanes" when package && contentType == MsOffice + "webextensiontaskpanes+xml":
                return Markup(Ms + "webextensions/taskpanes/2010/11", "taskpanes");
            case Ms + "2018/10/relationships/comments" when (presentation || ownerType == Ppt + "slide+xml") &&
                    contentType == "application/vnd.ms-powerpoint.comments+xml":
                return Markup(Ms + "powerpoint/2018/8/main", "cmLst");
            case Ms + "2018/10/relationships/authors" when presentation && contentType == "application/vnd.ms-powerpoint.authors+xml":
                return Markup(Ms + "powerpoint/2018/8/main", "authorLst");
        }

        if (PowerPointDocument.MatchesSubtypeSavePart(relationship, contentType)) {
            return relationship switch {
                R + "officeDocument" when package => Markup(Xml.PresentationML, "presentation"),
                R + "presProps" when presentation => Markup(Xml.PresentationML, "presentationPr"),
                R + "viewProps" when presentation => Markup(Xml.PresentationML, "viewPr"),
                R + "tableStyles" when presentation => Markup(Xml.DrawingML, "tblStyleLst"),
                R + "slide" when presentation || drawing || diagram => Markup(Xml.PresentationML, "sld"),
                R + "slideLayout" when drawing => Markup(Xml.PresentationML, "sldLayout"),
                R + "slideMaster" when presentation || drawing => Markup(Xml.PresentationML, "sldMaster"),
                R + "notesSlide" when drawing => Markup(Xml.PresentationML, "notes"),
                R + "notesMaster" when presentation || drawing => Markup(Xml.PresentationML, "notesMaster"),
                R + "handoutMaster" when presentation => Markup(Xml.PresentationML, "handoutMaster"),
                R + "commentAuthors" when presentation => Markup(Xml.PresentationML, "cmAuthorLst"),
                R + "theme" when presentation || drawing => Markup(Xml.DrawingML, "theme"),
                R + "themeOverride" when drawing || chart => Markup(Xml.DrawingML, "themeOverride"),
                R + "chart" when drawing => Markup(Xml.Chart, "chartSpace"),
                R + "diagramData" when drawing => Markup(Xml.Diagram, "dataModel"),
                R + "diagramColors" when drawing => Markup(Xml.Diagram, "colorsDef"),
                R + "diagramLayout" when drawing => Markup(Xml.Diagram, "layoutDef"),
                R + "diagramQuickStyle" when drawing => Markup(Xml.Diagram, "styleDef"),
                Ms + "2007/relationships/diagramDrawing" when drawing => Markup(Ms + "drawing/2008/diagram", "drawing"),
                Ms + "2011/relationships/chartStyle" when chart => Markup(Ms + "drawing/2012/chartStyle", "chartStyle"),
                Ms + "2011/relationships/chartColorStyle" when chart => Markup(Ms + "drawing/2012/chartStyle", "colorStyle"),
                LegacyPptPackageView.CorePropertiesRelationshipType when package => Markup(Xml.CoreProperties, "coreProperties"),
                LegacyPptPackageView.ExtendedPropertiesRelationshipType when package => Markup(Xml.ExtendedProperties, "Properties"),
                LegacyPptPackageView.CustomPropertiesRelationshipType when package => Markup(Xml.CustomProperties, "Properties"),
                R + "tags" when presentation || drawing => Markup(Xml.PresentationML, "tagLst"),
                LegacyPptPackageView.VbaProjectRelationshipType when presentation => new Definition(true),
                R + "image" or R + "package" or R + "oleObject" => new Definition(true),
                "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail" when package => new Definition(true),
                _ => default
            };
        }

        // Part types with no typed XML root. Content-type declarations cannot turn their bytes into markup.
        return relationship switch {
            CustomXml when presentation || drawing => new Definition(true),
            R + "font" when presentation => new Definition(true),
            R + "customProperty" or R + "printerSettings" when sheet => new Definition(true),
            R + "vmlDrawing" or R + "control" or Ms + "2006/relationships/activeXControlBinary" when drawing || sheet => new Definition(true),
            Ms + "2006/relationships/ui/extensibility" or Ms + "2007/relationships/ui/extensibility"
                or Ms + "2006/relationships/ui/userCustomization" when package => new Definition(true),
            Ms + "2007/relationships/hdphoto" when drawing => new Definition(true),
            Ms + "2020/02/relationships/classificationlabels" when package => new Definition(true),
            Ms + "2006/relationships/legacyDocTextInfo" when presentation && contentType == MsOffice + "legacyDocTextInfo" => new Definition(true),
            Ms + "2006/relationships/legacyDiagramText" when contentType == MsOffice + "legacyDiagramText" => new Definition(true),
            Ms + "2017/06/relationships/model3d" when (drawing || sheet) && contentType == "model/gltf-binary" => new Definition(true),
            "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin"
                or "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature" => new Definition(true),
            _ => default
        };
    }

    private static Definition Markup(int ns, string root) => new(true, root, ns);

    private static Definition Markup(string ns, string root) => new(true, root, NamespaceUri: ns);
}
