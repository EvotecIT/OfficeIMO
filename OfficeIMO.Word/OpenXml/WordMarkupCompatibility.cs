using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word.OpenXml;

/// <summary>
/// Markup-compatibility processing requested through <see cref="OfficeOpenXmlLoadSettings"/>: the processed parts keep
/// the branches and ignorable markup the target Office version understands, and are saved in that form.
/// </summary>
internal static class WordMarkupCompatibility {
    private const int Mc = OfficeXmlNamespaces.MarkupCompatibility;
    private const string CorePropertiesContentType = "application/vnd.openxmlformats-package.core-properties+xml";

    // Each namespace is understood by the one Office version listed for it; a null version means every version.
    // Namespaces not listed are never understood.
    private static readonly Dictionary<string, OfficeOpenXmlFileFormatVersion?> Versions = new(StringComparer.Ordinal) {
        ["http://schemas.microsoft.com/office/word/2010/11/wordml"] = null,
        ["http://schemas.openxmlformats.org/drawingml/2006/3/main"] = null,
        ["http://schemas.openxmlformats.org/presentationml/2006/3/main"] = null,
        ["http://schemas.openxmlformats.org/spreadsheetml/2006/5/main"] = null,
        ["http://schemas.openxmlformats.org/spreadsheetml/2006/7/main"] = null,
        ["http://schemas.openxmlformats.org/wordprocessingml/2006/3/main"] = null,
        ["http://schemas.openxmlformats.org/wordprocessingml/2006/5/main"] = null,
        ["http://schemas.openxmlformats.org/wordprocessingml/2006/6/main"] = null,
        ["http://schemas.openxmlformats.org/package/2006/metadata/core-properties"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://purl.org/dc/elements/1.1/"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://purl.org/dc/terms/"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/officeDocument/2006/relationships"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/wordprocessingml/2006/main"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/spreadsheetml/2006/main"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/presentationml/2006/main"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/drawingml/2006/main"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/officeDocument/2006/math"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/drawingml/2006/picture"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/drawingml/2006/chart"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/drawingml/2006/chartDrawing"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/drawingml/2006/diagram"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/drawingml/2006/compatibility"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/officeDocument/2006/customXml"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/officeDocument/2006/bibliography"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/schemaLibrary/2006/main"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["urn:schemas-microsoft-com:vml"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["urn:schemas-microsoft-com:office:office"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["urn:schemas-microsoft-com:office:word"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["urn:schemas-microsoft-com:office:excel"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["urn:schemas-microsoft-com:office:powerpoint"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.microsoft.com/ink/2010/main"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.microsoft.com/office/2006/01/customui"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.microsoft.com/office/2006/activeX"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.microsoft.com/office/2006/coverPageProps"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.microsoft.com/office/2006/customDocumentInformationPanel"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.microsoft.com/office/2006/metadata/contentType"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.microsoft.com/office/2006/metadata/customXsn"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.microsoft.com/office/2006/metadata/longProperties"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.microsoft.com/office/2006/metadata/properties/metaAttributes"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.microsoft.com/office/2007/6/19/audiovideo"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/2009/07/customui"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/2019/extlst"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/2020/mipLabelMetadata"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/comments/2020/reactions"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/drawing/2007/8/2/chart"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/drawing/2008/diagram"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/drawing/2010/chartDrawing"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/drawing/2010/compatibility"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/drawing/2010/diagram"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/drawing/2010/main"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/drawing/2010/picture"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/drawing/2010/slicer"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/drawing/2012/chart"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/drawing/2012/chartStyle"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/drawing/2012/main"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/drawing/2012/timeslicer"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/drawing/2013/main/command"] = OfficeOpenXmlFileFormatVersion.Office2016,
        ["http://schemas.microsoft.com/office/drawing/2014/chart"] = OfficeOpenXmlFileFormatVersion.Office2016,
        ["http://schemas.microsoft.com/office/drawing/2014/chart/ac"] = OfficeOpenXmlFileFormatVersion.Office2016,
        ["http://schemas.microsoft.com/office/drawing/2014/chartex"] = OfficeOpenXmlFileFormatVersion.Office2016,
        ["http://schemas.microsoft.com/office/drawing/2014/main"] = OfficeOpenXmlFileFormatVersion.Office2016,
        ["http://schemas.microsoft.com/office/drawing/2016/11/diagram"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/drawing/2016/11/main"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/drawing/2016/12/diagram"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/drawing/2016/SVG/main"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/drawing/2016/ink"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/drawing/2017/03/chart"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/drawing/2017/decorative"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/drawing/2017/model3d"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/drawing/2018/animation"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/drawing/2018/animation/model3d"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/drawing/2018/sketchyshapes"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/drawing/2020/classificationShape"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/drawing/2021/livefeed"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/drawing/2021/oembed"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/drawing/2021/scriptlink"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/drawing/2022/imageformula"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/excel/2006/main"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.microsoft.com/office/excel/2010/spreadsheetDrawing"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/internal/2007/ofapi/packaging"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.microsoft.com/office/office/2011/9/metroDictionary"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/powerpoint/2010/main"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/powerpoint/2012/main"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/powerpoint/2012/roamingSettings"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/powerpoint/2013/main/command"] = OfficeOpenXmlFileFormatVersion.Office2016,
        ["http://schemas.microsoft.com/office/powerpoint/2015/main"] = OfficeOpenXmlFileFormatVersion.Office2016,
        ["http://schemas.microsoft.com/office/powerpoint/2017/10/main"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/powerpoint/2017/3/main"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/powerpoint/2018/4/main"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/powerpoint/2018/8/main"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/powerpoint/2019/12/main"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/powerpoint/2019/9/main/command"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/powerpoint/2020/02/main"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/powerpoint/2021/06/main"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/powerpoint/2022/03/main"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/powerpoint/2022/06/main/command"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/powerpoint/2022/08/main"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/powerpoint/2023/02/main"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/spreadsheetml/2014/11/main"] = OfficeOpenXmlFileFormatVersion.Office2016,
        ["http://schemas.microsoft.com/office/spreadsheetml/2014/revision"] = OfficeOpenXmlFileFormatVersion.Office2016,
        ["http://schemas.microsoft.com/office/spreadsheetml/2015/02/main"] = OfficeOpenXmlFileFormatVersion.Office2016,
        ["http://schemas.microsoft.com/office/spreadsheetml/2015/revision2"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/spreadsheetml/2016/01/main"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/spreadsheetml/2016/revision10"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/spreadsheetml/2016/revision3"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/spreadsheetml/2016/revision5"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/spreadsheetml/2016/revision6"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/spreadsheetml/2016/revision9"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/spreadsheetml/2017/revision16"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/spreadsheetml/2018/08/main"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/spreadsheetml/2019/extlinksprops"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/spreadsheetml/2020/pivotNov2020"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/spreadsheetml/2020/richdatawebimage"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/spreadsheetml/2020/richvaluerefresh"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/spreadsheetml/2020/threadedcomments2"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/spreadsheetml/2022/pivotRichData"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/spreadsheetml/2022/pivotVersionInfo"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/spreadsheetml/2023/dataSourceVersioning"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/spreadsheetml/2023/externalCodeService"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/spreadsheetml/2023/msForms"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/spreadsheetml/2023/pivot2023Calculation"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/spreadsheetml/2024/pivotAutoRefresh"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/spreadsheetml/2024/pivotDynamicArrays"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/spreadsheetml/2025/externalCodeService2"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/spreadsheetml/2025/pivotDataSource"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/tasks/2019/documenttasks"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/thememl/2012/main"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/webextensions/webextension/2010/11"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/word/2006/wordml"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://schemas.microsoft.com/office/word/2010/wordml"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/word/2010/wordprocessingShape"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/word/2012/wordml"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/word/2012/wordprocessingDrawing"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/word/2015/wordml/symex"] = OfficeOpenXmlFileFormatVersion.Office2016,
        ["http://schemas.microsoft.com/office/word/2016/wordml/cid"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/word/2018/wordml"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/word/2018/wordml/cex"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/word/2020/oembed"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/word/2023/wordml/word16du"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/word/2024/wordml/sdtformatlock"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/projectml/2012/main"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.openxmlformats.org/officeDocument/2006/characteristics"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://www.w3.org/2001/XMLSchema"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://www.w3.org/2003/04/emma"] = OfficeOpenXmlFileFormatVersion.Office2007,
        ["http://www.w3.org/2003/InkML"] = OfficeOpenXmlFileFormatVersion.Office2007,
    };

    /// <summary>
    /// Processes the parts the settings name, before anything reads them. With
    /// <see cref="OfficeOpenXmlMarkupCompatibilityMode.ProcessLoadedPartsOnly"/>, a part read later (styles, notes,
    /// comments) is processed when it is first read, the way the parts read at load are.
    /// </summary>
    /// <exception cref="XmlException">A processed element requires, through <c>mc:MustUnderstand</c>, a namespace the
    /// target version does not understand.</exception>
    internal static void Apply(OfficeOpcEditablePackage package, string mainPartName, OfficeOpenXmlLoadSettings? settings) {
        if (settings == null || settings.MarkupCompatibilityMode == OfficeOpenXmlMarkupCompatibilityMode.NoProcess) return;
        OfficeOpenXmlFileFormatVersion target = settings.MarkupCompatibilityTargetVersion;
        Func<string?, bool> understands = uri => uri != null && Versions.TryGetValue(uri, out OfficeOpenXmlFileFormatVersion? version)
            && (version == null || version == target);
        IEnumerable<string> parts;
        if (settings.MarkupCompatibilityMode == OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts) {
            parts = AllXmlParts(package);
        } else {
            parts = LoadedParts(package, mainPartName);
            // Processed parts save in their processed form, like the parts processed at load.
            package.SetXmlPartProcessor((name, tree) => {
                if (IsProcessedPart(package, name)) Process(tree, understands);
            }, savesProcessedXml: true);
        }
        foreach (string part in parts.Distinct(StringComparer.OrdinalIgnoreCase).ToArray()) {
            OfficeXmlTree tree = package.GetXml(part);
            // A part the processor saw when it was read is already processed.
            if (settings.MarkupCompatibilityMode == OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts) Process(tree, understands);
        }
    }

    // Alternate content becomes the children of its selected branch, and ignorable markup the target does not understand
    // goes. Compatibility attributes and namespace declarations stay.
    private static void Process(OfficeXmlTree tree, Func<string?, bool> understands) {
        var pending = new Stack<(int Node, Scope? Scope)>();
        pending.Push((tree.Root, null));
        while (pending.Count != 0) {
            (int node, Scope? inherited) = pending.Pop();
            var element = new OfficeXmlNode(tree, node);
            Scope? scope = ReadScope(element, inherited);
            if (element.Is(Mc, "AlternateContent")) {
                CheckMustUnderstand(tree, node, understands);
                int branch = OfficeMarkupCompatibility.SelectBranch(tree, node, understands);
                if (branch == OfficeXmlTree.NoNode) {
                    tree.RemoveKeepingAdjacentMarkup(node);
                    continue;
                }
                CheckMustUnderstand(tree, branch, understands);
                scope = ReadScope(new OfficeXmlNode(tree, branch), scope);
                // Promoting the branch's own children first carries its namespace bindings with them.
                tree.PromoteChildren(node, child => child == branch);
                PushPromoted(branch, scope);
                continue;
            }
            string uri = element.NamespaceUri;
            if (!understands(uri) && IsIgnorable(scope, uri) && !Matches(scope, MatchingRule.PreserveElements, uri, element.LocalName)) {
                if (Matches(scope, MatchingRule.ProcessContent, uri, element.LocalName)) {
                    CheckMustUnderstand(tree, node, understands);
                    PushPromoted(node, scope);
                } else tree.RemoveKeepingAdjacentMarkup(node);
                continue;
            }
            CheckMustUnderstand(tree, node, understands);
            for (int index = tree.AttributeCountOf(node) - 1; index >= 0; index--) {
                OfficeXmlName name = tree.AttributeNameAt(node, index);
                if (name.NamespaceId is OfficeXmlNamespaces.None or OfficeXmlNamespaces.Xmlns or Mc) continue;
                string attributeUri = tree.Namespaces.GetUri(name.NamespaceId);
                if (!understands(attributeUri) && IsIgnorable(scope, attributeUri)
                    && !Matches(scope, MatchingRule.PreserveAttributes, attributeUri, name.LocalName)) {
                    tree.RemoveAttribute(node, name.NamespaceId, name.LocalName);
                }
            }
            for (int child = tree.LastChildOf(node); child != OfficeXmlTree.NoNode; child = tree.PreviousSiblingOf(child)) {
                if (tree.KindOf(child) == OfficeXmlTreeNodeKind.Element) pending.Push((child, scope));
            }
        }

        void PushPromoted(int node, Scope? scope) {
            List<int> children = tree.PromoteChildren(node, _ => true);
            for (int index = children.Count - 1; index >= 0; index--) {
                int child = children[index];
                if (tree.KindOf(child) == OfficeXmlTreeNodeKind.Element) pending.Push((child, scope));
            }
        }
    }

    // Only elements that stay are checked: a discarded branch or ignored element requires nothing.
    private static void CheckMustUnderstand(OfficeXmlTree tree, int element, Func<string?, bool> understands) {
        if (tree.GetAttribute(element, Mc, "MustUnderstand") is not { } required) return;
        foreach (string prefix in required.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
            string? uri = tree.LookupNamespace(element, prefix);
            if (!understands(uri) && !OfficeMarkupCompatibility.IsEcma376(uri))
                throw new XmlException($"The document part requires an unsupported namespace for prefix '{prefix}'.");
        }
    }

    private enum MatchingRule { Ignorable, ProcessContent, PreserveElements, PreserveAttributes }

    private sealed record Scope(Scope? Parent, List<(MatchingRule Rule, string Uri, string Local)> Names);

    private static Scope? ReadScope(OfficeXmlNode element, Scope? inherited) {
        Scope? scope = null;
        ReadNames("Ignorable", MatchingRule.Ignorable);
        ReadNames("ProcessContent", MatchingRule.ProcessContent);
        ReadNames("PreserveElements", MatchingRule.PreserveElements);
        ReadNames("PreserveAttributes", MatchingRule.PreserveAttributes);
        return scope ?? inherited;

        void ReadNames(string attribute, MatchingRule rule) {
            if (element.Attribute(Mc, attribute) is not { } values) return;
            foreach (string value in values.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
                int colon = value.IndexOf(':');
                string prefix = colon < 0 ? value : value.Substring(0, colon);
                if (element.Tree is not { } owner || owner.LookupNamespace(element.Node, prefix) is not { } uri) continue;
                string localName = colon < 0 ? "*" : value.Substring(colon + 1);
                (scope ??= new Scope(inherited, new List<(MatchingRule, string, string)>())).Names.Add((rule, uri, localName));
            }
        }
    }

    private static bool IsIgnorable(Scope? scope, string uri) => Matches(scope, MatchingRule.Ignorable, uri, "*");

    private static bool Matches(Scope? scope, MatchingRule rule, string uri, string local) {
        for (; scope != null; scope = scope.Parent) {
            foreach (var name in scope.Names) {
                if (name.Rule == rule && name.Uri == uri && (name.Local == local || name.Local == "*")) return true;
            }
        }
        return false;
    }

    private static IEnumerable<string> AllXmlParts(OfficeOpcEditablePackage package) =>
        package.PartNames.Where(name => IsProcessedPart(package, name));

    // XML parts other than relationships and the core properties, which the processing leaves as written.
    private static bool IsProcessedPart(OfficeOpcEditablePackage package, string name) {
        // Checked by name first: reading the content-type catalog to look these up parses the catalog itself.
        if (string.Equals(name, OfficeOpcEditablePackage.ContentTypesPartName, StringComparison.OrdinalIgnoreCase) ||
            OfficeOpcPartNames.GetRelationshipSourceDirectory(name) != null) return false;
        string? type = package.GetContentType(name);
        return type != null && type.EndsWith("+xml", StringComparison.OrdinalIgnoreCase) &&
            !string.Equals(type, OfficeOpcEditablePackage.RelationshipContentType, StringComparison.OrdinalIgnoreCase) &&
            !string.Equals(type, CorePropertiesContentType, StringComparison.OrdinalIgnoreCase);
    }

    // The parts a document reads while it loads: the main part, its settings, numbering, headers, footers and charts,
    // and the application and custom properties.
    private static IEnumerable<string> LoadedParts(OfficeOpcEditablePackage package, string mainPartName) =>
        new[] { mainPartName }
            .Concat(WordPackageModel.PackageRelatedParts(package, WordPackageModel.ExtendedPropertiesRelationshipType))
            .Concat(WordPackageModel.PackageRelatedParts(package, WordPackageModel.CustomPropertiesRelationshipType))
            .Concat(WordPackageModel.MainRelatedParts(package, mainPartName, WordPackageModel.RelationshipType("settings"),
                WordPackageModel.RelationshipType("numbering"), WordPackageModel.RelationshipType("header"),
                WordPackageModel.RelationshipType("footer"), WordPackageModel.RelationshipType("chart")));
}
