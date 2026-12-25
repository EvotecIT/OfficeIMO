using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint.OpenXml;

internal static partial class PowerPointMarkupCompatibility {
    private const int Mc = OfficeXmlNamespaces.MarkupCompatibility;

    // The first Office version that understands each extension namespace, as markup-compatibility processing selects
    // branches for it. Morph (2015/09) is PowerPoint 2016 markup.
    private static readonly Dictionary<string, OfficeOpenXmlFileFormatVersion> ExtensionVersions = new(StringComparer.Ordinal) {
        ["http://schemas.microsoft.com/office/2007/6/19/audiovideo"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/drawing/2007/8/2/chart"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/drawing/2008/diagram"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/drawing/2010/chartDrawing"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/drawing/2010/compatibility"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/drawing/2010/diagram"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/drawing/2010/main"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/drawing/2010/picture"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/drawing/2010/slicer"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/powerpoint/2010/main"] = OfficeOpenXmlFileFormatVersion.Office2010,
        ["http://schemas.microsoft.com/office/drawing/2012/chart"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/drawing/2012/chartStyle"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/drawing/2012/main"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/drawing/2012/timeslicer"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/powerpoint/2012/main"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/webextensions/webextension/2010/11"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/thememl/2012/main"] = OfficeOpenXmlFileFormatVersion.Office2013,
        ["http://schemas.microsoft.com/office/drawing/2013/main/command"] = OfficeOpenXmlFileFormatVersion.Office2016,
        ["http://schemas.microsoft.com/office/drawing/2014/chart"] = OfficeOpenXmlFileFormatVersion.Office2016,
        ["http://schemas.microsoft.com/office/drawing/2014/chart/ac"] = OfficeOpenXmlFileFormatVersion.Office2016,
        ["http://schemas.microsoft.com/office/drawing/2014/chartex"] = OfficeOpenXmlFileFormatVersion.Office2016,
        ["http://schemas.microsoft.com/office/drawing/2014/main"] = OfficeOpenXmlFileFormatVersion.Office2016,
        ["http://schemas.microsoft.com/office/powerpoint/2013/main/command"] = OfficeOpenXmlFileFormatVersion.Office2016,
        ["http://schemas.microsoft.com/office/powerpoint/2015/09/main"] = OfficeOpenXmlFileFormatVersion.Office2016,
        ["http://schemas.microsoft.com/office/powerpoint/2015/main"] = OfficeOpenXmlFileFormatVersion.Office2016,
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
        ["http://schemas.microsoft.com/office/powerpoint/2017/10/main"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/powerpoint/2017/3/main"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/powerpoint/2018/4/main"] = OfficeOpenXmlFileFormatVersion.Office2019,
        ["http://schemas.microsoft.com/office/2019/extlst"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/2020/mipLabelMetadata"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/drawing/2018/sketchyshapes"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/drawing/2020/classificationShape"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/drawing/2021/livefeed"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/powerpoint/2018/8/main"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/powerpoint/2019/12/main"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/powerpoint/2020/02/main"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/tasks/2019/documenttasks"] = OfficeOpenXmlFileFormatVersion.Office2021,
        ["http://schemas.microsoft.com/office/comments/2020/reactions"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/drawing/2021/oembed"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/drawing/2021/scriptlink"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/drawing/2022/imageformula"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/powerpoint/2019/9/main/command"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/powerpoint/2021/06/main"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/powerpoint/2022/03/main"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/powerpoint/2022/06/main/command"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/powerpoint/2022/08/main"] = OfficeOpenXmlFileFormatVersion.Microsoft365,
        ["http://schemas.microsoft.com/office/powerpoint/2023/02/main"] = OfficeOpenXmlFileFormatVersion.Microsoft365
    };

    internal static bool SupportsChoice(OfficeXmlNode choice, OfficeOpenXmlFileFormatVersion target) =>
        SupportsChoice(choice, uri => Understands(uri, target));

    /// <summary>Whether a choice with this <c>Requires</c> value is one <see cref="SupportsChoice(OfficeXmlNode, OfficeOpenXmlFileFormatVersion)"/>
    /// accepts, for a reader that has no tree.</summary>
    internal static bool SupportsChoice(string? requires, Func<string, string?> lookupNamespace, OfficeOpenXmlFileFormatVersion target) {
        string[] prefixes = (requires ?? string.Empty).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        return prefixes.Length > 0 && prefixes.All(prefix => Understands(lookupNamespace(prefix), target));
    }

    internal static OfficeXmlNode SelectBranch(OfficeXmlNode alternate, OfficeOpenXmlFileFormatVersion target) =>
        SelectBranch(alternate, uri => Understands(uri, target));

    internal static void Process(OfficeXmlTree tree, OfficeOpenXmlFileFormatVersion target, bool keepSlideTransitions = false) {
        var pending = new Stack<(int Node, Scope? Scope)>();
        pending.Push((tree.Root, null));
        while (pending.Count != 0) {
            (int node, Scope? inherited) = pending.Pop();
            int ns = tree.NamespaceOf(node);
            string local = tree.LocalNameOf(node);
            // Extension payloads are opaque even when their nested names look like ordinary PresentationML.
            if (local == "extLst" && OfficeXmlNamespaces.IsEcma376(ns)) continue;
            var element = new OfficeXmlNode(tree, node);
            Scope? scope = ReadScope(element, inherited);
            if (ns == Mc && local == "AlternateContent") {
                CheckMustUnderstand(element, target);
                OfficeXmlNode branch = SelectBranch(element, target);
                if (keepSlideTransitions && IsSlideTransitionAlternate(element)) {
                    if (branch.Exists) CheckMustUnderstand(branch, target);
                    continue;
                }
                if (branch.IsNone) {
                    tree.RemoveKeepingAdjacentMarkup(node);
                    continue;
                }
                CheckMustUnderstand(branch, target);
                scope = ReadScope(branch, scope);
                // Promoting the branch's own children first carries its namespace bindings with them.
                tree.PromoteChildren(node, child => child == branch.Node);
                PushPromoted(branch.Node, scope);
                continue;
            }

            if (!Understands(element.NamespaceUri, target)) {
                if (IsIgnorable(scope, element.NamespaceUri) && !Matches(scope, MatchingRule.PreserveElements, element.NamespaceUri, local)) {
                    if (Matches(scope, MatchingRule.ProcessContent, element.NamespaceUri, local)) {
                        CheckMustUnderstand(element, target);
                        PushPromoted(node, scope);
                    } else tree.RemoveKeepingAdjacentMarkup(node);
                }
                continue;
            }

            CheckMustUnderstand(element, target);
            for (int index = tree.AttributeCountOf(node) - 1; index >= 0; index--) {
                OfficeXmlName name = tree.AttributeNameAt(node, index);
                if (name.NamespaceId is OfficeXmlNamespaces.None or OfficeXmlNamespaces.Xmlns) continue;
                string uri = tree.Namespaces.GetUri(name.NamespaceId);
                bool remove = name.NamespaceId == Mc
                    ? !keepSlideTransitions || node != tree.Root
                    : !Understands(uri, target) && IsIgnorable(scope, uri)
                        && !Matches(scope, MatchingRule.PreserveAttributes, uri, name.LocalName);
                if (remove) {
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

    // Keep independently editable transition choices in the live model. Other slide content still uses the selected view.
    private static bool IsSlideTransitionAlternate(OfficeXmlNode alternate) {
        const int p = OfficeXmlNamespaces.PresentationML;
        if (alternate.Parent.Is(p, "transition")) return true;
        if (!alternate.Parent.Is(p, "sld")) return false;
        bool hasTransition = false;
        var alternatives = new Stack<OfficeXmlNode>();
        alternatives.Push(alternate);
        while (alternatives.Count != 0) {
            foreach (OfficeXmlNode branch in alternatives.Pop().Children()) {
                if (!branch.Is(Mc, "Fallback") &&
                    (!branch.Is(Mc, "Choice") || !SupportsChoice(branch, OfficeOpenXmlFileFormatVersion.Microsoft365))) continue;
                foreach (OfficeXmlNode child in branch.Children()) {
                    if (child.Is(p, "transition")) hasTransition = true;
                    else if (child.Is(Mc, "AlternateContent")) alternatives.Push(child);
                    else return false;
                }
            }
        }
        return hasTransition;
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
                if (element.LookupNamespace(prefix) is not { } uri) continue;
                string localName = colon < 0 ? "*" : value.Substring(colon + 1);
                (scope ??= new Scope(inherited, new List<(MatchingRule, string, string)>())).Names.Add((rule, uri, localName));
            }
        }
    }

    private static void CheckMustUnderstand(OfficeXmlNode element, OfficeOpenXmlFileFormatVersion target) {
        if (element.Attribute(Mc, "MustUnderstand") is not { } required) return;
        foreach (string prefix in required.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
            if (!Understands(element.LookupNamespace(prefix), target))
                throw new XmlException($"The presentation part requires an unsupported namespace for prefix '{prefix}'.");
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

    internal static bool UnderstandsNamespace(string? uri, OfficeOpenXmlFileFormatVersion target) => Understands(uri, target);

    private static bool Understands(string? uri, OfficeOpenXmlFileFormatVersion target) =>
        uri != null && (uri.Length == 0 ||
            OfficeXmlNamespaces.TryGetKnownId(uri, out int id) && OfficeXmlNamespaces.IsEcma376(id) ||
            ExtensionVersions.TryGetValue(uri, out OfficeOpenXmlFileFormatVersion minimum) && target >= minimum);
}
