using AngleSharp.Dom;
using AngleSharp.Html.Dom;

namespace OfficeIMO.Html;

/// <summary>
/// Composes declarative shadow roots, and Chromium's MHTML serialization of them, on the private render clone.
/// The resulting light DOM is intentionally a static approximation of slot distribution.
/// </summary>
internal static class HtmlSerializedShadowRootProjector {
    internal static void Apply(IHtmlDocument document, HtmlRenderOptions options,
        HtmlDiagnosticReport diagnostics, CancellationToken cancellationToken) {
        if (options.SerializedShadowRoots == HtmlSerializedShadowRoots.Disabled || document.DocumentElement == null) return;

        bool snapshots = options.SerializedShadowRoots == HtmlSerializedShadowRoots.Enabled;
        if (document.QuerySelector(snapshots ? "template[shadowrootmode],template[shadowmode]" : "template[shadowrootmode]") == null) return;
        int projected = 0;
        int trees = 0;
        int omittedStylesheets = 0;
        int visited = 0;
        var pending = new Stack<IElement>();
        pending.Push(document.DocumentElement);
        while (pending.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            IElement host = pending.Pop();
            if (++visited > options.MaxHtmlNodes) {
                throw HtmlDomLimit.Exceeded(HtmlRenderDiagnosticCodes.NodeLimitExceeded,
                    "Serialized shadow-root projection exceeded the configured DOM node limit.",
                    nameof(HtmlRenderOptions.MaxHtmlNodes), visited, options.MaxHtmlNodes);
            }

            IHtmlTemplateElement? snapshot = host.Children
                .OfType<IHtmlTemplateElement>()
                .FirstOrDefault(template => IsShadowRoot(template, snapshots));
            if (snapshot != null) {
                bool declarative = IsShadowMode(snapshot.GetAttribute("shadowrootmode"));
                string? tree = declarative ? (++trees).ToString(System.Globalization.CultureInfo.InvariantCulture) : null;
                omittedStylesheets += ComposeHost(host, snapshot, snapshots, tree, cancellationToken);
                if (!declarative) projected++;
            }

            foreach (IElement child in host.Children.Reverse()) {
                if (child is not IHtmlTemplateElement) pending.Push(child);
            }
        }

        if (projected > 0) diagnostics.Add("OfficeIMO.Html", HtmlRenderDiagnosticCodes.SerializedShadowRootApproximated,
            "Shadow-root content was composed for static rendering without its own styles; script-driven behavior is not reproduced.",
            detail: "hosts=" + projected, lossKind: OfficeConversionLossKind.Approximation);
        if (omittedStylesheets > 0) {
            diagnostics.Add("OfficeIMO.Html", HtmlRenderDiagnosticCodes.SerializedShadowStyleOmitted,
                "Linked stylesheets of a shadow tree, and all styles of a serialized shadow snapshot, were omitted rather than applied to unrelated document content.",
                detail: "stylesheets=" + omittedStylesheets, lossKind: OfficeConversionLossKind.Omission);
        }
    }

    private static bool IsShadowMode(string? value) =>
        string.Equals(value, "open", StringComparison.OrdinalIgnoreCase)
        || string.Equals(value, "closed", StringComparison.OrdinalIgnoreCase);

    private static bool IsShadowRoot(IElement template, bool snapshots) =>
        IsShadowMode(template.GetAttribute("shadowrootmode")) || snapshots && IsShadowMode(template.GetAttribute("shadowmode"));

    private static int ComposeHost(IElement host, IHtmlTemplateElement snapshot, bool snapshots, string? tree,
        CancellationToken cancellationToken) {
        INode[] lightChildren = host.ChildNodes.Where(child => !ReferenceEquals(child, snapshot)).ToArray();
        INode[] shadowChildren = snapshot.Content.ChildNodes.ToArray();
        foreach (INode child in host.ChildNodes.ToArray()) host.RemoveChild(child);
        foreach (INode child in shadowChildren) host.AppendChild(child);
        int omittedStylesheets = ScopeTree(host, shadowChildren, tree, cancellationToken);

        IElement[] slots = host.QuerySelectorAll("slot").ToArray();
        var nestedShadowHosts = new HashSet<IElement>(host.QuerySelectorAll("template")
            .OfType<IHtmlTemplateElement>()
            .Where(template => IsShadowRoot(template, snapshots))
            .Select(template => template.ParentElement)
            .OfType<IElement>()
            .Where(parent => !ReferenceEquals(parent, host)));
        var lightBySlot = new Dictionary<string, List<INode>>(StringComparer.Ordinal);
        foreach (INode child in lightChildren) {
            if (!IsSlotAssignable(child)) continue;
            string name = SlotName(child);
            if (!lightBySlot.TryGetValue(name, out List<INode>? matches)) {
                matches = new List<INode>();
                lightBySlot.Add(name, matches);
            }
            matches.Add(child);
        }
        var filledNames = new HashSet<string>(StringComparer.Ordinal);
        foreach (IElement slot in slots) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!IsDescendantOf(slot, host) || slot.Parent == null) continue;
            string name = slot.GetAttribute("name") ?? string.Empty;
            INode[] assigned = filledNames.Add(name)
                && lightBySlot.TryGetValue(name, out List<INode>? matches)
                ? matches.ToArray()
                : Array.Empty<INode>();
            if (tree != null) foreach (IElement child in assigned.OfType<IElement>()) HtmlShadowScope.MarkSlotted(child, tree, name);
            if (IsInsideNestedShadowHost(slot, host, nestedShadowHosts)) {
                if (assigned.Length > 0) {
                    foreach (INode child in slot.ChildNodes.ToArray()) slot.RemoveChild(child);
                    foreach (INode child in assigned) slot.AppendChild(child);
                }
                continue;
            }
            INode[] content = assigned.Length > 0 ? assigned : slot.ChildNodes.ToArray();
            INode parent = slot.Parent;
            foreach (INode child in content) parent.InsertBefore(child, slot);
            parent.RemoveChild(slot);
        }
        return omittedStylesheets;
    }

    /// <summary>
    /// Moves the styles of a declarative tree to the document head, scoped to the tree. Linked stylesheets, and all
    /// styles of a serialized snapshot, are removed so that they cannot style the rest of the page.
    /// </summary>
    private static int ScopeTree(IElement host, IEnumerable<INode> shadowChildren, string? tree,
        CancellationToken cancellationToken) {
        int omitted = 0;
        var styles = new List<IElement>();
        var pending = new Stack<INode>(shadowChildren.Reverse());
        while (pending.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            INode node = pending.Pop();
            if (node is not IElement element) continue;
            if (tree != null) element.SetAttribute(HtmlShadowScope.TreeAttribute, tree);
            bool style = element.TagName.Equals("style", StringComparison.OrdinalIgnoreCase);
            if (style
                || element.TagName.Equals("link", StringComparison.OrdinalIgnoreCase)
                && (element.GetAttribute("rel") ?? string.Empty).Split((char[]?)null,
                    StringSplitOptions.RemoveEmptyEntries).Contains("stylesheet", StringComparer.OrdinalIgnoreCase)) {
                node.Parent?.RemoveChild(node);
                if (style && tree != null) styles.Add(element);
                else omitted++;
                continue;
            }
            for (int index = element.ChildNodes.Length - 1; index >= 0; index--)
                pending.Push(element.ChildNodes[index]);
        }
        if (tree == null) return omitted;
        HtmlShadowScope.MarkHost(host, tree);
        INode? head = (host.Owner as IHtmlDocument)?.Head;
        INode? first = head?.FirstChild;
        foreach (IElement style in styles) {
            style.TextContent = HtmlShadowScope.RewriteSelectors(HtmlStyleElementText.Read(style) ?? string.Empty, tree);
            // Page rules come later in the cascade and win over equal rules about the host and slotted nodes.
            head?.InsertBefore(style, first);
        }
        return omitted;
    }

    private static bool IsSlotAssignable(INode node) => node is IElement || node is IText;

    private static string SlotName(INode node) => node is IElement element
        ? element.GetAttribute("slot") ?? string.Empty
        : string.Empty;

    private static bool IsDescendantOf(INode node, INode ancestor) {
        for (INode? current = node.Parent; current != null; current = current.Parent) {
            if (ReferenceEquals(current, ancestor)) return true;
        }
        return false;
    }

    private static bool IsInsideNestedShadowHost(INode slot, IElement outerHost,
        HashSet<IElement> nestedShadowHosts) {
        for (IElement? ancestor = slot.ParentElement; ancestor != null
             && !ReferenceEquals(ancestor, outerHost); ancestor = ancestor.ParentElement) {
            if (nestedShadowHosts.Contains(ancestor)) return true;
        }
        return false;
    }
}
