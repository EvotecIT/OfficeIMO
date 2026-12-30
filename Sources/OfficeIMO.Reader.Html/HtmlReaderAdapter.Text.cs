using OfficeIMO.Html;
using System.Text;

namespace OfficeIMO.Reader.Html;

internal static partial class HtmlReaderAdapter {
    /// <summary>Which blocks an element's children emit, so each text appears in exactly one of them.</summary>
    private enum HtmlTextScope {
        /// <summary>No block holds the text yet. Text outside blocks becomes paragraphs.</summary>
        Flow,
        /// <summary>
        /// Like <see cref="Flow"/>, inside a figure or form. Its block takes the text up to the first nested block, so
        /// the text after that block stays after it. The text of form controls is part of the form's text.
        /// </summary>
        Container,
        /// <summary>The enclosing block holds the loose text. Nested blocks hold their own.</summary>
        Owned,
        /// <summary>Like <see cref="Owned"/>, and paragraphs belong to the list item.</summary>
        ListItem,
        /// <summary>The enclosing block holds all text. Only nested tables, images and media remain separate.</summary>
        Captured,
        /// <summary>The enclosing block replaces everything inside it.</summary>
        Suppressed
    }

    /// <summary>Joins texts with one space where the source separates them.</summary>
    private sealed class HtmlTextJoiner {
        private readonly StringBuilder _builder = new StringBuilder();
        private bool _separated;

        internal void Separate() => _separated = true;

        internal void Append(string text) {
            if (text.Length == 0) return;
            if (_separated && _builder.Length > 0) _builder.Append(' ');
            _separated = false;
            _builder.Append(text);
        }

        public override string ToString() => _builder.ToString();
    }

    /// <summary>
    /// A paragraph built from text that stands outside any block, such as text between child elements of a div, or a
    /// figure or form that collects the text before its first nested block.
    /// </summary>
    private sealed class HtmlLooseParagraph {
        internal HtmlLooseParagraph(OfficeDocumentBlock block, HtmlLogicalNode? container) {
            Block = block;
            Container = container;
        }

        internal OfficeDocumentBlock Block { get; }
        /// <summary>The figure or form whose block this is. Lines inside it do not end the text.</summary>
        internal HtmlLogicalNode? Container { get; }
        internal HtmlTextJoiner Text { get; } = new HtmlTextJoiner();
    }

    private static bool EmitsHtmlBlock(HtmlLogicalNode node, HtmlTextScope scope) {
        if (!IsHtmlBlock(node.Kind) || IsHtmlLayoutTable(node)) return false;
        return scope switch {
            HtmlTextScope.Suppressed => false,
            HtmlTextScope.Captured => node.Kind is HtmlLogicalNodeKind.Table or HtmlLogicalNodeKind.Image or HtmlLogicalNodeKind.Media,
            // A paragraph inside a list item is already part of the item's text. Emitting it again would
            // repeat it and end the list before the item's nested lists.
            HtmlTextScope.ListItem => node.Kind != HtmlLogicalNodeKind.Paragraph,
            _ => true
        };
    }

    private static HtmlTextScope GetHtmlChildScope(HtmlLogicalNode node, HtmlTextScope scope) {
        if (scope == HtmlTextScope.Suppressed) return scope;
        switch (node.Kind) {
            case HtmlLogicalNodeKind.Quote:
            case HtmlLogicalNodeKind.Footnote:
                return HtmlTextScope.Suppressed;
            case HtmlLogicalNodeKind.Table when !IsHtmlLayoutTable(node):
                return HtmlTextScope.Captured;
        }
        if (scope == HtmlTextScope.Captured) return scope;
        switch (node.Kind) {
            case HtmlLogicalNodeKind.Heading:
            case HtmlLogicalNodeKind.Code:
            case HtmlLogicalNodeKind.Paragraph:
            case HtmlLogicalNodeKind.Image:
            case HtmlLogicalNodeKind.Media:
            case HtmlLogicalNodeKind.FormControl when scope != HtmlTextScope.Container:
            case HtmlLogicalNodeKind.Metadata:
                return HtmlTextScope.Captured;
            case HtmlLogicalNodeKind.ListItem:
                return HtmlTextScope.ListItem;
            case HtmlLogicalNodeKind.Figure:
            case HtmlLogicalNodeKind.Form:
                return HtmlTextScope.Container;
            // The text of a list is left out of the block around it.
            case HtmlLogicalNodeKind.List:
                return HtmlTextScope.Flow;
        }
        // Text for browsers without the feature is not document text.
        return IsHtmlFlow(scope) && IsHtmlFallbackContent(node) ? HtmlTextScope.Owned : scope;
    }

    /// <summary>Whether text without a block of its own is still to be placed in one.</summary>
    private static bool IsHtmlFlow(HtmlTextScope scope) => scope is HtmlTextScope.Flow or HtmlTextScope.Container;

    private static bool IsHtmlFallbackContent(HtmlLogicalNode node) => node.Name is "noscript" or "iframe" or "noembed" or "noframes";

    /// <summary>A table declared as mere layout holds ordinary content instead of data.</summary>
    private static bool IsHtmlLayoutTable(HtmlLogicalNode node) =>
        node.Kind == HtmlLogicalNodeKind.Table && node.Attributes.TryGetValue("role", out string? role)
        && (ContainsHtmlToken(role, "presentation") || ContainsHtmlToken(role, "none"));

    private static bool ContainsHtmlBlockLevel(HtmlLogicalNode node) =>
        node.Children.Any(static child => child.IsBlockLevel || ContainsHtmlBlockLevel(child));

    /// <summary>The text a block shows, without nested blocks that show their own.</summary>
    private static string GetHtmlBlockText(HtmlLogicalNode node) {
        string text = GetHtmlOwnText(node, node.Kind switch {
            HtmlLogicalNodeKind.ListItem => static child => child.Kind == HtmlLogicalNodeKind.List || IsHtmlDataTable(child),
            _ => static _ => false
        });
        return text.Length > 0 ? text : node.AccessibleName ?? string.Empty;
    }

    private static string GetHtmlCellText(HtmlLogicalNode cell) => GetHtmlOwnText(cell, IsHtmlDataTable);

    private static string GetHtmlNodeText(HtmlLogicalNode node) => GetHtmlOwnText(node, static _ => false);

    private static bool IsHtmlDataTable(HtmlLogicalNode node) => node.Kind == HtmlLogicalNodeKind.Table && !IsHtmlLayoutTable(node);

    private static string GetHtmlOwnText(HtmlLogicalNode node, Func<HtmlLogicalNode, bool> hasOwnBlock) {
        if (node.Text.Length > 0) return node.Text;
        var text = new HtmlTextJoiner();
        AppendHtmlText(node, text, hasOwnBlock);
        return text.ToString();
    }

    private static void AppendHtmlText(HtmlLogicalNode node, HtmlTextJoiner text, Func<HtmlLogicalNode, bool> hasOwnBlock) {
        foreach (HtmlLogicalNode child in node.Children) {
            if (child.Kind == HtmlLogicalNodeKind.Metadata) continue;
            if (hasOwnBlock(child)) {
                text.Separate();
                continue;
            }
            if (child.SeparatedBefore) text.Separate();
            // Preformatted text keeps its line breaks only in its own block.
            if (child.Text.Length > 0 && child.Kind != HtmlLogicalNodeKind.Code) text.Append(child.Text);
            else AppendHtmlText(child, text, hasOwnBlock);
            if (child.SeparatedAfter) text.Separate();
        }
    }
}
