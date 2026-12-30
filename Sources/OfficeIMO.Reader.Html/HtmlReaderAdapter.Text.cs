using OfficeIMO.Html;
using System.Text;

namespace OfficeIMO.Reader.Html;

internal static partial class HtmlReaderAdapter {
    /// <summary>
    /// How the text inside an element reaches a block. Text is read in source order and belongs to exactly one block:
    /// the open one, which a nested block closes. Text after a nested block starts a paragraph of its own.
    /// </summary>
    private enum HtmlTextScope {
        /// <summary>Text goes to the open block and opens a paragraph when there is none.</summary>
        Flow,
        /// <summary>Like <see cref="Flow"/>, and a paragraph is only a line of the open block, as in a list item.</summary>
        Lines,
        /// <summary>Text for browsers without a feature is not document text. It counts only inside a block of its own.</summary>
        Fallback,
        /// <summary>The enclosing block already holds the text. Only nested tables, images and media remain separate.</summary>
        Captured,
        /// <summary>Like <see cref="Captured"/>, in code, whose text leaves out the texts of images and media.</summary>
        Preformatted,
        /// <summary>The enclosing block replaces everything inside it.</summary>
        Suppressed
    }

    /// <summary>Joins texts with one space where the source separates them.</summary>
    private sealed class HtmlTextJoiner {
        private readonly StringBuilder _builder = new StringBuilder();
        private bool _separated;

        internal int Length => _builder.Length;

        internal void Separate() => _separated = true;

        internal void Append(string text) {
            if (text.Length == 0) return;
            if (_separated && _builder.Length > 0) _builder.Append(' ');
            _separated = false;
            _builder.Append(text);
        }

        internal void AppendSeparated(string text) {
            Separate();
            Append(text);
            Separate();
        }

        public override string ToString() => _builder.ToString();
    }

    /// <summary>
    /// The block that currently receives text: a paragraph, heading, list item, figure or form, or a paragraph opened
    /// for text that stands outside any of them, such as text between child elements of a div.
    /// </summary>
    private sealed class HtmlTextBlock {
        internal HtmlTextBlock(OfficeDocumentBlock block, HtmlLogicalNode? container) {
            Block = block;
            Container = container;
        }

        internal OfficeDocumentBlock Block { get; }
        /// <summary>The element whose block this is. Lines inside it do not end the text.</summary>
        internal HtmlLogicalNode? Container { get; }
        internal HtmlTextJoiner Text { get; } = new HtmlTextJoiner();

        /// <summary>The pictures in the text, with their offsets.</summary>
        internal List<(ReaderLocation Location, int Offset)> Pictures { get; } = new();
    }

    private static bool EmitsHtmlBlock(HtmlLogicalNode node, HtmlTextScope scope, HtmlTextBlock? open) {
        if (!IsHtmlBlock(node.Kind) || IsHtmlLayoutTable(node)) return false;
        return scope switch {
            HtmlTextScope.Suppressed => false,
            HtmlTextScope.Captured or HtmlTextScope.Preformatted => node.Kind is HtmlLogicalNodeKind.Table || IsHtmlPicture(node),
            // Emitting a paragraph of a list item again would end the list before the item's nested lists.
            HtmlTextScope.Lines => node.Kind != HtmlLogicalNodeKind.Paragraph || open?.Container == null,
            _ => true
        };
    }

    private static HtmlTextScope GetHtmlChildScope(HtmlLogicalNode node, HtmlTextScope scope) {
        if (scope == HtmlTextScope.Suppressed) return scope;
        switch (node.Kind) {
            // Inside captured text they have no block of their own that could hold a nested table.
            case HtmlLogicalNodeKind.Quote when scope is not (HtmlTextScope.Captured or HtmlTextScope.Preformatted):
            case HtmlLogicalNodeKind.Footnote when scope is not (HtmlTextScope.Captured or HtmlTextScope.Preformatted):
                return HtmlTextScope.Suppressed;
            case HtmlLogicalNodeKind.Table when !IsHtmlLayoutTable(node):
            case HtmlLogicalNodeKind.Image:
            case HtmlLogicalNodeKind.Media:
            case HtmlLogicalNodeKind.Metadata:
                return HtmlTextScope.Captured;
        }
        if (scope is HtmlTextScope.Captured or HtmlTextScope.Preformatted) return scope;
        switch (node.Kind) {
            case HtmlLogicalNodeKind.Code:
                return HtmlTextScope.Preformatted;
            case HtmlLogicalNodeKind.Heading:
            case HtmlLogicalNodeKind.Paragraph:
            case HtmlLogicalNodeKind.ListItem:
                return HtmlTextScope.Lines;
            case HtmlLogicalNodeKind.Figure:
            case HtmlLogicalNodeKind.Form:
            case HtmlLogicalNodeKind.List:
                return HtmlTextScope.Flow;
        }
        if (node.Name is "figcaption" or "label") return HtmlTextScope.Lines;
        return scope == HtmlTextScope.Flow && IsHtmlFallbackContent(node) ? HtmlTextScope.Fallback : scope;
    }

    /// <summary>Whether the block takes its text from the elements inside it as they are read.</summary>
    private static bool CollectsHtmlText(HtmlLogicalNode node) => node.Kind is HtmlLogicalNodeKind.Paragraph or HtmlLogicalNodeKind.Heading
        or HtmlLogicalNodeKind.ListItem or HtmlLogicalNodeKind.Figure or HtmlLogicalNodeKind.Form;

    /// <summary>Whether the element stands inside a sentence and shows a text only in place of its picture or media.</summary>
    private static bool IsHtmlPicture(HtmlLogicalNode node) => node.Kind is HtmlLogicalNodeKind.Image or HtmlLogicalNodeKind.Media;

    private static bool IsHtmlFallbackContent(HtmlLogicalNode node) => node.Name is "noscript" or "iframe" or "noembed" or "noframes";

    /// <summary>A table declared as mere layout holds ordinary content instead of data.</summary>
    private static bool IsHtmlLayoutTable(HtmlLogicalNode node) =>
        node.Kind == HtmlLogicalNodeKind.Table && node.Attributes.TryGetValue("role", out string? role)
        && (ContainsHtmlToken(role, "presentation") || ContainsHtmlToken(role, "none"));

    private static bool ContainsHtmlBlockLevel(HtmlLogicalNode node) =>
        node.Children.Any(static child => child.IsBlockLevel || ContainsHtmlBlockLevel(child));

    /// <summary>The text of a block that is read as a whole.</summary>
    private static string GetHtmlBlockText(HtmlLogicalNode node) {
        string text = GetHtmlNodeText(node);
        return text.Length > 0 ? text : node.AccessibleName ?? string.Empty;
    }

    /// <summary>The text of a table cell. Nested tables hold their own.</summary>
    private static string GetHtmlCellText(HtmlLogicalNode cell) => GetHtmlNodeText(cell, IsHtmlDataTable);

    private static bool IsHtmlDataTable(HtmlLogicalNode node) => node.Kind == HtmlLogicalNodeKind.Table && !IsHtmlLayoutTable(node);

    private static string GetHtmlNodeText(HtmlLogicalNode node, Func<HtmlLogicalNode, bool>? isSeparate = null) {
        // Preformatted text keeps its line breaks only in its own block.
        if (node.Children.Count == 0 || node.Kind == HtmlLogicalNodeKind.Code) return node.Text;
        var text = new HtmlTextJoiner();
        AppendHtmlText(node, text, isSeparate, node.Kind == HtmlLogicalNodeKind.Footnote);
        return text.ToString();
    }

    private static void AppendHtmlText(HtmlLogicalNode node, HtmlTextJoiner text, Func<HtmlLogicalNode, bool>? isSeparate, bool skipBacklinks) {
        foreach (HtmlLogicalNode child in node.Children) {
            if (child.Kind == HtmlLogicalNodeKind.Metadata || skipBacklinks && IsHtmlFootnoteBacklink(child)) continue;
            bool isPicture = IsHtmlPicture(child);
            if (child.SeparatedBefore || isPicture || isSeparate?.Invoke(child) == true) text.Separate();
            if (isSeparate?.Invoke(child) == true) continue;
            if (isPicture) text.Append(GetHtmlBlockText(child));
            else if (child.Children.Count == 0) text.Append(child.Text);
            else AppendHtmlText(child, text, isSeparate, skipBacklinks);
            if (child.SeparatedAfter || isPicture) text.Separate();
        }
    }
}
