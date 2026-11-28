using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Word {

    /// <summary>
    /// Defines hyperlink target frames.
    /// </summary>
    public enum WordHyperlinkTargetFrame {
        /// <summary>
        /// opens in the current window
        /// </summary>
        _top,
        /// <summary>
        /// Opens in the current window
        /// </summary>
        _self,
        /// <summary>
        /// opens in the parent of the current frame
        /// </summary>
        _parent,
        /// <summary>
        /// opens in a new web browser window
        /// </summary>
        _blank
    }

    /// <summary>
    /// Represents a hyperlink element within a Word document.
    /// Provides helper methods for modifying hyperlink text,
    /// formatting, and target information.
    /// </summary>
    public class WordHyperLink : WordElement {
        private WordParagraph? _authoringParagraph;
        private readonly WordDocument _document;
        private readonly OfficeXmlNode _paragraphNode;
        private readonly OfficeXmlNode _activeRunNode;

        internal OfficeXmlNode ElementNode { get; }
        internal Hyperlink _hyperlink => (Hyperlink)ElementNode.SdkElement!;
        internal Run? _run => RunNode.SdkElement as Run;
        internal RunProperties? _runProperties => PropertiesNode.SdkElement as RunProperties;
        internal OfficeXmlNode PropertiesNode => RunNode.WChild("rPr");

        /// <summary>Gets the paragraph containing this hyperlink.</summary>
        public WordParagraph Paragraph => _authoringParagraph ?? WordParagraph.WrapHyperlink(_document, _paragraphNode, ElementNode);

        /// <summary>Gets editable formatted text runs belonging to this hyperlink.</summary>
        public IReadOnlyList<WordParagraph> Runs => ElementNode.ContentDescendants(WordXml.W, "r")
            .Select(run => WordParagraph.WrapHyperlink(_document, _paragraphNode, ElementNode, run)).ToArray();

        /// <summary>Gets or sets the URI of the hyperlink.</summary>
        public Uri? Uri {
            get {
                string? target = ResolveStoryPart(_document, _paragraphNode)?.HyperlinkTarget(Id);
                return System.Uri.TryCreate(target, UriKind.RelativeOrAbsolute, out Uri? uri) ? uri : null;
            }
            set {
                if (value != null) Id = AddRelationship(value);
            }
        }

        /// <summary>Gets or sets the hyperlink relationship's identifier.</summary>
        public string? Id {
            get => ElementNode.Attribute(WordXml.R, "id");
            set {
                ElementNode.SetAttribute(WordXml.R, "id", value);
                MarkChanged();
            }
        }

        private OfficeXmlNode RunNode => !_activeRunNode.IsNone && _activeRunNode.AncestorOrSelf(WordXml.W, "hyperlink") == ElementNode
            ? _activeRunNode : ElementNode.ContentDescendants(WordXml.W, "r").FirstOrDefault();

        internal static WordPartView? ResolveStoryPart(WordDocument document, OfficeXmlNode paragraph) {
            WordPartView? main = WordPackageView.For(document).Main;
            if (main == null) return null;
            OfficeXmlNode root = paragraph;
            while (!root.Parent.IsNone) root = root.Parent;
            string? relationshipType = root.NamespaceId == WordXml.W ? root.LocalName switch {
                "hdr" => WordPackageView.HeaderRelationshipType,
                "ftr" => WordPackageView.FooterRelationshipType,
                "footnotes" => WordPackageView.FootnotesRelationshipType,
                "endnotes" => WordPackageView.EndnotesRelationshipType,
                "comments" => WordPackageView.CommentsRelationshipType,
                _ => null
            } : null;
            return relationshipType == null ? main : main.Parts(relationshipType).FirstOrDefault(part => part.Root == root);
        }

        private string AddRelationship(Uri uri) {
            WordPartView owner = ResolveStoryPart(_document, _paragraphNode)
                ?? throw new InvalidOperationException("Unable to resolve hyperlink relationship owner.");
            return owner.AddHyperlinkRelationship(uri.OriginalString, isExternal: true);
        }

        private void MarkChanged() {
            if (ElementNode.Tree != null) _document._ownedModel?.MarkChanged();
        }

        private void SetValue(string name, string? value) {
            ElementNode.SetAttribute(WordXml.W, name, value);
            MarkChanged();
        }

        // Relationship ids are unique within their owner, which indexes them, so a lookup doesn't
        // walk every hyperlink relationship of the part as searching HyperlinkRelationships does.
        internal static HyperlinkRelationship? FindHyperlinkRelationship(OpenXmlPartContainer? owner, string? id) {
            if (owner == null || string.IsNullOrEmpty(id)) return null;
            try {
                return owner.GetReferenceRelationship(id!) as HyperlinkRelationship;
            } catch (KeyNotFoundException) {
                return null;
            }
        }

        internal static OpenXmlPart? ResolveRelationshipPart(WordDocument document, OpenXmlElement paragraph) {
            OpenXmlElement? parent = paragraph.Parent;
            while (parent != null && parent is not Body && parent is not Header && parent is not Footer && parent is not Footnote && parent is not Endnote && parent is not Comment) {
                parent = parent.Parent;
            }

            HeaderPart? headerPart = (parent as Header)?.HeaderPart;
            if (headerPart != null) {
                return headerPart;
            }

            FooterPart? footerPart = (parent as Footer)?.FooterPart;
            if (footerPart != null) {
                return footerPart;
            }

            MainDocumentPart? mainPart = document._wordprocessingDocument?.MainDocumentPart;
            if (parent is Footnote) {
                return mainPart?.FootnotesPart;
            }

            if (parent is Endnote) {
                return mainPart?.EndnotesPart;
            }

            if (parent is Comment) {
                return mainPart?.WordprocessingCommentsPart;
            }

            return mainPart;
        }

        /// <summary>
        /// Indicates whether the hyperlink uses the mailto scheme.
        /// </summary>
        public bool IsEmail => Uri?.Scheme == Uri.UriSchemeMailto;

        /// <summary>
        /// Gets the email address if the hyperlink is a mailto link.
        /// </summary>
        public string EmailAddress {
            get {
                var uri = Uri;
                if (uri != null && IsEmail) {
                    return uri.AbsoluteUri.Replace(uri.PathAndQuery, "").Replace("mailto:", "");
                }

                return string.Empty;
            }
        }

        /// <summary>
        /// Gets or sets whether the hyperlink is marked as visited.
        /// </summary>
        public bool History {
            get {
                return WordXml.ParseOnOff(ElementNode.WAttr("history")) ?? false;
            }
            set {
                SetValue("history", value ? "true" : "false");
            }
        }

        /// <summary>
        /// Specifies a location in the target of the hyperlink, in the case in which the link is an external link.
        /// </summary>
        public string? DocLocation {
            get {
                return ElementNode.WAttr("docLocation");
            }
            set {
                SetValue("docLocation", value);
            }
        }

        /// <summary>
        /// Specifies the name of a bookmark within the document.
        /// See Bookmark. If the attribute is omitted, then the default behavior is to navigate to the start of the document.
        /// If the r:id attribute is specified, then the anchor attribute is ignored.
        /// </summary>
        public string? Anchor {
            get {
                return ElementNode.WAttr("anchor");
            }
            set {
                SetValue("anchor", value);
            }
        }

        /// <summary>
        /// Gets or sets the tooltip displayed when hovering over the hyperlink.
        /// </summary>
        public string? Tooltip {
            get {
                return ElementNode.WAttr("tooltip");
            }
            set {
                // Null removes the attribute; an attribute without a value would be written as an empty tooltip.
                SetValue("tooltip", value);
            }
        }

        /// <summary>
        /// Gets or sets the target frame for the hyperlink.
        /// </summary>
        public WordHyperlinkTargetFrame? TargetFrame {
            get {
                string? target = ElementNode.WAttr("tgtFrame");
                if (!string.IsNullOrEmpty(target)) {
                    var targetFrame = (WordHyperlinkTargetFrame)Enum.Parse(typeof(WordHyperlinkTargetFrame), target, true);
                    return targetFrame;
                }

                return null;
            }
            set {
                SetValue("tgtFrame", value?.ToString());
            }
        }

        /// <summary>
        /// Gets a value indicating whether the hyperlink uses the HTTP or HTTPS scheme.
        /// </summary>
        public bool IsHttp => Uri != null && (Uri.Scheme == Uri.UriSchemeHttps || Uri.Scheme == Uri.UriSchemeHttp);

        /// <summary>
        /// Gets the scheme component of the hyperlink URI.
        /// </summary>
        public string? Scheme => Uri?.Scheme;

        /// <summary>
        /// Gets or sets the display text for the hyperlink.
        /// </summary>
        public string Text {
            get => WordParagraph.ReadVisibleText(ElementNode.WChild("r").WChild("t"));
            set {
                OfficeXmlNode run = ElementNode.WChild("r");
                OfficeXmlNode text = run.WChild("t");
                if (text.IsNone) return;
                if (value == null) {
                    text.Remove();
                    run.Remove();
                } else {
                    text.SetInnerText(value);
                    text.SetAttribute(WordXml.Xml, "space", "preserve");
                }
                MarkChanged();
            }
        }

        /// <summary>Wraps a hyperlink from a package already held by the SDK.</summary>
        internal WordHyperLink(WordDocument document, Paragraph paragraph, Hyperlink hyperlink, Run? activeRun = null)
            : this(document, OfficeXmlNode.FromSdk(paragraph), OfficeXmlNode.FromSdk(hyperlink), OfficeXmlNode.FromSdk(activeRun)) { }

        internal WordHyperLink(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode hyperlink, OfficeXmlNode activeRun = default) {
            _document = document;
            _paragraphNode = paragraph;
            ElementNode = hyperlink;
            _activeRunNode = activeRun;
        }

        internal static IEnumerable<WordHyperLink> EnumerateParagraphLinks(WordDocument document, OfficeXmlNode paragraph) {
            foreach (OfficeXmlNode child in WordFieldInventory.EnumerateFieldContent(paragraph)) {
                if (!child.Is(WordXml.W, "hyperlink")) continue;
                OfficeXmlNode parent = child.Parent;
                while (parent != paragraph && !parent.IsNone &&
                    (parent.Is(WordXml.W, "ins") || parent.Is(WordXml.W, "moveTo") || parent.Is(WordXml.W, "customXml") ||
                     parent.Is(WordXml.Mc, "AlternateContent") || parent.Is(WordXml.Mc, "Choice") || parent.Is(WordXml.Mc, "Fallback"))) {
                    parent = parent.Parent;
                }
                if (parent == paragraph) yield return new WordHyperLink(document, paragraph, child);
            }
        }

        /// <summary>
        /// Removes hyperlink. When specified to remove paragraph it will only do so,
        /// if paragraph is empty or contains only paragraph properties.
        /// </summary>
        /// <param name="includingParagraph"></param>
        public void Remove(bool includingParagraph = true) {
            RemoveHyperLink(includingParagraph);
        }

        /// <summary>
        /// Removes hyperlink and detaches related relationship. When specified
        /// to remove paragraph it will only do so if paragraph is empty or
        /// contains only paragraph properties.
        /// </summary>
        /// <param name="includingParagraph"></param>
        public void RemoveHyperLink(bool includingParagraph = true) {
            string? id = Id;
            if (!string.IsNullOrEmpty(id) && ResolveStoryPart(_document, _paragraphNode) is { } part) {
                if (part.SdkPart is OpenXmlPart sdkPart) {
                    if (FindHyperlinkRelationship(sdkPart, id) is { } relationship) sdkPart.DeleteReferenceRelationship(relationship);
                } else if (part.HyperlinkTarget(id) != null) {
                    OfficeXmlTree tree = part.Package.OwnedPackage.GetRelationships(part.PartName);
                    var root = new OfficeXmlNode(tree, tree.Root);
                    OfficeXmlNode relationship = root.Elements(OfficeXmlNamespaces.PackageRelationships, "Relationship")
                        .FirstOrDefault(candidate => candidate.Attribute("Id") == id);
                    if (!relationship.IsNone) relationship.Remove();
                }
            }

            ElementNode.Remove();
            if (includingParagraph && !_paragraphNode.Elements().Any(child => !child.Is(WordXml.W, "pPr")))
                _paragraphNode.Remove();
            MarkChanged();
        }

        /// <summary>Adds a hyperlink pointing to the specified anchor within the document.</summary>
        public static WordHyperLink AddHyperLink(WordParagraph paragraph, string text, string anchor, bool addStyle = false, string tooltip = "", bool history = true) =>
            AddLink(paragraph, new[] { CreateTextRun(paragraph.ParagraphNode, text) }, anchor, null, addStyle, tooltip, history, moveContent: true);

        /// <summary>Adds a hyperlink pointing to the specified anchor using existing runs.</summary>
        public static WordHyperLink AddHyperLink(WordParagraph paragraph, IEnumerable<WordParagraph> runs, string anchor, bool addStyle = false, string tooltip = "", bool history = true) =>
            AddLink(paragraph, ReadRuns(runs), anchor, null, addStyle, tooltip, history, moveContent: false);

        /// <summary>Adds a hyperlink pointing to an external URI.</summary>
        public static WordHyperLink AddHyperLink(WordParagraph paragraph, string text, Uri uri, bool addStyle = false, string tooltip = "", bool history = true) =>
            AddLink(paragraph, new[] { CreateTextRun(paragraph.ParagraphNode, text) }, null, uri, addStyle, tooltip, history, moveContent: true);

        /// <summary>Adds a hyperlink pointing to an external URI using existing runs.</summary>
        public static WordHyperLink AddHyperLink(WordParagraph paragraph, IEnumerable<WordParagraph> runs, Uri uri, bool addStyle = false, string tooltip = "", bool history = true) =>
            AddLink(paragraph, ReadRuns(runs), null, uri, addStyle, tooltip, history, moveContent: false);

        internal static WordParagraph AddHyperLinkContent(WordParagraph paragraph, IEnumerable<OfficeXmlNode> inlineContent, string anchor,
            bool addStyle = false, string tooltip = "", bool history = true, bool moveContent = false) =>
            AddLink(paragraph, inlineContent, anchor, null, addStyle, tooltip, history, moveContent).Paragraph;

        internal static WordParagraph AddHyperLinkContent(WordParagraph paragraph, IEnumerable<OfficeXmlNode> inlineContent, Uri uri,
            bool addStyle = false, string tooltip = "", bool history = true, bool moveContent = false) =>
            AddLink(paragraph, inlineContent, null, uri, addStyle, tooltip, history, moveContent).Paragraph;

        private static IEnumerable<OfficeXmlNode> ReadRuns(IEnumerable<WordParagraph> runs) {
            ArgumentNullException.ThrowIfNull(runs);
            return runs.Select(run => run?.InlineRunNode ?? default).Where(run => !run.IsNone);
        }

        private static WordHyperLink AddLink(WordParagraph paragraph, IEnumerable<OfficeXmlNode> inlineContent, string? anchor,
            Uri? uri, bool addStyle, string tooltip, bool history, bool moveContent) {
            ArgumentNullException.ThrowIfNull(paragraph);
            ArgumentNullException.ThrowIfNull(inlineContent);
            OfficeXmlNode parent = paragraph.ParagraphNode;
            OfficeXmlNode link = parent.CreateElement(WordXml.W, "hyperlink");
            link.SetAttribute(WordXml.W, "anchor", anchor);
            if (uri != null) {
                WordPartView owner = ResolveStoryPart(paragraph._document, parent)
                    ?? throw new InvalidOperationException("Unable to resolve hyperlink relationship owner.");
                link.SetAttribute(WordXml.R, "id", owner.AddHyperlinkRelationship(uri.OriginalString, isExternal: true));
            }
            link.SetAttribute(WordXml.W, "history", history ? "true" : "false");
            if (!string.IsNullOrEmpty(tooltip)) link.SetAttribute(WordXml.W, "tooltip", tooltip);

            foreach (OfficeXmlNode element in inlineContent) {
                if (element.Is(WordXml.W, "pPr")) continue;
                OfficeXmlNode content = moveContent ? element : element.Clone();
                if (moveContent && !element.Parent.IsNone) element.Remove();
                content = WordParagraph.InsertBeforeTerminalExtension(link, content);
                if (!addStyle) continue;
                if (content.Is(WordXml.W, "r")) ApplyHyperlinkStyle(content);
                foreach (OfficeXmlNode run in content.ContentDescendants(WordXml.W, "r")) ApplyHyperlinkStyle(run);
            }

            paragraph.MarkInlineEdit(parent);
            link = WordParagraph.InsertBeforeTerminalExtension(parent, link);
            paragraph.SetInlineHyperlink(link);
            return new WordHyperLink(paragraph._document, parent, link) { _authoringParagraph = paragraph };
        }

        private static OfficeXmlNode CreateTextRun(OfficeXmlNode owner, string text) {
            OfficeXmlNode run = owner.CreateElement(WordXml.W, "r");
            OfficeXmlNode value = run.Append(run.CreateElement(WordXml.W, "t"));
            value.SetInnerText(text);
            value.SetAttribute(WordXml.Xml, "space", "preserve");
            return run;
        }

        internal static void ApplyHyperlinkStyle(OfficeXmlNode run) {
            OfficeXmlNode properties = run.GetOrPrependChild(WordXml.W, "rPr");
            if (properties.WChild("rStyle").IsNone)
                properties.AddOrdered(WordXml.W, "rStyle", WRPrView.Order).SetAttribute(WordXml.W, "val", "Hyperlink");
            if (properties.WChild("color").IsNone) {
                OfficeXmlNode color = properties.AddOrdered(WordXml.W, "color", WRPrView.Order);
                color.SetAttribute(WordXml.W, "themeColor", "hyperlink");
                color.SetAttribute(WordXml.W, "val", "0000FF");
            }
            if (properties.WChild("u").IsNone)
                properties.AddOrdered(WordXml.W, "u", WRPrView.Order).SetAttribute(WordXml.W, "val", "single");
        }

        /// <summary>
        /// Creates a hyperlink inserted after the reference link while copying
        /// the reference formatting.
        /// </summary>
        /// <param name="reference">Existing hyperlink used for formatting.</param>
        /// <param name="newText">Text for the new hyperlink.</param>
        /// <param name="newUri">Destination of the new hyperlink.</param>
        /// <returns>Newly created hyperlink.</returns>
        public static WordHyperLink CreateFormattedHyperlink(WordHyperLink reference, string newText, Uri newUri) {
            ArgumentNullException.ThrowIfNull(reference);

            return reference.InsertFormattedHyperlinkAfter(newText, newUri);
        }

        /// <summary>
        /// Inserts a hyperlink after this hyperlink and copies this link's formatting.
        /// </summary>
        /// <param name="newText">Text for the new hyperlink.</param>
        /// <param name="newUri">Destination of the new hyperlink.</param>
        /// <returns>The inserted hyperlink.</returns>
        public WordHyperLink InsertFormattedHyperlinkAfter(string newText, Uri newUri) =>
            InsertFormattedHyperlink(newText, newUri, before: false);

        /// <summary>
        /// Inserts a hyperlink before this hyperlink and copies this link's formatting.
        /// </summary>
        /// <param name="newText">Text for the new hyperlink.</param>
        /// <param name="newUri">Destination of the new hyperlink.</param>
        /// <returns>The inserted hyperlink.</returns>
        public WordHyperLink InsertFormattedHyperlinkBefore(string newText, Uri newUri) =>
            InsertFormattedHyperlink(newText, newUri, before: true);

        private WordHyperLink InsertFormattedHyperlink(string text, Uri uri, bool before) {
            ArgumentNullException.ThrowIfNull(text);
            ArgumentNullException.ThrowIfNull(uri);
            OfficeXmlNode link = ElementNode.CreateElement(WordXml.W, "hyperlink");
            link.SetAttribute(WordXml.R, "id", AddRelationship(uri));
            link.SetAttribute(WordXml.W, "history", ElementNode.WAttr("history"));
            OfficeXmlNode run = link.Append(CreateTextRun(link, text));
            if (!PropertiesNode.IsNone) run.InsertBefore(PropertiesNode.Clone(), run.FirstChild);
            link = ElementNode.Parent.InsertBefore(link, before ? ElementNode : ElementNode.NextSibling);
            MarkChanged();
            return new WordHyperLink(_document, _paragraphNode, link);
        }

        /// <summary>
        /// Creates a copy of the given hyperlink and inserts it after the source link.
        /// </summary>
        /// <param name="reference">Hyperlink to duplicate.</param>
        /// <returns>The duplicated hyperlink.</returns>
        public static WordHyperLink DuplicateHyperlink(WordHyperLink reference) {
            ArgumentNullException.ThrowIfNull(reference);

            OfficeXmlNode duplicate = reference.ElementNode.InsertAfterSelf(reference.ElementNode.Clone());
            reference.MarkChanged();
            return new WordHyperLink(reference._document, reference._paragraphNode, duplicate);
        }

        /// <summary>
        /// Copies run formatting from another hyperlink to this hyperlink.
        /// </summary>
        /// <param name="reference">Hyperlink to copy formatting from.</param>
        public void CopyFormattingFrom(WordHyperLink reference) {
            ArgumentNullException.ThrowIfNull(reference);

            OfficeXmlNode run = RunNode;
            if (run.IsNone) run = WordParagraph.InsertBeforeTerminalExtension(ElementNode, ElementNode.CreateElement(WordXml.W, "r"));
            run.RemoveChildren(WordXml.W, "rPr");
            if (!reference.PropertiesNode.IsNone) run.InsertBefore(reference.PropertiesNode.Clone(), run.FirstChild);
            MarkChanged();
        }
    }
}
