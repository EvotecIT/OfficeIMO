using OfficeIMO.OpenXml.Internal;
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

        /// <summary>Gets the paragraph containing this hyperlink.</summary>
        public WordParagraph Paragraph => _authoringParagraph ?? new WordParagraph(_document, _paragraph, _hyperlink);

        private readonly WordDocument _document;
        private readonly Paragraph _paragraph;
        internal readonly Hyperlink _hyperlink;
        private readonly Run? _activeRun;

        /// <summary>Gets editable formatted text runs belonging to this hyperlink.</summary>
        public IReadOnlyList<WordParagraph> Runs => _hyperlink.Descendants<Run>()
            .Select(run => new WordParagraph(_document, _paragraph, run)).ToArray();

        /// <summary>
        /// Gets or sets the URI of the hyperlink.
        /// </summary>
        public System.Uri? Uri {
            get {
                return FindHyperlinkRelationship(ResolveRelationshipPart(), _hyperlink.Id?.Value)?.Uri;
            }
            set {
                if (value != null) {
                    var part = ResolveRelationshipPart()
                        ?? throw new InvalidOperationException("Unable to resolve hyperlink relationship owner.");
                    var rel = part.AddHyperlinkRelationship(value, true);
                    _hyperlink.Id = rel.Id;
                }
            }
        }

        /// <summary>
        /// Specifies a location in the target of the hyperlink, in the case in which the link is an external link.
        /// </summary>
        public string? Id {
            get {
                return _hyperlink.Id;
            }
            set {
                _hyperlink.Id = value;
            }
        }

        internal Run? _run {
            get {
                if (_activeRun != null && _activeRun.Ancestors<Hyperlink>().Any(owner => ReferenceEquals(owner, _hyperlink))) {
                    return _activeRun;
                }

                return _hyperlink.Descendants<Run>().FirstOrDefault();
            }
        }

        internal RunProperties? _runProperties {
            get {
                return _run?.RunProperties;
            }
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

        private OpenXmlPart? ResolveRelationshipPart() {
            return ResolveRelationshipPart(_document, _paragraph);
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
                return _hyperlink.History?.Value ?? false;
            }
            set {
                _hyperlink.History = value;
            }
        }

        /// <summary>
        /// Specifies a location in the target of the hyperlink, in the case in which the link is an external link.
        /// </summary>
        public string? DocLocation {
            get {
                return _hyperlink.DocLocation;
            }
            set {
                _hyperlink.DocLocation = value;
            }
        }

        /// <summary>
        /// Specifies the name of a bookmark within the document.
        /// See Bookmark. If the attribute is omitted, then the default behavior is to navigate to the start of the document.
        /// If the r:id attribute is specified, then the anchor attribute is ignored.
        /// </summary>
        public string? Anchor {
            get {
                return _hyperlink.Anchor;
            }
            set {
                _hyperlink.Anchor = value;
            }
        }

        /// <summary>
        /// Gets or sets the tooltip displayed when hovering over the hyperlink.
        /// </summary>
        public string? Tooltip {
            get {
                return _hyperlink.Tooltip;
            }
            set {
                // Null removes the attribute; an attribute without a value would be written as an empty tooltip.
                _hyperlink.Tooltip = value == null ? null : new StringValue(value);
            }
        }

        /// <summary>
        /// Gets or sets the target frame for the hyperlink.
        /// </summary>
        public WordHyperlinkTargetFrame? TargetFrame {
            get {
                string? target = _hyperlink.TargetFrame;
                if (!string.IsNullOrEmpty(target)) {
                    var targetFrame = (WordHyperlinkTargetFrame)Enum.Parse(typeof(WordHyperlinkTargetFrame), target, true);
                    return targetFrame;
                }

                return null;
            }
            set {
                _hyperlink.TargetFrame = value?.ToString();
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
            get {
                var run = _hyperlink.ChildElements.OfType<Run>().FirstOrDefault();
                if (run != null) {
                    var text = run.ChildElements.OfType<Text>().FirstOrDefault();
                    if (text != null) {
                        return WordParagraph.ReadVisibleText(OfficeXmlNode.FromSdk(text));
                    }
                }
                return "";
            }
            set {
                var run = _hyperlink.ChildElements.OfType<Run>().FirstOrDefault();
                if (run != null) {
                    var text = run.ChildElements.OfType<Text>().FirstOrDefault();
                    if (text != null) {
                        if (value != null) {
                            text.Text = value;
                            text.Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve;
                        } else {
                            text.Remove();
                            run.Remove();
                        }
                    }
                }
            }
        }

        /// <summary>
        /// Initializes a new instance of the <see cref="WordHyperLink"/> class.
        /// </summary>
        internal WordHyperLink(WordDocument document, Paragraph paragraph, Hyperlink hyperlink) {
            _document = document;
            _paragraph = paragraph;
            _hyperlink = hyperlink;
        }

        internal WordHyperLink(WordDocument document, Paragraph paragraph, Hyperlink hyperlink, Run? activeRun) {
            _document = document;
            _paragraph = paragraph;
            _hyperlink = hyperlink;
            _activeRun = activeRun;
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
            if (!string.IsNullOrEmpty(_hyperlink.Id)) {
                OpenXmlPart? part = ResolveRelationshipPart();
                var rel = FindHyperlinkRelationship(part, _hyperlink.Id?.Value);
                if (rel != null) {
                    part!.DeleteReferenceRelationship(rel);
                }
            }

            _hyperlink.Remove();
            if (includingParagraph) {
                if (this._paragraph.ChildElements.Count == 0) {
                    this._paragraph.Remove();
                } else if (this._paragraph.ChildElements.Count == 1 && this._paragraph.ChildElements.OfType<ParagraphProperties>().Any()) {
                    this._paragraph.Remove();
                }
            }
        }

        /// <summary>
        /// Adds a hyperlink pointing to the specified anchor within the document.
        /// </summary>
        public static WordHyperLink AddHyperLink(WordParagraph paragraph, string text, string anchor, bool addStyle = false, string tooltip = "", bool history = true) {
            Hyperlink hyperlink = new Hyperlink() {
                Anchor = anchor,
                //DocLocation = "",
                History = history,
            };

            Run run = new Run(new Text(text) {
                Space = SpaceProcessingModeValues.Preserve
            });

            // Styling for the hyperlink
            if (addStyle) {
                RunProperties runPropertiesHyperLink = new RunProperties(
                    new RunStyle { Val = "Hyperlink", },
                    new Color { ThemeColor = ThemeColorValues.Hyperlink, Val = "0000FF" },
                    new Underline { Val = UnderlineValues.Single }
                );
                run.RunProperties = runPropertiesHyperLink;
            }

            if (tooltip != "") {
                hyperlink.Tooltip = tooltip;
            }

            hyperlink.Append(run);
            paragraph._paragraph.Append(hyperlink);
            paragraph._hyperlink = hyperlink;
            return new WordHyperLink(paragraph._document, paragraph._paragraph, hyperlink) { _authoringParagraph = paragraph };
        }

        /// <summary>
        /// Adds a hyperlink pointing to the specified anchor within the document using existing runs.
        /// </summary>
        public static WordHyperLink AddHyperLink(WordParagraph paragraph, IEnumerable<WordParagraph> runs, string anchor, bool addStyle = false, string tooltip = "", bool history = true) {
            ArgumentNullException.ThrowIfNull(paragraph);
            ArgumentNullException.ThrowIfNull(runs);

            Hyperlink hyperlink = new Hyperlink() {
                Anchor = anchor,
                History = history,
            };

            if (!string.IsNullOrEmpty(tooltip)) {
                hyperlink.Tooltip = tooltip;
            }

            foreach (var runParagraph in runs) {
                var run = runParagraph?._run;
                if (run == null) {
                    continue;
                }
                var cloned = (Run)run.CloneNode(true);
                if (addStyle) {
                    ApplyHyperlinkStyle(cloned);
                }
                hyperlink.Append(cloned);
            }

            paragraph._paragraph.Append(hyperlink);
            paragraph._hyperlink = hyperlink;
            return new WordHyperLink(paragraph._document, paragraph._paragraph, hyperlink) { _authoringParagraph = paragraph };
        }

        internal static WordParagraph AddHyperLinkContent(WordParagraph paragraph, IEnumerable<OpenXmlElement> inlineContent, string anchor, bool addStyle = false, string tooltip = "", bool history = true, bool moveContent = false) {
            ArgumentNullException.ThrowIfNull(paragraph);
            ArgumentNullException.ThrowIfNull(inlineContent);

            var hyperlink = new Hyperlink {
                Anchor = anchor,
                History = history
            };
            if (!string.IsNullOrEmpty(tooltip)) {
                hyperlink.Tooltip = tooltip;
            }

            AppendInlineContent(hyperlink, inlineContent, addStyle, moveContent);
            paragraph._paragraph.Append(hyperlink);
            paragraph._hyperlink = hyperlink;
            return paragraph;
        }

        /// <summary>
        /// Adds a hyperlink pointing to an external URI.
        /// </summary>
        public static WordHyperLink AddHyperLink(WordParagraph paragraph, string text, Uri uri, bool addStyle = false, string tooltip = "", bool history = true) {
            // Create a hyperlink relationship. Pass the relationship id to the hyperlink below.

            OpenXmlPart relationshipOwner = ResolveRelationshipPart(paragraph._document, paragraph._paragraph)
                ?? throw new InvalidOperationException("Unable to resolve hyperlink relationship owner.");
            HyperlinkRelationship rel = relationshipOwner.AddHyperlinkRelationship(uri, true);

            Hyperlink hyperlink = new Hyperlink() {
                Id = rel.Id,
                //DocLocation = "",
                History = history,
            };

            Run run = new Run(new Text(text) {
                Space = SpaceProcessingModeValues.Preserve
            });

            // Styling for the hyperlink
            if (addStyle) {
                RunProperties runPropertiesHyperLink = new RunProperties(
                    new RunStyle { Val = "Hyperlink", },
                    new Color { ThemeColor = ThemeColorValues.Hyperlink, Val = "0000FF" },
                    new Underline { Val = UnderlineValues.Single }
                );
                run.RunProperties = runPropertiesHyperLink;
            }

            if (tooltip != "") {
                hyperlink.Tooltip = tooltip;
            }

            hyperlink.Append(run);
            paragraph._paragraph.Append(hyperlink);
            paragraph._hyperlink = hyperlink;
            return new WordHyperLink(paragraph._document, paragraph._paragraph, hyperlink) { _authoringParagraph = paragraph };
        }

        /// <summary>
        /// Adds a hyperlink pointing to an external URI using existing runs.
        /// </summary>
        public static WordHyperLink AddHyperLink(WordParagraph paragraph, IEnumerable<WordParagraph> runs, Uri uri, bool addStyle = false, string tooltip = "", bool history = true) {
            ArgumentNullException.ThrowIfNull(paragraph);
            ArgumentNullException.ThrowIfNull(runs);

            OpenXmlPart relationshipOwner = ResolveRelationshipPart(paragraph._document, paragraph._paragraph)
                ?? throw new InvalidOperationException("Unable to resolve hyperlink relationship owner.");
            HyperlinkRelationship rel = relationshipOwner.AddHyperlinkRelationship(uri, true);

            Hyperlink hyperlink = new Hyperlink() {
                Id = rel.Id,
                History = history,
            };

            if (!string.IsNullOrEmpty(tooltip)) {
                hyperlink.Tooltip = tooltip;
            }

            foreach (var runParagraph in runs) {
                var run = runParagraph?._run;
                if (run == null) {
                    continue;
                }
                var cloned = (Run)run.CloneNode(true);
                if (addStyle) {
                    ApplyHyperlinkStyle(cloned);
                }
                hyperlink.Append(cloned);
            }

            paragraph._paragraph.Append(hyperlink);
            paragraph._hyperlink = hyperlink;
            return new WordHyperLink(paragraph._document, paragraph._paragraph, hyperlink) { _authoringParagraph = paragraph };
        }

        internal static WordParagraph AddHyperLinkContent(WordParagraph paragraph, IEnumerable<OpenXmlElement> inlineContent, Uri uri, bool addStyle = false, string tooltip = "", bool history = true, bool moveContent = false) {
            ArgumentNullException.ThrowIfNull(paragraph);
            ArgumentNullException.ThrowIfNull(inlineContent);

            OpenXmlPart relationshipOwner = ResolveRelationshipPart(paragraph._document, paragraph._paragraph)
                ?? throw new InvalidOperationException("Unable to resolve hyperlink relationship owner.");
            HyperlinkRelationship relationship = relationshipOwner.AddHyperlinkRelationship(uri, true);
            var hyperlink = new Hyperlink {
                Id = relationship.Id,
                History = history
            };
            if (!string.IsNullOrEmpty(tooltip)) {
                hyperlink.Tooltip = tooltip;
            }

            AppendInlineContent(hyperlink, inlineContent, addStyle, moveContent);
            paragraph._paragraph.Append(hyperlink);
            paragraph._hyperlink = hyperlink;
            return paragraph;
        }

        private static void AppendInlineContent(Hyperlink hyperlink, IEnumerable<OpenXmlElement> inlineContent, bool addStyle, bool moveContent) {
            foreach (OpenXmlElement element in inlineContent) {
                if (element is ParagraphProperties) {
                    continue;
                }

                // Moving same-story content preserves existing drawing handles and
                // their ownership. Other consumers retain independent cloned content.
                OpenXmlElement cloned = moveContent ? element : element.CloneNode(true);
                if (moveContent) cloned.Remove();
                if (addStyle) {
                    if (cloned is Run run) {
                        ApplyHyperlinkStyle(run);
                    }
                    foreach (Run descendantRun in cloned.Descendants<Run>()) {
                        ApplyHyperlinkStyle(descendantRun);
                    }
                }
                hyperlink.Append(cloned);
            }
        }

        internal static void ApplyHyperlinkStyle(Run run) {
            run.RunProperties ??= new RunProperties();
            run.RunProperties.RunStyle ??= new RunStyle { Val = "Hyperlink" };
            run.RunProperties.Color ??= new Color { ThemeColor = ThemeColorValues.Hyperlink, Val = "0000FF" };
            run.RunProperties.Underline ??= new Underline { Val = UnderlineValues.Single };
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
        public WordHyperLink InsertFormattedHyperlinkAfter(string newText, Uri newUri) {
            ArgumentNullException.ThrowIfNull(newText);
            ArgumentNullException.ThrowIfNull(newUri);

            OpenXmlPart relationshipOwner = ResolveRelationshipPart()
                ?? throw new InvalidOperationException("Unable to resolve hyperlink relationship owner.");
            HyperlinkRelationship rel = relationshipOwner.AddHyperlinkRelationship(newUri, true);

            Hyperlink hyperlink = new Hyperlink() {
                Id = rel.Id,
                History = _hyperlink.History
            };

            Run run = new Run(new Text(newText) {
                Space = SpaceProcessingModeValues.Preserve
            });

            if (_runProperties != null) {
                run.RunProperties = (RunProperties)_runProperties.CloneNode(true);
            }

            hyperlink.Append(run);

            _hyperlink.InsertAfterSelf(hyperlink);

            return new WordHyperLink(_document, _paragraph, hyperlink);
        }

        /// <summary>
        /// Inserts a hyperlink before this hyperlink and copies this link's formatting.
        /// </summary>
        /// <param name="newText">Text for the new hyperlink.</param>
        /// <param name="newUri">Destination of the new hyperlink.</param>
        /// <returns>The inserted hyperlink.</returns>
        public WordHyperLink InsertFormattedHyperlinkBefore(string newText, Uri newUri) {
            ArgumentNullException.ThrowIfNull(newText);
            ArgumentNullException.ThrowIfNull(newUri);

            OpenXmlPart relationshipOwner = ResolveRelationshipPart()
                ?? throw new InvalidOperationException("Unable to resolve hyperlink relationship owner.");
            HyperlinkRelationship rel = relationshipOwner.AddHyperlinkRelationship(newUri, true);

            Hyperlink hyperlink = new Hyperlink() {
                Id = rel.Id,
                History = _hyperlink.History
            };

            Run run = new Run(new Text(newText) {
                Space = SpaceProcessingModeValues.Preserve
            });

            if (_runProperties != null) {
                run.RunProperties = (RunProperties)_runProperties.CloneNode(true);
            }

            hyperlink.Append(run);

            _hyperlink.InsertBeforeSelf(hyperlink);

            return new WordHyperLink(_document, _paragraph, hyperlink);
        }

        /// <summary>
        /// Creates a copy of the given hyperlink and inserts it after the source link.
        /// </summary>
        /// <param name="reference">Hyperlink to duplicate.</param>
        /// <returns>The duplicated hyperlink.</returns>
        public static WordHyperLink DuplicateHyperlink(WordHyperLink reference) {
            ArgumentNullException.ThrowIfNull(reference);

            Hyperlink duplicate = (Hyperlink)reference._hyperlink.CloneNode(true);
            reference._hyperlink.InsertAfterSelf(duplicate);

            return new WordHyperLink(reference._document, reference._paragraph, duplicate);
        }

        /// <summary>
        /// Copies run formatting from another hyperlink to this hyperlink.
        /// </summary>
        /// <param name="reference">Hyperlink to copy formatting from.</param>
        public void CopyFormattingFrom(WordHyperLink reference) {
            ArgumentNullException.ThrowIfNull(reference);

            Run run = _run ?? new Run();
            if (_run == null) {
                _hyperlink.Append(run);
            }

            _runProperties?.Remove();

            if (reference._runProperties != null) {
                RunProperties clone = (RunProperties)reference._runProperties.CloneNode(true);
                run.PrependChild(clone);
            }
        }
    }
}
