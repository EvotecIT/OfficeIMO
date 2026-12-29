using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    /// <summary>
    /// Page size, margins, orientation and running headers and footers of one section.
    /// </summary>
    /// <remarks>
    /// The setup is a view over the section's properties; it holds no state of its own.
    /// <see cref="Header"/>, <see cref="Footer"/> and their first-page and even-page variants
    /// create the requested story when it is missing. Use <see cref="GetHeader"/> and
    /// <see cref="GetFooter"/> to inspect a story without creating it.
    /// </remarks>
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public sealed class WordPageSetup {
        private const int W = OfficeXmlNamespaces.WordprocessingML;
        private readonly WordSection _section;

        internal WordPageSetup(WordSection section) {
            _section = section;
        }

        /// <summary>
        /// Gets the page size settings of the section.
        /// </summary>
        public WordPageSize Size => _section._pageSizes;

        /// <summary>
        /// Gets the page margins of the section.
        /// </summary>
        public WordMargins Margins => _section._margins;

        /// <summary>
        /// Gets or sets the page orientation of the section.
        /// </summary>
        public OfficePageOrientation Orientation {
            get => Size.Orientation;
            set => Size.Orientation = value;
        }

        /// <summary>
        /// Gets or sets whether the first page of the section uses its own header and footer.
        /// Setting the value to <see langword="true"/> also creates the first-page header and footer
        /// when they are missing.
        /// </summary>
        public bool DifferentFirstPage {
            get {
                OfficeXmlNode titlePage = WordSection.FindSectionChild(_section.SectionNode, "titlePg");
                return titlePage.Exists && (titlePage.Attribute(W, "val") is null or "true" or "1" or "on");
            }
            set {
                OfficeXmlNode section = _section.EditSectionNode();
                OfficeXmlNode titlePage = WordSection.FindSectionChild(section, "titlePg");
                if (!value) {
                    if (titlePage.Exists) titlePage.Remove();
                    return;
                }

                if (titlePage.IsNone) WordSection.AddSectionChild(section, "titlePg");
                else titlePage.SetAttribute(W, "val", "true");
                WordHeadersAndFooters.AddReferences(_section, OfficeHeaderFooterKind.First);
            }
        }

        /// <summary>
        /// Gets whether this section has an explicit or inherited even-page header or footer while the
        /// document-wide odd/even setting is enabled. Setting the value to
        /// <see langword="true"/> creates even-page references for this section and enables that setting;
        /// setting it to <see langword="false"/> disables the document-wide setting.
        /// </summary>
        public bool DifferentOddAndEvenPages {
            get {
                if (!_section.DocumentOddEvenSettingEnabled) return false;
                return _section.ResolveEvenHeader() != null || _section.ResolveEvenFooter() != null;
            }
            set {
                if (!_section.TrySetOwnedOddEvenStories(value)) throw new ObjectDisposedException(nameof(WordDocument));
            }
        }

        /// <summary>
        /// Gets the default header of the section, creating the default header and footer when missing.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public WordHeader Header => GetOrCreateHeader(OfficeHeaderFooterKind.Default);

        /// <summary>
        /// Gets the first-page header of the section. When it is missing, this enables
        /// <see cref="DifferentFirstPage"/>, which creates the first-page header and footer.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public WordHeader FirstPageHeader => GetOrCreateHeader(OfficeHeaderFooterKind.First);

        /// <summary>
        /// Gets the even-page header of the section. When it is missing, this enables
        /// <see cref="DifferentOddAndEvenPages"/>, which creates the even-page header and footer
        /// and turns on the document-wide odd/even setting.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public WordHeader EvenPageHeader => GetOrCreateHeader(OfficeHeaderFooterKind.Even);

        /// <summary>
        /// Gets the default footer of the section, creating the default header and footer when missing.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public WordFooter Footer => GetOrCreateFooter(OfficeHeaderFooterKind.Default);

        /// <summary>
        /// Gets the first-page footer of the section. When it is missing, this enables
        /// <see cref="DifferentFirstPage"/>, which creates the first-page header and footer.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public WordFooter FirstPageFooter => GetOrCreateFooter(OfficeHeaderFooterKind.First);

        /// <summary>
        /// Gets the even-page footer of the section. When it is missing, this enables
        /// <see cref="DifferentOddAndEvenPages"/>, which creates the even-page header and footer
        /// and turns on the document-wide odd/even setting.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public WordFooter EvenPageFooter => GetOrCreateFooter(OfficeHeaderFooterKind.Even);

        /// <summary>
        /// Returns the section's own header of the requested type, or <see langword="null"/> when the
        /// section has none. Never creates a header and does not resolve headers inherited from
        /// earlier sections.
        /// </summary>
        public WordHeader? GetHeader(OfficeHeaderFooterKind type) {
            var headers = _section.Headers;
            if (type == OfficeHeaderFooterKind.First) return headers.First;
            if (type == OfficeHeaderFooterKind.Even) return headers.Even;
            return headers.Default;
        }

        /// <summary>
        /// Returns the section's own footer of the requested type, or <see langword="null"/> when the
        /// section has none. Never creates a footer and does not resolve footers inherited from
        /// earlier sections.
        /// </summary>
        public WordFooter? GetFooter(OfficeHeaderFooterKind type) {
            var footers = _section.Footers;
            if (type == OfficeHeaderFooterKind.First) return footers.First;
            if (type == OfficeHeaderFooterKind.Even) return footers.Even;
            return footers.Default;
        }

        /// <summary>
        /// Whether the section shows the previous section's header of this type instead of its own, as Word's
        /// "Link to Previous" does. Always false for the first section.
        /// </summary>
        public bool IsHeaderLinkedToPrevious(OfficeHeaderFooterKind type) => _section.IsLinkedToPrevious(header: true, type);

        /// <summary>
        /// Links the section's header of this type to the previous section's, removing the section's own header, or,
        /// with <paramref name="linked"/> false, gives the section its own copy of the header it showed until now.
        /// </summary>
        /// <exception cref="InvalidOperationException">Linking the first section, which has no previous section.</exception>
        public void LinkHeaderToPrevious(OfficeHeaderFooterKind type, bool linked = true) => _section.SetLinkedToPrevious(header: true, type, linked);

        /// <summary>
        /// Whether the section shows the previous section's footer of this type instead of its own, as Word's
        /// "Link to Previous" does. Always false for the first section.
        /// </summary>
        public bool IsFooterLinkedToPrevious(OfficeHeaderFooterKind type) => _section.IsLinkedToPrevious(header: false, type);

        /// <summary>
        /// Links the section's footer of this type to the previous section's, removing the section's own footer, or,
        /// with <paramref name="linked"/> false, gives the section its own copy of the footer it showed until now.
        /// </summary>
        /// <exception cref="InvalidOperationException">Linking the first section, which has no previous section.</exception>
        public void LinkFooterToPrevious(OfficeHeaderFooterKind type, bool linked = true) => _section.SetLinkedToPrevious(header: false, type, linked);

        internal WordHeader GetOrCreateHeader(OfficeHeaderFooterKind type) {
            var headers = _section.Headers;
            if (type == OfficeHeaderFooterKind.Default) {
                if (headers.Default == null) AddDefaultHeaderAndFooter();
                return headers.Default ?? throw new InvalidOperationException("Failed to create default header.");
            }

            if (type == OfficeHeaderFooterKind.First) {
                if (headers.First == null) DifferentFirstPage = true;
                return headers.First ?? throw new InvalidOperationException("Failed to create first-page header.");
            }

            if (type == OfficeHeaderFooterKind.Even) {
                if (headers.Even == null) DifferentOddAndEvenPages = true;
                return headers.Even ?? throw new InvalidOperationException("Failed to create even-page header.");
            }

            throw new ArgumentOutOfRangeException(nameof(type), type, "Unsupported header type.");
        }

        internal WordFooter GetOrCreateFooter(OfficeHeaderFooterKind type) {
            var footers = _section.Footers;
            if (type == OfficeHeaderFooterKind.Default) {
                if (footers.Default == null) AddDefaultHeaderAndFooter();
                return footers.Default ?? throw new InvalidOperationException("Failed to create default footer.");
            }

            if (type == OfficeHeaderFooterKind.First) {
                if (footers.First == null) DifferentFirstPage = true;
                return footers.First ?? throw new InvalidOperationException("Failed to create first-page footer.");
            }

            if (type == OfficeHeaderFooterKind.Even) {
                if (footers.Even == null) DifferentOddAndEvenPages = true;
                return footers.Even ?? throw new InvalidOperationException("Failed to create even-page footer.");
            }

            throw new ArgumentOutOfRangeException(nameof(type), type, "Unsupported footer type.");
        }

        private void AddDefaultHeaderAndFooter() {
            WordHeadersAndFooters.AddReferences(_section, OfficeHeaderFooterKind.Default);
        }
    }
}
