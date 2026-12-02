namespace OfficeIMO.Word {
    /// <summary>
    /// Built-in cover page templates available for Word documents.
    /// </summary>
    public enum WordCoverPageTemplate {
        /// <summary>
        /// The "Austin" built-in template.
        /// </summary>
        Austin,
        /// <summary>
        /// The "Banded" built-in template.
        /// </summary>
        Banded,
        /// <summary>
        /// The "Facet" built-in template.
        /// </summary>
        Facet,
        /// <summary>
        /// The "Grid" built-in template.
        /// </summary>
        Grid,
        /// <summary>
        /// The "Ion (Dark)" built-in template.
        /// </summary>
        IonDark,
        /// <summary>
        /// The "Ion (Light)" built-in template.
        /// </summary>
        IonLight,
        /// <summary>
        /// The "Element" built-in template.
        /// </summary>
        Element,
        /// <summary>
        /// The "Wisp" built-in template.
        /// </summary>
        Wisp,
        /// <summary>
        /// The "View Master" built-in template.
        /// </summary>
        ViewMaster,
        /// <summary>
        /// The "Slice (Light)" built-in template.
        /// </summary>
        SliceLight,
        /// <summary>
        /// The "Slice (Dark)" built-in template.
        /// </summary>
        SliceDark,
        /// <summary>
        /// The "Sideline" built-in template.
        /// </summary>
        SideLine,
        /// <summary>
        /// The "Semaphore" built-in template.
        /// </summary>
        Semaphore,
        /// <summary>
        /// The "Retrospect" built-in template.
        /// </summary>
        Retrospect
    }

    /// <summary>
    /// Represents a cover page within a Word document.
    /// </summary>
    public partial class WordCoverPage : WordElement {
        private readonly WordDocument _document;
        private readonly OfficeXmlNode _sdt;

        /// <summary>
        /// Gets the structured document tag block (<c>w:sdt</c>) that holds the cover page.
        /// </summary>
        internal OfficeXmlNode SdtNode => _sdt;

        /// <summary>
        /// Gets the parent document for internal converters.
        /// </summary>
        internal WordDocument Document => _document;

        /// <summary>
        /// Initializes a new instance from an existing structured document tag block.
        /// </summary>
        /// <param name="wordDocument">Parent document.</param>
        /// <param name="sdt">Structured document tag to wrap.</param>
        internal WordCoverPage(WordDocument wordDocument, OfficeXmlNode sdt) {
            _document = wordDocument;
            _sdt = sdt;
        }

        /// <summary>
        /// Initializes a new instance using one of the predefined templates.
        /// </summary>
        /// <param name="wordDocument">Parent document.</param>
        /// <param name="coverPageTemplate">Template to insert.</param>
        public WordCoverPage(WordDocument wordDocument, WordCoverPageTemplate coverPageTemplate) {
            _document = wordDocument;
            OfficeXmlNode block = CreateTemplate(coverPageTemplate);
            _document.AssignNewSdtIds(block);
            OfficeXmlNode body = GetSdkBody(_document);
            if (body.IsNone) throw new InvalidOperationException("Document body is missing.");
            _sdt = body.Append(block);
        }
    }
}
