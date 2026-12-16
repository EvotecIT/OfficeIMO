using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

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
    public sealed partial class WordCoverPage : WordElement {
        private readonly WordDocument _document;
        private readonly OfficeXmlNode _control;

        /// <summary>
        /// Gets the underlying structured document tag block for internal converters.
        /// </summary>
        internal OfficeXmlNode SdtNode => _document.ReadRetainedNode(_control);

        /// <summary>
        /// Gets the parent document for internal converters.
        /// </summary>
        internal WordDocument Document => _document;

        /// <summary>
        /// Initializes a new instance from an existing structured document tag block.
        /// </summary>
        /// <param name="wordDocument">Parent document.</param>
        /// <param name="control">Structured document tag to wrap.</param>
        internal WordCoverPage(WordDocument wordDocument, OfficeXmlNode control) {
            _document = wordDocument;
            _control = control;
            if (wordDocument._ownedModel is { } model) model.ParagraphsHandedOut = true;
        }

        /// <summary>
        /// Initializes a new instance using one of the predefined templates.
        /// </summary>
        /// <param name="wordDocument">Parent document.</param>
        /// <param name="coverPageTemplate">Template to insert.</param>
        internal WordCoverPage(WordDocument wordDocument, WordCoverPageTemplate coverPageTemplate) {
            _document = wordDocument ?? throw new ArgumentNullException(nameof(wordDocument));
            byte[] markup = WordEmbeddedMarkup.GetBuildingBlockMarkup(WordEmbeddedMarkup.CoverPages,
                coverPageTemplate.ToString(), nameof(coverPageTemplate));
            OfficeXmlNode body = WordInlineCollections.Body(wordDocument);
            if (body.IsNone) throw new InvalidOperationException("Document body is missing.");
            var fragment = OfficeXmlTree.Parse(markup, markup.Length, body.Tree?.Namespaces ?? new OfficeXmlNamespaces.Table());
            _document.AssignNewSdtIds(new OfficeXmlNode(fragment, fragment.Root));
            if (wordDocument._ownedModel is { } owned) WordOwnedEdits.PrepareBodyEdit(owned);
            OfficeXmlNode boundary = WordDocument.GetBodyInsertionBoundary(body);
            _control = body.InsertFragment(fragment, boundary, boundary.IsNone ? body.LastChild : boundary.PreviousSibling);
            if (wordDocument._ownedModel is { } model) {
                model.ParagraphsHandedOut = true;
                model.NoteBodyFieldAdded();
                model.MarkChanged();
            }
        }

        internal static bool IsCoverPageControl(OfficeXmlNode control) => control.Is(W, "sdt") &&
            control.WChild("sdtPr").WChild("docPartObj").WChild("docPartGallery").WVal() == "Cover Pages";
    }
}
