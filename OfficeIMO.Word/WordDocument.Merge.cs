using OfficeIMO.Word.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Word {
    // Supports merging multiple documents.
    public partial class WordDocument {
        /// <summary>
        /// Appends the content of another <see cref="WordDocument"/> to this
        /// document with the source page setup. Destination style definitions are never changed; appended content
        /// whose style differs from a destination style with the same name keeps its look through a renamed copy.
        /// Use <see cref="WordStyleConflictMode.KeepTarget"/> to format it with the destination styles instead.
        /// </summary>
        /// <param name="source">The document to append.</param>
        public void AppendDocument(WordDocument source) {
            AppendDocument(source, null);
        }

        /// <summary>
        /// Appends the content of another <see cref="WordDocument"/> to this document.
        /// </summary>
        /// <remarks>
        /// Styles, numbering, images, hyperlinks, headers, footers, footnotes, endnotes and comments used by the
        /// appended content are imported. Numbering, note, comment, bookmark, drawing and content-control ids are
        /// renumbered so they do not collide with the destination, and bookmark names that already exist in the
        /// destination are renamed together with the hyperlinks and fields that target them.
        /// </remarks>
        /// <param name="source">The document to append.</param>
        /// <param name="options">Controls style and section handling. When null, defaults are used.</param>
        public void AppendDocument(WordDocument source, WordDocumentMergeOptions? options) {
            ArgumentNullException.ThrowIfNull(source);
            if (ReferenceEquals(source, this)) throw new ArgumentException("A document cannot be appended to itself.", nameof(source));

            WordDocumentMergeOptions mergeOptions = options ?? new WordDocumentMergeOptions();
            if (_ownedModel is { } model && source._ownedModel is { } sourceModel) {
                WordOwnedEdits.PrepareBodyEdit(model);
                // A source body without section properties is read with Word's defaults, as the SDK path loads it.
                WordOwnedSave.EnsureBodySectionProperties(sourceModel);
                bool sourceHasFields = sourceModel.BodyHasFieldsOrContentControls;
                new WordDocumentMerge(this, WordPackageView.For(source).Main!, WordPackageView.For(this).Main!, mergeOptions)
                    .Append(new OfficeXmlNode(sourceModel.Document, sourceModel.Body), new OfficeXmlNode(model.Document, model.Body));
                model.MarkChanged();
                if (sourceHasFields) model.NoteBodyFieldAdded();
                InvalidateBuiltInStyleIndex();
                model.InvalidateOwnedStyles();
                _ownedSections = null;
                return;
            }

            var sourceMain = source._wordprocessingDocument.MainDocumentPart;
            var destinationMain = _wordprocessingDocument.MainDocumentPart;
            Body? sourceBody = sourceMain?.Document?.Body;
            Body? destinationBody = destinationMain?.Document?.Body;
            if (sourceMain == null || destinationMain == null || sourceBody == null || destinationBody == null) return;

            new WordDocumentMerge(this, WordPackageView.For(source).Main!, sourceMain, destinationMain, mergeOptions)
                .Append(OfficeXmlNode.FromSdk(sourceBody), OfficeXmlNode.FromSdk(destinationBody));

            InvalidateBuiltInStyleIndex();
            LoadSections();
        }
    }
}
