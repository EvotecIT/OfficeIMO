using OfficeIMO.Core.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        /// <summary>
        ///     Indicates whether <see cref="ValidateDocument"/> reports no findings for the presentation.
        /// </summary>
        public bool DocumentIsValid {
            get => DocumentValidationErrors.Count == 0;
        }

        /// <summary>
        ///     Gets the list of validation errors for the presentation.
        /// </summary>
        public IReadOnlyList<OfficeOpenXmlValidationError> DocumentValidationErrors {
            get => ValidateDocument();
        }

        /// <summary>
        ///     Checks the presentation package: relationships and their targets, part content types and root elements,
        ///     markup compatibility, slide, master and layout identifiers, the slide size, relationship references in
        ///     markup and the values of common DrawingML attributes (offsets, extents, shape IDs, font sizes, line widths
        ///     and RGB colors).
        /// </summary>
        /// <remarks>
        ///     This covers a subset of the Open XML schemas. Element order, full content models and the content of
        ///     extension lists are not checked. Elements and attributes in namespaces the target Office version does not
        ///     understand are reported unless they are ignorable or sit in an unselected markup-compatibility branch.
        /// </remarks>
        /// <param name="fileFormatVersion">Office version that decides which extension namespaces are understood.</param>
        /// <returns>Validation findings, at most 1000.</returns>
        /// <example>
        /// <code>
        /// using (var presentation = PowerPointDocument.Create("test.pptx")) {
        ///     var errors = presentation.ValidateDocument();
        ///     if (errors.Count > 0) {
        ///         // Handle validation errors
        ///     }
        /// }
        /// </code>
        /// </example>
        public IReadOnlyList<OfficeOpenXmlValidationError> ValidateDocument(
            OfficeOpenXmlFileFormatVersion fileFormatVersion = OfficeOpenXmlFileFormatVersion.Microsoft365) {
            ThrowIfDisposed();
            if (fileFormatVersion < OfficeOpenXmlFileFormatVersion.Office2007 || fileFormatVersion > OfficeOpenXmlFileFormatVersion.Microsoft365)
                throw new ArgumentOutOfRangeException(nameof(fileFormatVersion));

            using Stream input = OpenValidationInput();
            return PowerPointPackageValidator.Validate(input, fileFormatVersion, ConfiguredPartCharacterLimit);
        }

        /// <summary>The saved package as validation reads it: the source package, or a snapshot when there are edits.</summary>
        internal Stream OpenValidationInput() {
            if (!_pendingEdits && _packageStream is { CanRead: true, CanSeek: true } source) {
                return new SeekableReadWindowStream(source, 0, source.Length, preserveSourcePosition: true);
            }

            var snapshot = new MemoryStream();
            try {
                CapturePackage(snapshot);
                snapshot.Position = 0;
                return snapshot;
            } catch {
                snapshot.Dispose();
                throw;
            }
        }
    }
}
