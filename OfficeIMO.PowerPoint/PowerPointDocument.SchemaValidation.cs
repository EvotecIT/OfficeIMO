using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        /// <summary>
        ///     Indicates whether the presentation passes Open XML validation.
        /// </summary>
        public bool DocumentIsValid {
            get => DocumentValidationErrors.Count == 0;
        }

        /// <summary>
        ///     Gets the list of validation errors for the presentation.
        /// </summary>
        public List<OfficeOpenXmlValidationError> DocumentValidationErrors {
            get => ValidateDocument();
        }

        /// <summary>
        ///     Validates the presentation using the specified file format version.
        /// </summary>
        /// <param name="fileFormatVersion">File format version to validate against.</param>
        /// <returns>List of validation errors.</returns>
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
        public List<OfficeOpenXmlValidationError> ValidateDocument(
            OfficeOpenXmlFileFormatVersion fileFormatVersion = OfficeOpenXmlFileFormatVersion.Microsoft365) {
            ThrowIfDisposed();
            OpenSettings settings = _deferredOpenSettings.ToOpenXml();

            using Stream input = OpenValidationInput();
            using PresentationDocument package = OfficeOpenXmlReadOnlyPackage.OpenPresentation(input, settings);
            var validator = new OpenXmlValidator(fileFormatVersion.ToOpenXml());
            return validator.Validate(package).Select(error => error.ToOfficeValidationError()).ToList();
        }

        private Stream OpenValidationInput() {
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
