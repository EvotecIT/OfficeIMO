using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        private WordPackageParts? _packageParts;

        /// <summary>
        /// The parts of the document's package, for markup the object model doesn't cover: list them, read and replace
        /// their XML or bytes, and add parts with a relationship.
        /// </summary>
        public WordPackageParts PackageParts => _packageParts ??= new WordPackageParts(this);

        /// <summary>
        /// Drops what the document read from one part, so it reads that part again after it was replaced. What was read
        /// from other parts stays, along with edits that are written only when the document is saved, such as document
        /// variables and custom properties.
        /// </summary>
        internal void ForgetPartReads(string partName, string? contentType) {
            bool settings = IsContentType(contentType, WordPackageView.WordprocessingMlContentType("settings"));
            bool styles = IsContentType(contentType, WordPackageView.StylesContentType);
            _ownedModel?.ForgetPartReads(settings, styles);
            if (settings) {
                _settings = null;
                _documentVariables = null;
                _compatibilitySettings = null;
                ResetRevisionRecording();
            }
            if (styles) {
                _styles = null;
                _builtInStyleIndex = null;
            }
            if (IsContentType(contentType, OfficeOpcContentTypes.Theme)) _theme = null;
            if (IsContentType(contentType, OfficeOpcContentTypes.CustomProperties)) _customProperties = null;
            if (IsContentType(contentType, OfficeOpcContentTypes.CoreProperties)) _properties = null;
            if (IsContentType(contentType, OfficeOpcContentTypes.ExtendedProperties)) _applicationProperties = null;
            if (partName.StartsWith("/customXml/", StringComparison.OrdinalIgnoreCase)) _coverPageProperties = null;
        }

        /// <summary>
        /// Writes edits that are kept in memory until saving (document variables and custom properties) into their part
        /// before that part is read, so reading it, and replacing it with what was read, keeps them.
        /// </summary>
        internal void WriteDeferredPartContent(string? contentType) {
            if (IsOwnedReadOnly) return;
            if (_documentVariables != null && IsContentType(contentType, WordPackageView.WordprocessingMlContentType("settings"))) {
                WordDocumentVariables.Write(this);
            }
            if (_customProperties != null && IsContentType(contentType, OfficeOpcContentTypes.CustomProperties)) WordCustomProperties.Write(this);
        }

        private static bool IsContentType(string? contentType, string expected) =>
            string.Equals(contentType, expected, StringComparison.OrdinalIgnoreCase);
    }
}
