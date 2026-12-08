namespace OfficeIMO.Word {
    public partial class WordDocument {
        private WordPackageParts? _packageParts;

        /// <summary>
        /// The parts of the document's package, for markup the object model doesn't cover: list them, read and replace
        /// their XML or bytes, and add parts with a relationship.
        /// </summary>
        public WordPackageParts PackageParts => _packageParts ??= new WordPackageParts(this);

        /// <summary>Drops what the document read from its parts, so it reads them again after a part was replaced.</summary>
        internal void ForgetPartReads() {
            _ownedModel?.ForgetPartReads();
            _settings = null;
            _applicationProperties = null;
            _properties = null;
            _coverPageProperties = null;
            _customProperties = null;
            _documentVariables = null;
            _builtInStyleIndex = null;
            _compatibilitySettings = null;
            _styles = null;
            _theme = null;
            ResetRevisionRecording();
        }
    }
}
