using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Core.Internal;
using OfficeIMO.OpenXml.Internal;
using System.Text.RegularExpressions;

namespace OfficeIMO.Word {
    // Provides functionality for creating, loading and manipulating Word documents.
    public partial class WordDocument : IDisposable {

        /// <summary>
        /// Provides access to the document background settings.
        /// </summary>
        public WordBackground Background {
            get {
                if (_ownedModel != null) OpenSdkPackage(null);
                return _background;
            }
            set => _background = value;
        }

        private WordBackground _background = null!;

        /// <summary>
        /// Indicates whether the document passes Open XML validation.
        /// </summary>
        public bool DocumentIsValid {
            get {
                if (DocumentValidationErrors.Count > 0) {
                    return false;
                }

                return true;
            }
        }

        /// <summary>
        /// Gets the list of validation errors for the document.
        /// </summary>
        public List<OfficeOpenXmlValidationError> DocumentValidationErrors {
            get {
                return ValidateDocument();
            }
        }

        /// <summary>
        /// Validates the document using the specified file format version.
        /// </summary>
        /// <param name="fileFormatVersion">File format version to validate against.</param>
        /// <returns>List of validation errors.</returns>
        public List<OfficeOpenXmlValidationError> ValidateDocument(
            OfficeOpenXmlFileFormatVersion fileFormatVersion = OfficeOpenXmlFileFormatVersion.Microsoft365) {
            var listErrors = new List<OfficeOpenXmlValidationError>();
            OpenXmlValidator validator = new OpenXmlValidator(fileFormatVersion.ToOpenXml());
            foreach (ValidationErrorInfo error in validator.Validate(this._wordprocessingDocument)) {
                listErrors.Add(error.ToOfficeValidationError());
            }
            return listErrors;
        }



        /// <summary>
        /// Gets or sets compatibility settings for the document.
        /// </summary>
        public WordCompatibilitySettings CompatibilitySettings {
            get {
                if (_ownedModel != null) OpenSdkPackage(null);
                return _compatibilitySettings;
            }
            set => _compatibilitySettings = value;
        }

        private WordCompatibilitySettings _compatibilitySettings = null!;

        internal void NotifyTableOfContentUpdateQueued(bool enabledUpdateFieldsOnOpen = false) {
            _tableOfContentUpdateQueued = true;
            if (enabledUpdateFieldsOnOpen) {
                _tableOfContentEnabledUpdateFieldsOnOpen = true;
            }
        }

        /// <summary>
        /// Gets whether OfficeIMO itself turned on <c>UpdateFieldsOnOpen</c> to have Word rebuild a table of contents,
        /// as opposed to the caller or the loaded file having set it.
        /// </summary>
        internal bool TableOfContentEnabledUpdateFieldsOnOpen => _tableOfContentEnabledUpdateFieldsOnOpen;

        internal void ReleaseTableOfContentUpdateFieldsOnOpen() {
            _tableOfContentEnabledUpdateFieldsOnOpen = false;
        }

        internal void ResetTableOfContentUpdateQueue() {
            _tableOfContentUpdateQueued = false;
            _tableOfContentEnabledUpdateFieldsOnOpen = false;
        }

        private bool _deferHeadingModified;
        private bool _headingModifiedWhileDeferred;

        /// <summary>
        /// Runs a bulk edit that styles many headings and applies the heading notification once
        /// afterwards. Each notification looks up the table of contents, which scans the body, so
        /// notifying per heading makes bulk generation quadratic. The notification is idempotent
        /// and only reads the final table-of-contents state, so one call at the end is equivalent.
        /// </summary>
        internal void RunWithDeferredHeadingModified(Action action) {
            ArgumentNullException.ThrowIfNull(action);
            if (_deferHeadingModified) {
                action();
                return;
            }

            bool headingModified;
            _deferHeadingModified = true;
            try {
                action();
            } finally {
                _deferHeadingModified = false;
                headingModified = _headingModifiedWhileDeferred;
                _headingModifiedWhileDeferred = false;
            }

            if (headingModified) HeadingModified();
        }

        /// <summary>
        /// Ensures heading edits keep the table-of-contents refresh state aligned with the document settings.
        /// </summary>
        internal void HeadingModified() {
            if (_deferHeadingModified) {
                _headingModifiedWhileDeferred = true;
                return;
            }

            var updateOnOpen = Settings.UpdateFieldsOnOpen;

            if (_tableOfContentUpdateQueued) {
                if (updateOnOpen) {
                    // Updates are already queued and Word will refresh them on open.
                    return;
                }

                // Word will not refresh fields anymore, so drop the stale queued state before requeueing.
                ResetTableOfContentUpdateQueue();
            }

            if (updateOnOpen) {
                // Keep the queue flag in sync with Word's behaviour when UpdateFieldsOnOpen is set by the user.
                _tableOfContentUpdateQueued = true;
                return;
            }

            var tableOfContent = TableOfContent;
            if (tableOfContent == null) {
                return;
            }

            // Re-enable the automatic refresh by marking the table-of-contents fields dirty again.
            tableOfContent.QueueUpdateOnOpen(force: true);
        }

        // A TOC created here holds only a placeholder until Word updates its field.
        // Write the deterministic entries so every viewer shows a usable TOC; Word
        // still refreshes the field and its page numbers on open.
        private void RefreshGeneratedTableOfContent() {
            WordTableOfContent? generated = _generatedTableOfContent;
            if (generated == null) return;
            OfficeXmlNode body = _ownedModel is { } model
                ? new OfficeXmlNode(model.Document, model.Body)
                : OfficeXmlNode.FromSdk(_wordprocessingDocument.MainDocumentPart?.Document?.Body);
            if (!generated.BelongsToBody(body)) {
                _generatedTableOfContent = null;
                return;
            }
            generated.RefreshEntriesOnSave();
        }

        private void PreSaving() {
            MoveSectionProperties();
            Dictionary<OfficeXmlNode, List<OfficeXmlNode>> tablesByRoot = RepairEmptyTableStructure();
            // Keep tblGrid consistent for online viewers without changing authoring semantics.
            NormalizeTablesForOnline(tablesByRoot);
            SaveNumbering();
            if (AutoUpdateToc && TableOfContent != null) {
                TableOfContent.Update();
            }
            RefreshGeneratedTableOfContent();
            new WordCustomProperties(this, true);
            var settingsPart = _wordprocessingDocument.MainDocumentPart!.DocumentSettingsPart;
            // Variables of an unparsed settings part are untouched, so only a loaded one can need synchronizing.
            bool hasVariables = settingsPart is { IsRootElementLoaded: true }
                && settingsPart.Settings?.GetFirstChild<DocumentVariables>() != null;
            if (hasVariables || DocumentVariables.Count > 0) {
                new WordDocumentVariables(this, true);
            }
            new WordBibliography(this, true);
            // Identifiers written outside the allocators since the last save are picked up again on the next add.
            InvalidateIdentifierState();
        }
    }
}
