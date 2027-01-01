using System.Diagnostics;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>How a document was opened: read-only or not, and the load settings it was read with.</summary>
    internal sealed class WordLoadState {
        internal WordLoadState(bool readOnly, OfficeOpenXmlPackageOptions? openSettings) {
            ReadOnly = readOnly;
            PackageOptions = openSettings;
        }

        // Carry only the input policy into embedded packages, never the outer file's password or callbacks.
        internal WordLoadOptions? EmbeddedDocumentOptions { get; init; }
        internal bool ReadOnly { get; }
        internal OfficeOpenXmlPackageOptions? PackageOptions { get; }
    }

    public partial class WordDocument {
        // The document's package; null once the document is disposed.
        internal WordPackageModel? _ownedModel;
        // The package view of _ownedModel, kept so readers don't rebuild part and relationship views on every call.
        internal OpenXml.WordPackageView? _packageView;

        /// <summary>Whether chart axis ids were raised above those of the charts this document was read with.</summary>
        internal bool _ownedAxisIdsSeeded;
        internal WordLoadState? _loadState;
        // The package as it stood when a document that handed out paragraphs was disposed, and the copy parsed from it
        // on first use, so those paragraphs stay readable after the dispose. PowerShell formats objects a using block
        // or pipeline emitted only after the document is disposed, and C# callers keep paragraphs past a using block;
        // both read this copy. It is kept only when paragraphs were handed out, and edits to it are not saved.
        private byte[]? _disposedPackageBytes;
        private WordPackageModel? _disposedReadModel;
        // Where each element of the disposed tree sits in document order, and the copy's element at each position.
        private int[]? _disposedElementPositions;
        private int[]? _disposedElementsByPosition;
        private OfficeOpenXmlPackageOptions? _disposedOpenSettings;

        // The snapshot includes our own edits. Only lazily read input such as diagram XML still needs the input limit.
        internal long DisposedPartCharacterLimit => _disposedOpenSettings?.MaxCharactersInPart ?? 0;

        internal WordPackageModel? DisposedReadModel {
            get {
                if (_disposedReadModel == null && _disposedPackageBytes != null) {
                    _disposedReadModel = WordPackageModel.Open(_disposedPackageBytes, 0, _disposedOpenSettings);
                    _disposedReadModel.IsDisposedReadCopy = true;
                    _disposedElementsByPosition = _disposedReadModel.ElementsByPosition();
                }
                return _disposedReadModel;
            }
        }

        /// <summary>Keeps the owned story readable after a caller retains one of its elements.</summary>
        internal OfficeXmlNode TrackRetainedNode(OfficeXmlNode node) {
            if (node.Tree != null && _ownedModel is { } model) model.ParagraphsHandedOut = true;
            return node;
        }

        /// <summary>Resolves a retained element against the live package or the saved story of a disposed document.</summary>
        internal OfficeXmlNode ReadRetainedNode(OfficeXmlNode node) {
            if (node.Tree is not { } source) return node;
            if (_movedNodes != null) {
                WordDocument holder = this;
                OfficeXmlNode moved = WordMovedNodes.Follow(ref holder, node);
                if (!ReferenceEquals(holder, this)) return holder.ReadRetainedNode(moved);
                node = moved;
                source = node.Tree!;
            }
            if (IsRetiredRunningStory(source)) return default;
            if (!IsDisposed || DisposedReadModel is not { } copy) return source.NodeCount == 0 ? default : node;
            OfficeXmlTree? target = GetDisposedWordTree(copy, source);
            if (target == null || ReferenceEquals(target, source)) return node;
            return new OfficeXmlNode(target, DisposedCopyNode(source, node.Node));
        }

        /// <summary>The copy's element that stands where <paramref name="node"/> stood in the disposed document, or NoNode.</summary>
        internal int DisposedCopyNode(int node) {
            if (node < 0 || _disposedElementPositions is not { } positions || _disposedElementsByPosition is not { } nodes) {
                return OfficeIMO.Core.Internal.OpenXml.OfficeXmlTree.NoNode;
            }
            int position = node < positions.Length ? positions[node] : -1;
            return position >= 0 && position < nodes.Length ? nodes[position] : OfficeIMO.Core.Internal.OpenXml.OfficeXmlTree.NoNode;
        }

        /// <summary>Loads <paramref name="sourceBytes"/>, a Word package, on OfficeIMO's own package.</summary>
        private static WordDocument LoadOwned(byte[] sourceBytes, WordLoadOptions options, string? filePath, Stream? originalStream) =>
            LoadOwned(WordPackageModel.Open(sourceBytes, options.PackageOptions?.MaxCharactersInPart ?? 0, options.PackageOptions),
                options, filePath, originalStream,
                // A package converted with its original source keeps that source readable.
                OfficeCompatibilitySourceCarrier.ContainsPackageCarrier(sourceBytes) ? sourceBytes : null);

        /// <summary>
        /// Loads a Word package read over <paramref name="packageStream"/>, a seekable view the document takes and
        /// disposes. Parts are read from the view as they are used, so the package is never copied as a whole.
        /// </summary>
        private static WordDocument LoadOwned(Stream packageStream, WordLoadOptions options) =>
            LoadOwned(WordPackageModel.Open(packageStream, options.PackageOptions?.MaxCharactersInPart ?? 0, options.PackageOptions),
                options, filePath: null, originalStream: null, originalPackageBytes: null);

        private static WordDocument LoadOwned(WordPackageModel model, WordLoadOptions options, string? filePath, Stream? originalStream,
            byte[]? originalPackageBytes) {
            bool readOnly = options.AccessMode == OfficeDocumentAccessMode.ReadOnly;
            var document = new WordDocument {
                FilePath = filePath,
                OriginalStream = originalStream,
                _persistenceMode = options.PersistenceMode,
                _ownedModel = model,
                _loadState = new WordLoadState(readOnly, options.PackageOptions) {
                    EmbeddedDocumentOptions = new WordLoadOptions {
                        PackageOptions = options.PackageOptions?.Snapshot(),
                        PackageSecurity = options.PackageSecurity?.Snapshot(),
                        MaxInputBytes = options.MaxInputBytes,
                        AllowLegacyProjection = options.AllowLegacyProjection
                    }
                },
                _openXmlOriginalPackageBytes = originalPackageBytes,
            };
            try {
                if (options.OverrideStyles && !readOnly) document.ApplyOwnedLoadStyleOverrides(model);
                return document;
            } catch {
                model.Dispose();
                throw;
            }
        }

        /// <summary>Creates a document over <paramref name="defaultPackage"/>, the default package of a plain document.</summary>
        private static WordDocument CreateOwned(string? filePath, Stream? stream, OfficeDocumentPersistenceMode persistenceMode,
            WordPackageSeed defaultPackage) {
            WordPackageModel model = WordPackageModel.Open(defaultPackage);
            // A new document gets its final section properties now, so reading the document never has to add them later.
            WordOwnedEdits.PrepareBodyEdit(model);
            return new WordDocument {
                FilePath = filePath,
                OriginalStream = stream,
                _persistenceMode = persistenceMode,
                _creationTheme = OfficeTheme.Default,
                _ownedModel = model,
                _loadState = new WordLoadState(readOnly: false, openSettings: null),
            };
        }

        /// <summary>
        /// The identifier to store for a built-in style, as <see cref="UseBuiltInStyle"/> returns it, when applying the
        /// style adds no definition; otherwise null, and the caller adds the style's definition.
        /// </summary>
        internal string? TryUseExistingBuiltInStyle(WordPackageModel model, string builtInStyleId) {
            WordOwnedStyles styles = model.Styles;
            string? styleId = styles.FindBuiltInStyleId(builtInStyleId);
            if (styleId != null && !string.Equals(styleId, builtInStyleId, StringComparison.Ordinal)) return styleId;
            if (FileOpenAccess == FileAccess.Read) return builtInStyleId;
            return styles.DefinesWithDependencies(builtInStyleId) ? builtInStyleId : null;
        }

        /// <summary>
        /// Does what <see cref="HeadingModified"/> does after a heading style is applied, when that is nothing: a settings
        /// part without a field update requested on open, and no content control or field in the body that could be a table
        /// of contents. Returns false when the full notification may be needed.
        /// </summary>
        internal bool TryHeadingModifiedWithoutScan(WordPackageModel model) {
            if (_deferHeadingModified) {
                _headingModifiedWhileDeferred = true;
                return true;
            }
            // A package without a settings part needs the full notification.
            if (!model.HasSettings) return false;
            if (_tableOfContentUpdateQueued || model.SettingsHave("updateFields")) {
                HeadingModified();
                return true;
            }
            // The full notification looks for a table of contents in a content control or a TOC field of a body paragraph.
            return !model.BodyHasFieldsOrContentControls;
        }

        /// <summary>Whether the document was opened read-only.</summary>
        internal bool IsOwnedReadOnly => _loadState?.ReadOnly == true;

        /// <summary>
        /// The package bytes a save writes, with the main content type that <paramref name="filePath"/>'s extension names
        /// when it differs, and without macros when that type can't hold them.
        /// </summary>
        private byte[] CreateOwnedBytes(string? filePath, WordSaveOptions? options, string operation) =>
            OfficeInvalidFile.Save(OfficeLimitOwners.Word, () => CreateOwnedBytesCore(filePath, options, operation));

        private byte[] CreateOwnedBytesCore(string? filePath, WordSaveOptions? options, string operation) {
            _simpleBodyText = null;
            SettleFormattingRevisions();
            WordPackageModel model = Model;
            string? outputContentType = string.IsNullOrEmpty(filePath) ? null : WordOwnedSave.ContentTypeForPath(filePath!);
            bool changeType = outputContentType != null && !string.Equals(outputContentType,
                model.Package.GetContentType(model.MainPartName), StringComparison.OrdinalIgnoreCase);
            bool removeMacros = outputContentType is WordPackageModel.DocumentMainContentType or WordFormatCatalog.TemplateContentType &&
                WordOwnedSave.RelatedParts(model, OfficeOpcRelationshipTypes.VbaProject).Any();
            if (model.HasSignatureMarkup) ApplySignatureMutationPolicy(options?.SignatureMutationPolicy, operation);
            // A document imported from a legacy DOC with content it couldn't project saves only when loss is allowed.
            if (RefusesLegacyDocImportLoss(options)) RefuseLegacyDocImportLoss(writerLosses: 0);
            ReportLegacyDocLoss();
            if (removeMacros) {
                string extension = Path.GetExtension(filePath!).ToLowerInvariant();
                _saveReport.Add(new OfficeDiagnostic("word-vba-project-removed", OfficeDiagnosticSeverity.Warning,
                    $"The document contains macros, and a {extension} file cannot hold them.", filePath, "Word", OfficeConversionLossKind.Omission));
                _saveReport.ThrowIfRefused(options?.LossPolicy ?? OfficeLossPolicy.Fail,
                    $"The document contains macros, and a {extension} file cannot hold them. Save to .docm or .dotm, or set WordSaveOptions.LossPolicy to Report to leave the macros out.");
            }

            PrepareOwnedDocumentForSave(model);
            model.EnsureWithinCharacterLimit(atSave: true);
            byte[] bytes;
            long maxOutputBytes = options?.MaxOutputBytes ?? long.MaxValue;
            if (!model.IsChanged) {
                bytes = model.SourceBytes;
            } else {
                // Removing macros can make the rewritten package much smaller, so only that result is limited. A type change
                // alone drops the 20 bytes reserved in each rewritten part's ZIP header and changes one content type name. The
                // slack is above that for any number of parts, and the rewrite applies the exact limit.
                long slack = changeType ? 1024L + 64L * model.Package.PartNames.Count() : 0;
                long limit = removeMacros || maxOutputBytes > long.MaxValue - slack ? long.MaxValue : maxOutputBytes + slack;
                bytes = model.Write(limit);
                model.RecordSavedBytes(bytes);
            }
            return changeType || removeMacros ? WordOwnedSave.CopyWithMainContentType(bytes, model.MainPartName, outputContentType!, removeMacros, maxOutputBytes) : bytes;
        }

        /// <summary>Applies pending package changes before either the DOCX or the native DOC writer reads them.</summary>
        private void PrepareOwnedDocumentForSave(WordPackageModel model) {
            Dictionary<OfficeXmlNode, List<OfficeXmlNode>> tables = RepairEmptyTableStructure();
            // A save without changes writes the tables, nested ones included, exactly as they were loaded.
            if (model.IsChanged) NormalizeTablesForOnline(tables);
            // The table of contents takes the text of the headings, so their fields come first.
            FillPropertyFields();
            if (AutoUpdateToc) TableOfContents?.QueueUpdateOnOpen(force: true);
            RefreshGeneratedTableOfContent();
            if (_customProperties != null || model.HasCustomProperties) WordCustomProperties.Write(this);
            if (_documentVariables != null || model.SettingsHave("docVars")) WordDocumentVariables.Write(this);
            _bibliography?.Write(this);
            // Files that earlier versions saved with copied charts, diagrams or objects, which Word can't open or doesn't keep.
            if (WordContentParts.Separate(WordPackageView.For(this))) model.MarkChanged();
            WordOwnedSave.PrepareForSave(model);
        }

        // The fields showing a document property that were added since the document was opened, by the element that carries
        // their update mark, with the text the library calculated for them, or null before that.
        private Dictionary<OfficeXmlNode, string?>? _propertyFields;

        internal void RememberPropertyField(OfficeXmlNode marker) =>
            (_propertyFields ??= new Dictionary<OfficeXmlNode, string?>())[marker] = null;

        /// <summary>Notes the text calculated for a property field, so saving follows its property. Other fields are ignored.</summary>
        internal void NotePropertyFieldText(OfficeXmlNode marker, string text) {
            if (_propertyFields?.ContainsKey(marker) == true) _propertyFields[marker] = text;
        }

        /// <summary>Follows a property field whose update mark another element carries now.</summary>
        internal void MovePropertyField(OfficeXmlNode from, OfficeXmlNode to) {
            if (_propertyFields == null || !_propertyFields.TryGetValue(from, out string? text)) return;
            _propertyFields.Remove(from);
            _propertyFields[to] = text;
        }

        /// <summary>Takes over the property fields of content that was copied here from another tree.</summary>
        internal void CarryPropertyFields(WordDocument source, OfficeXmlTree from, Dictionary<int, WordMovedNodes.Destination> moved) {
            if (source._propertyFields == null) return;
            foreach (KeyValuePair<OfficeXmlNode, string?> field in source._propertyFields.ToList()) {
                if (!ReferenceEquals(field.Key.Tree, from) || !moved.TryGetValue(field.Key.Node, out WordMovedNodes.Destination copy) ||
                    !ReferenceEquals(copy.Document, this)) continue;
                source._propertyFields.Remove(field.Key);
                (_propertyFields ??= new Dictionary<OfficeXmlNode, string?>())[new OfficeXmlNode(copy.Tree, copy.Node)] = field.Value;
            }
        }

        private void FillPropertyFields() {
            if (_propertyFields != null) WordFieldUpdater.FillPropertyPlaceholders(this, _propertyFields);
        }

        private bool HasOutdatedPropertyFields =>
            _propertyFields != null && WordFieldUpdater.HasOutdatedPropertyPlaceholders(this, _propertyFields);

        /// <summary>Hands the property fields and the values not yet written to the package to a copy, and fills the fields there.</summary>
        private void CopyPropertyFieldsTo(WordDocument copy) {
            if (_customProperties != null) copy._customProperties = new Dictionary<string, OfficeCustomProperty>(_customProperties, _customProperties.Comparer);
            if (_documentVariables != null) copy._documentVariables = new Dictionary<string, string>(_documentVariables, _documentVariables.Comparer);
            if (_propertyFields == null) return;
            copy._propertyFields = WordFieldUpdater.MapFieldMarkers(this, copy, _propertyFields);
            copy.FillPropertyFields();
        }

    }
}
