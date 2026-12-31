using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>
    /// The workbook package a document edits once it leaves the read-only deferred lane. A deferred load opens it over
    /// the bytes it read, with the load's settings, binds the worksheets the document has handed out and replays the
    /// values recorded so far.
    /// </summary>
    public partial class ExcelDocument {
        private ExcelPackage? _packageValue;

        /// <summary>The open workbook package, opened from the deferred bytes on first use.</summary>
        internal ExcelPackage Package {
            get {
                if (_deferredWorkbook != null || _deferredPackageOpening) OpenDeferredPackage(null);
                FlushPendingPackageEditsIfAny();
                return _packageValue ?? throw new ObjectDisposedException(nameof(ExcelDocument));
            }
        }

        private ExcelPartRef _workBookPartValue;

        /// <summary>The workbook part of the open package.</summary>
        internal ExcelPartRef WorkbookPartRoot {
            get {
                ExcelPackage package = Package;
                if (_workBookPartValue.Exists && ReferenceEquals(_workBookPartValue.Package, package)) return _workBookPartValue;
                return _workBookPartValue = GetWorkbookPartOrThrow(package);
            }
        }

        internal OfficeXmlNode WorkbookRoot {
            get {
                OfficeXmlNode root = WorkbookPartRoot.Root;
                return root.Exists ? root : throw new InvalidOperationException("Workbook is null.");
            }
        }

        private void ForgetKnownWorkbookPart() => _workBookPartValue = default;

        /// <summary>The workbook part of the open package, or none when no package is open.</summary>
        internal ExcelPartRef OpenWorkbookPartOrNone {
            get {
                if (_packageValue is not { } package) return default;
                // A workbook bound by its content type has no office document relationship to find it by.
                if (_workBookPartValue.Exists && ReferenceEquals(_workBookPartValue.Package, package)) return _workBookPartValue;
                return package.MainPart is { } part ? new ExcelPartRef(part) : default;
            }
        }

        private static ExcelPartRef GetWorkbookPartOrThrow(ExcelPackage package) {
            if (package.MainPart is { } main) return new ExcelPartRef(main);
            foreach (string name in package.Opc.PartNames) {
                if (ExcelPackagePartTypes.KindOfContentType(package.Opc.GetContentType(name)) == ExcelPartKind.Workbook
                    && package.Part(name) is { } part) {
                    part.KnownKind = ExcelPartKind.Workbook;
                    return new ExcelPartRef(part);
                }
            }
            throw new InvalidDataException("The package has no workbook part.");
        }

        internal ExcelSheet GetWorksheetForPart(ExcelPartRef part) {
            string? id = WorkbookPartRoot.GetIdOfPart(part);
            foreach (OfficeXmlNode sheet in ReadSheetElements()) {
                if (id != null && string.Equals(ReadSheetRelationshipId(sheet), id, StringComparison.Ordinal))
                    return new ExcelSheet(this, sheet, registerSheetWrapper: false);
            }
            throw new InvalidOperationException("The worksheet has no workbook entry.");
        }

        // ---- Validation and inspection ----------------------------------------------------------------------------

        /// <summary>Validates a detached package with current grid edits and pending part streams.</summary>
        private IReadOnlyList<ExcelPackageStructureIssue> ValidateCurrentStructure(int maximumErrors,
            OfficeOpenXmlFileFormatVersion? version = null, bool normalizeWorksheetOrder = false, bool reportIncompleteCoverage = false) {
            using Stream? snapshot = Locking.ExecuteWrite(EnsureLock(), () => CaptureValidationPackage(normalizeWorksheetOrder));
            return snapshot == null
                ? Array.Empty<ExcelPackageStructureIssue>()
                : ExcelPackageStructureValidator.Validate(snapshot, maximumErrors, version: version, reportIncompleteCoverage: reportIncompleteCoverage);
        }

        private Stream? CaptureValidationPackage(bool normalizeWorksheetOrder) {
            if (normalizeWorksheetOrder) {
                if (!HasMaterializedWorkbook()) return null;
                // Validation has always normalized the worksheet order before checking it.
                try {
                    foreach (ExcelSheet sheet in Sheets) sheet.EnsureWorksheetElementOrder();
                } catch { }
            }

            if (IsPackageDeferred && !RequiresDeferredMaterialization
                && WithDeferredOpenGate(() => SnapshotIncludingRecordedCells(includePendingCustomProperties: true)) is { } bytes)
                return new MemoryStream(bytes, writable: false);

            MaterializeDeferredDataSetImport();
            CommitPendingPartStreams();
            var worksheets = CollectLoadedWorksheetGrids();
            FileStream snapshot = OfficeTemporaryFile.Create("OfficeIMO.Excel-Validation-", ".tmp", FileOptions.SequentialScan, out _);
            try {
                CopyMaterializedPackage(snapshot);
                snapshot.Position = 0;
                if (worksheets.Count == 0) return snapshot;

                FileStream assembled = OfficeTemporaryFile.Create("OfficeIMO.Excel-Validation-Grid-", ".tmp", FileOptions.SequentialScan, out _);
                try {
                    RewritePackageWithOwnedParts(snapshot, assembled, CollectLoadedCarriageReturnParts(WorkbookPartRoot), worksheets);
                    assembled.Position = 0;
                    snapshot.Dispose();
                    return assembled;
                } catch {
                    assembled.Dispose();
                    throw;
                }
            } catch {
                snapshot.Dispose();
                throw;
            }
        }

        private void ExposeMaterializedWorkbookForInspection() => _ = Package;

        // ---- Package lifetime -------------------------------------------------------------------------------------

        private IDisposable GetMaterializedPackageLifetime() => (IDisposable?)_packageValue ?? new NoPackage();

        private sealed class NoPackage : IDisposable {
            public void Dispose() { }
        }

        private bool HasMaterializedWorkbook() => _packageValue != null || _deferredWorkbook != null;

        private void ClearMaterializedPackageReference() {
            _packageValue = null;
            _workBookPartValue = default;
        }

        private bool IsPrivateCopyOnWritePackage() => _packageCopyOnWriteStream != null && _packageValue != null;

        // The time the last save set, and the one it replaced.
        private (DateTime? Saved, DateTime? Before) _modificationStamp;

        private void StampMaterializedModificationTime() {
            DateTime? current = ReadMaterializedCoreDate("modified");
            WriteMaterializedCoreDate("modified", DateTime.UtcNow);
            _modificationStamp = (ReadMaterializedCoreDate("modified"), current == null || current != _modificationStamp.Saved ? current : _modificationStamp.Before);
        }

        /// <summary>Writes the package as it stands, edits included, to <paramref name="destination"/>.</summary>
        private void CopyMaterializedPackage(Stream destination, bool? isEditable = null) {
            _ = isEditable;
            WriteCorePropertiesIfChanged();
            Package.Save(destination);
        }

        private void ReopenMaterializedPackage(Stream source) {
            _packageValue = ExcelPackage.Open(source, readOnly: false, _loadSettings, ownsSource: false);
            _workBookPartValue = GetWorkbookPartOrThrow(_packageValue);
            _sharedStringPart = default;
            _coreProperties = null;
            // The package stores whole seconds, so the time of the save comes back without its fraction.
            if (_modificationStamp.Saved is { } saved && ReadMaterializedCoreDate("modified") is { } reloaded && reloaded == saved.AddTicks(-(saved.Ticks % TimeSpan.TicksPerSecond))) {
                _modificationStamp.Saved = reloaded;
            }
        }

        private void CloseMaterializedPackageBeforeReload() {
            try { _packageValue?.Dispose(); } catch { }
        }

        /// <summary>The package writes its edits when it is saved, so nothing waits to be flushed into its stream.</summary>
        private void FlushMaterializedPackage() => WriteCorePropertiesIfChanged();

        private bool HasPackageRootHyperlinks() => Package.Relationships(null).Any(ExcelPackage.IsReferenceRelationship);

        // ---- Markup checks over the package's trees ---------------------------------------------------------------

        /// <summary>The name of the first comment or instruction among the root's children, or null.</summary>
        private static string? GetMaterializedMiscChildName(OfficeXmlNode root) =>
            HasMiscellaneousPartChildren(root) ? "#comment" : null;

        /// <summary>Every element of a tree is read by name, so none is unknown to the reader.</summary>
        private static bool IsMaterializedUnknownElement(OfficeXmlNode node) => false;

        /// <summary>
        /// Whether an element under <paramref name="root"/> is in a namespace outside the Open XML and Office schemas,
        /// which the package writers do not take through their simple paths.
        /// </summary>
        private static bool HasMaterializedUnknownDescendants(OfficeXmlNode root) {
            foreach (OfficeXmlNode child in root.Children()) {
                if (!IsOfficeSchemaNamespace(child) || HasMaterializedUnknownDescendants(child)) return true;
            }
            return false;
        }

        private static bool IsOfficeSchemaNamespace(OfficeXmlNode element) {
            if (OfficeXmlNamespaces.IsEcma376(element.NamespaceId)) return true;
            string uri = element.NamespaceUri;
            return uri.StartsWith("http://schemas.openxmlformats.org/", StringComparison.Ordinal)
                || uri.StartsWith("http://schemas.microsoft.com/office/", StringComparison.Ordinal)
                || uri.StartsWith("http://purl.oclc.org/ooxml/", StringComparison.Ordinal);
        }

        internal static bool HasMiscellaneousPartChildren(OfficeXmlNode node) =>
            node.Tree is { } tree && node.Node != OfficeXmlTree.NoNode && tree.HasFragmentAnnotations(node.Node);

        /// <summary>Whether text under <paramref name="root"/> holds a carriage return the writer has to keep.</summary>
        internal static bool HasMaterializedCarriageReturnText(OfficeXmlNode root) {
            if (root.Tree is not { } tree || root.Node == OfficeXmlTree.NoNode) return false;
            return HasCarriageReturn(tree, root.Node);

            static bool HasCarriageReturn(OfficeXmlTree tree, int node) {
                for (int child = tree.FirstChildOf(node); child != OfficeXmlTree.NoNode; child = tree.NextSiblingOf(child)) {
                    if (tree.KindOf(child) == OfficeXmlTreeNodeKind.Text) {
                        if (tree.GetText(child).IndexOf('\r') >= 0) return true;
                    } else if (HasCarriageReturn(tree, child)) {
                        return true;
                    }
                }
                return false;
            }
        }

        internal static bool HasPartRelationships(ExcelPartRef part, bool includeHyperlinks = true) {
            if (part.Package is not { } package) return false;
            foreach (ExcelRelationship relationship in package.Relationships(part.Name)) {
                if (ExcelPackage.IsDataPartReference(relationship)) continue;
                if (!includeHyperlinks && ExcelPackage.IsReferenceRelationship(relationship)) continue;
                return true;
            }
            return false;
        }

        internal static void WritePackagePartRoot(ExcelPartRef part, Stream destination) {
            byte[] bytes = part.ReadRootWithDeclaration();
            destination.Write(bytes, 0, bytes.Length);
        }

        // ---- Styles and sheets for the simple writers -------------------------------------------------------------

        private static ExcelStylesheet? ReadStylesForExtendedSave(ExcelPartRef part) {
            foreach (ExcelPartRef parent in part.ParentParts()) {
                if (parent.Kind == ExcelPartKind.Workbook) return ReadAttachedStyles(parent);
            }
            return null;
        }

        private static byte[]? ReadStylesForFastSave(ExcelPartRef workbook) =>
            workbook.Kind == ExcelPartKind.Workbook ? ReadAttachedStyles(workbook)?.Write() : null;

        private static bool CanWriteMaterializedSimplePackage(ExcelDocument document, ExcelPartRef workbook, out string? skipReason) {
            ExcelPackage package = document.Package;
            IReadOnlyList<ExcelRelationship> root = package.Relationships(null);
            return CanWriteSimplePackage(document.ReadPackageRootPartRelationships().Select(static pair => pair.Part), workbook,
                new[] { document.PackageRootPart(ExcelPartKind.CoreProperties), document.PackageRootPart(ExcelPartKind.ApplicationProperties),
                    document.PackageRootPart(ExcelPartKind.CustomProperties) },
                root.Any(ExcelPackage.IsReferenceRelationship),
                root.Any(relationship => relationship.IsExternal && !ExcelPackage.IsReferenceRelationship(relationship)),
                root.Any(ExcelPackage.IsDataPartReference), out skipReason);
        }

        private ExcelSheet GetMaterializedSaveWorksheet(OfficeXmlNode sheet) => new(this, sheet);

        private static string? ReadMaterializedSheetStateText(OfficeXmlNode sheet) {
            string? state = sheet.Attribute("state");
            if (state == null) return null;
            // The simple writer accepts only the schema's spellings, checked before it touches the destination.
            return state switch {
                "hidden" or "veryHidden" or "visible" => state,
                _ => throw new FormatException("The sheet state '" + state + "' is not a valid value.")
            };
        }

        private ExcelSheet WrapChartDataSheet(OfficeXmlNode sheet) => new(this, sheet);

        private ExcelSheet CreateChartDataWorksheet(string name) => new(this, WorkbookPartRoot, name);

        internal uint GetNextBoundWorksheetId() => id.Max() + 1U;

        internal void RecordBoundWorksheetId(uint sheetId) => id.Add(sheetId);

        internal static OfficeXmlNode SeedWorksheetWorkbookPart(ExcelPartRef workbook, string namespaceUri) =>
            CreateWorksheetPartRoot(workbook, namespaceUri, "workbook", "x");

        private void BindWorksheetAfterPackageReload(ExcelSheet wrapper, OfficeXmlNode sheet, ExcelPartRef part, bool packageWasSaved) =>
            wrapper.RebindAfterPackageReload(sheet, part, packageWasSaved);

        // ---- Opening ----------------------------------------------------------------------------------------------

        private static ExcelDocument OpenMaterializedFileBackedPackage(Stream packageStream, string filePath,
            ExcelLoadOptions options, CancellationToken cancellationToken) {
            OfficeOpenXmlPackageOptions? settings = options.PackageOptions;
            long maximum = ReadMaxCharactersInPart(settings);
            bool normalized = ExcelPackageUtilities.NormalizeContentTypes(packageStream, leaveOpen: true, maxCharactersInPart: maximum);
            cancellationToken.ThrowIfCancellationRequested();
            packageStream.Position = 0;
            ExcelPackage package = ExcelPackage.Open(packageStream, options.AccessMode == OfficeDocumentAccessMode.ReadOnly, settings, ownsSource: false);
            try {
                cancellationToken.ThrowIfCancellationRequested();
                ExcelDocument document = CreateDocument(package, filePath, ownedOpenStream: packageStream,
                    packageContentTypesKnownNormalized: normalized, persistenceMode: options.PersistenceMode);
                document._sourceMaxCharactersInPart = maximum;
                document._extensionIdsUnchecked = true;
                document._loadSettings = settings;
                document._usesFileBackedPackage = true;
                document._readSnapshotAllowed = IsPlainLoadSettings(settings);
                cancellationToken.ThrowIfCancellationRequested();
                return document;
            } catch {
                package.Dispose();
                throw;
            }
        }

        private static ExcelDocument CreateDocument(
            ExcelPackage package,
            string? filePath,
            Stream? packageStream = null,
            Stream? sourceStream = null,
            bool copyPackageToSourceOnDispose = false,
            bool leaveSourceStreamOpen = true,
            bool copyPackageToFilePathOnDispose = false,
            Stream? ownedOpenStream = null,
            bool packageContentTypesKnownNormalized = false,
            byte[]? unchangedPackageBytes = null,
            OfficeDocumentPersistenceMode persistenceMode = OfficeDocumentPersistenceMode.Explicit) {
            bool keepPackageStream = copyPackageToSourceOnDispose || copyPackageToFilePathOnDispose;
            var document = new ExcelDocument {
                FilePath = filePath,
                _packageValue = package,
                _workBookPartValue = GetWorkbookPartOrThrow(package),
                _packageStream = keepPackageStream ? packageStream : null,
                _sourceStream = sourceStream,
                _ownedOpenStream = ownedOpenStream,
                _copyPackageToSourceOnDispose = copyPackageToSourceOnDispose && sourceStream != null,
                _copyPackageToFilePathOnDispose = copyPackageToFilePathOnDispose && packageStream != null && !string.IsNullOrEmpty(filePath),
                _leaveSourceStreamOpen = leaveSourceStreamOpen,
                _packageContentTypesKnownNormalized = packageContentTypesKnownNormalized,
                _simplePackageContentKnown = false,
                _requiresSavePreflight = false,
                _packageDirty = false,
                _packagePropertiesDirty = false,
                _unchangedPackageBytes = packageContentTypesKnownNormalized ? unchangedPackageBytes : null,
                _persistenceMode = persistenceMode,
            };

            document.InitializeDocumentProperties();
            document.ApplicationProperties = new ExcelApplicationProperties(document);
            document.LoadCustomDocumentProperties();
            ExcelChartAxisIdGenerator.ReadChartRelationships(document.WorkbookPartRoot);
            return document;
        }

        /// <summary>Opens the package over a loaded, normalized package stream and creates the document around it.</summary>
        private static ExcelDocument OpenMaterializedDocument(
            Stream normalizedStream,
            bool readOnly,
            OfficeOpenXmlPackageOptions? loadSettings,
            string? filePath,
            bool retainPackageStream,
            Stream? associatedStream,
            bool copyBackToSource,
            bool leaveSourceStreamOpen,
            bool copyBackToFilePath,
            byte[] unchangedPackageBytes,
            OfficeDocumentPersistenceMode persistenceMode) {
            ExcelPackage package = ExcelPackage.Open(normalizedStream, readOnly, loadSettings, ownsSource: false);
            ExcelDocument document;
            try {
                document = CreateDocument(
                    package,
                    filePath,
                    retainPackageStream ? normalizedStream : null,
                    associatedStream,
                    copyBackToSource,
                    leaveSourceStreamOpen,
                    copyPackageToFilePathOnDispose: copyBackToFilePath,
                    packageContentTypesKnownNormalized: true,
                    unchangedPackageBytes: unchangedPackageBytes,
                    persistenceMode: persistenceMode);
                // A Word or PowerPoint package opens as a package too, but its main part is not a workbook.
                ExcelPartRef workbook = document.WorkbookPartRoot;
                if (workbook.Root.LocalName != "workbook") {
                    throw OfficeInvalidFile.Package(
                        $"The file is not an Excel workbook. Its main part '{workbook.Name}' has the content type '{workbook.ContentType}'.",
                        partName: workbook.Name);
                }
            } catch {
                package.Dispose();
                throw;
            }
            document._packageCopyOnWriteStream = retainPackageStream ? null : normalizedStream as OfficeCopyOnWriteStream;
            document._sourceMaxCharactersInPart = ReadMaxCharactersInPart(loadSettings);
            document._loadSettings = loadSettings;
            // The streaming readers apply neither setting, so those loads read through the package.
            document._readSnapshotAllowed = IsPlainLoadSettings(loadSettings);
            return document;
        }

        /// <summary>The part size limit the settings apply, 0 for none.</summary>
        private static long ReadMaxCharactersInPart(OfficeOpenXmlPackageOptions? settings) => settings?.MaxCharactersInPart ?? 0;

        /// <summary>
        /// The settings without a part size limit that no part of the package can reach, because a part never holds more
        /// characters than bytes. Every read checks a part against the length its ZIP entry declares. A workbook within
        /// the limit then loads, and reads its cells, like one loaded without a limit.
        /// </summary>
        private static OfficeOpenXmlPackageOptions? WithoutUnreachablePartLimit(OfficeOpenXmlPackageOptions? settings, byte[] package) {
            if (settings == null || settings.MaxCharactersInPart <= 0) return settings;
            // An unreadable directory keeps the limit; the load reports the damage itself.
            if (OfficeArchiveSafety.LargestEntryLength(package, OfficePackageSecurityOptions.SecureDefaults.MaxPartCount) is not { } largest
                || largest > settings.MaxCharactersInPart) return settings;
            return new OfficeOpenXmlPackageOptions {
                MarkupCompatibilityMode = settings.MarkupCompatibilityMode,
                MarkupCompatibilityTargetVersion = settings.MarkupCompatibilityTargetVersion,
            };
        }

        /// <summary>Whether the settings read parts as written: no size limit and no markup-compatibility processing.</summary>
        private static bool IsPlainLoadSettings(OfficeOpenXmlPackageOptions? settings) =>
            settings == null || settings.MaxCharactersInPart == 0 && settings.MarkupCompatibilityMode == OfficeOpenXmlMarkupCompatibilityMode.NoProcess;

        // ---- Document type ----------------------------------------------------------------------------------------

        /// <summary>Gives the open package's main part the content type of <paramref name="target"/>.</summary>
        private void ReplaceMaterializedMainPartType(ExcelDocumentType target) {
            ExcelPartRef workbook = WorkbookPartRoot;
            Package.ChangeContentType(workbook.PackagePart!, MainContentType(target));
            ForgetKnownWorkbookPart();
        }

        internal static string MainContentType(ExcelDocumentType type) => type switch {
            ExcelDocumentType.Workbook => ExcelPackagePartTypes.WorkbookContentType,
            ExcelDocumentType.Template => ExcelPackagePartTypes.TemplateContentType,
            ExcelDocumentType.MacroEnabledWorkbook => ExcelPackagePartTypes.MacroEnabledWorkbookContentType,
            ExcelDocumentType.MacroEnabledTemplate => ExcelPackagePartTypes.MacroEnabledTemplateContentType,
            ExcelDocumentType.AddIn => ExcelPackagePartTypes.AddInContentType,
            _ => throw new ArgumentOutOfRangeException(nameof(type), type, "Unsupported Excel document type.")
        };

        private ExcelDocumentType ReadOpenDocumentType() => WorkbookPartRoot.ContentType switch {
            ExcelPackagePartTypes.TemplateContentType => ExcelDocumentType.Template,
            ExcelPackagePartTypes.MacroEnabledWorkbookContentType => ExcelDocumentType.MacroEnabledWorkbook,
            ExcelPackagePartTypes.MacroEnabledTemplateContentType => ExcelDocumentType.MacroEnabledTemplate,
            ExcelPackagePartTypes.AddInContentType => ExcelDocumentType.AddIn,
            _ => ExcelDocumentType.Workbook
        };

        private void RestoreOpenDocumentType(ExcelDocumentType originalType, bool markDirty = true) {
            if (ReadOpenDocumentType() == originalType) return;
            ChangeSpreadsheetDocumentType(originalType);
            if (markDirty) MarkPackageDirty();
        }

        private void EnsureMacroEnabledDocumentType() {
            ExcelDocumentType type = ReadOpenDocumentType();
            ExcelDocumentType target = type == ExcelDocumentType.Template || type == ExcelDocumentType.MacroEnabledTemplate
                ? ExcelDocumentType.MacroEnabledTemplate
                : ExcelDocumentType.MacroEnabledWorkbook;
            if (type != target) ChangeSpreadsheetDocumentType(target);
        }

        // ---- Package root parts -----------------------------------------------------------------------------------

        /// <summary>The first part the package relates to with the relationship type of <paramref name="kind"/>, or none.</summary>
        internal ExcelPartRef PackageRootPart(ExcelPartKind kind) {
            foreach ((_, ExcelPartRef part) in ReadPackageRootPartRelationships()) {
                if (part.Kind == kind) return part;
            }
            return default;
        }

        /// <summary>Enumerates the package's root relationship targets.</summary>
        internal IEnumerable<ExcelPartRef> ReadPackageRootParts() => ReadPackageRootPartRelationships().Select(pair => pair.Part).ToList();

        private IEnumerable<(string Id, ExcelPartRef Part)> ReadPackageRootPartRelationships() {
            ExcelPackage package = Package;
            return package.RelatedParts(null, ExcelPartKind.Other).Select(pair => (pair.Id, new ExcelPartRef(pair.Part))).ToList();
        }

        private IEnumerable<(string Id, string Type, string Target, bool External)> ReadPackageRootReferenceRelationships() =>
            ExcelPartRef.ReadReferenceRelationships(Package, null);

        private bool HasPackageRootDataPartReferences() => Package.Relationships(null).Any(ExcelPackage.IsDataPartReference);

        internal ExcelPartRef GetMaterializedPropertiesPart(ExcelPartKind kind, bool create = false) {
            if (kind is not (ExcelPartKind.ApplicationProperties or ExcelPartKind.CustomProperties)) throw new ArgumentOutOfRangeException(nameof(kind));
            ExcelPartRef part = PackageRootPart(kind);
            if (!create) return part;
            if (!part.Exists) part = AddPackageRootPart(kind);
            if (!part.Root.Exists) {
                int ns = kind == ExcelPartKind.ApplicationProperties ? OfficeXmlNamespaces.ExtendedProperties : OfficeXmlNamespaces.CustomProperties;
                OfficeXmlTree tree = OfficeXmlTree.Create(Package.Opc.Namespaces, ns, "Properties");
                if (kind == ExcelPartKind.CustomProperties || kind == ExcelPartKind.ApplicationProperties)
                    tree.DeclareNamespace(tree.Root, "vt", Package.Opc.Namespaces.GetUri(OfficeXmlNamespaces.DocPropsVTypes));
                Package.SetTree(part.PackagePart!, tree);
            }
            return part;
        }

        /// <summary>The package's application or custom properties part, added empty when there is none.</summary>
        internal ExcelPartRef GetOrAddMaterializedPropertiesPart(ExcelPartKind kind) {
            if (kind is not (ExcelPartKind.ApplicationProperties or ExcelPartKind.CustomProperties)) throw new ArgumentOutOfRangeException(nameof(kind));
            ExcelPartRef part = PackageRootPart(kind);
            return part.Exists ? part : AddPackageRootPart(kind);
        }

        private ExcelPartRef AddPackageRootPart(ExcelPartKind kind) =>
            new(Package.AddPart(null, ExcelPackagePartTypes.Get(kind)));

        internal void DeleteMaterializedPropertiesPart(ExcelPartRef part) {
            if (part.PackagePart is { } packagePart) Package.DeletePart(packagePart);
        }

        private bool HasMaterializedSignatureOrigin() => PackageRootPart(ExcelPartKind.DigitalSignatureOrigin).Exists;

        private int CountMaterializedPackageSignatures() =>
            PackageRootPart(ExcelPartKind.DigitalSignatureOrigin).PartsOfKind(ExcelPartKind.DigitalSignature).Count();

        private void RemoveMaterializedPackageSignatureOrigin() {
            if (PackageRootPart(ExcelPartKind.DigitalSignatureOrigin).PackagePart is { } origin) Package.DeletePart(origin);
        }

        private bool HasLoadedCarriageReturnParts() => CollectLoadedCarriageReturnParts(ExcelPartRef.Workbook(this)).Count > 0;

        internal void CommitMaterializedPivotXml() => ExcelPivotParts.CommitLoadedXml(WorkbookPartRoot);

        // ---- Pivot lookups ----------------------------------------------------------------------------------------

        /// <summary>The package part of a pivot table, or none.</summary>
        internal ExcelPartRef FindPivotTablePartRef(ExcelPivotTableInfo pivot) {
            foreach (ExcelPartRef worksheet in WorkbookPartRoot.PartsOfKind(ExcelPartKind.Worksheet)) {
                foreach (ExcelPartRef part in worksheet.PartsOfKind(ExcelPartKind.Pivot)) {
                    PivotXml.PivotTableDefinition? definition = part.ReadPivotXml<PivotXml.PivotTableDefinition>();
                    if (definition?.CacheId == pivot.CacheId && string.Equals(definition?.Name, pivot.Name, StringComparison.OrdinalIgnoreCase))
                        return part;
                }
            }
            return default;
        }

        private PivotXml.PivotCacheDefinition? ReadBoundInteractionCache(ExcelPivotTableInfo pivot) =>
            FindPivotTablePartRef(pivot).FirstPartOfKind(ExcelPartKind.PivotCacheDefinition).ReadPivotXml<PivotXml.PivotCacheDefinition>();

        private IEnumerable<PivotXml.PivotCacheDefinition> ReadBoundPivotCacheDefinitions() {
            foreach (ExcelPartRef part in AllWorkbookPartsOfKind(ExcelPartKind.PivotCacheDefinition)) {
                if (part.ReadPivotXml<PivotXml.PivotCacheDefinition>() is { } definition) yield return definition;
            }
        }

        /// <summary>The parts of one kind reachable from the workbook part, each once, breadth first.</summary>
        private IEnumerable<ExcelPartRef> AllWorkbookPartsOfKind(ExcelPartKind kind) {
            var visited = new HashSet<ExcelPartRef>();
            var queue = new Queue<ExcelPartRef>();
            queue.Enqueue(WorkbookPartRoot);
            while (queue.Count > 0) {
                ExcelPartRef current = queue.Dequeue();
                foreach ((_, ExcelPartRef part) in current.Parts) {
                    if (!visited.Add(part)) continue;
                    if (part.Kind == kind) yield return part;
                    queue.Enqueue(part);
                }
            }
        }

        /// <summary>The workbook part the document was bound to, without opening or flushing the package.</summary>
        private ExcelPartRef BoundWorkbookPart => _workBookPartValue;

        /// <summary>The workbook part the styles state was last read through, without opening or flushing the package.</summary>
        private ExcelPartRef BoundWorkbookPartForStyles => _workBookPartValue;

        // ---- Core properties --------------------------------------------------------------------------------------

        private ExcelCorePropertyValues? _coreProperties;

        private ExcelCorePropertyValues CoreProperties => _coreProperties ??= ExcelCorePropertyValues.Read(Package);

        /// <summary>The package has its core properties once one is set; reading them creates nothing.</summary>
        internal void TouchMaterializedPackageProperties() => _ = CoreProperties;

        internal string? ReadMaterializedCoreText(string name) => CoreProperties.GetText(name);

        internal void WriteMaterializedCoreText(string name, string? value) => CoreProperties.SetText(name, value);

        internal DateTime? ReadMaterializedCoreDate(string name) => CoreProperties.GetDate(name);

        internal void WriteMaterializedCoreDate(string name, DateTime? value) => CoreProperties.SetDate(name, value);

        /// <summary>Sets a text core property by its element name in the core properties part.</summary>
        internal void SetMaterializedCoreProperty(string elementName, string value) => CoreProperties.SetText(elementName, value);

        /// <summary>Sets a date core property by its element name; null keeps the current value.</summary>
        internal void SetMaterializedCoreDate(string elementName, DateTime? value) {
            if (value.HasValue) CoreProperties.SetDate(elementName, value);
        }

        internal string? ReadMaterializedCorePropertiesXml() => CoreProperties.HasValues ? CreateMaterializedCorePropertiesXml() : null;

        private string CreateMaterializedCorePropertiesXml() => CoreProperties.CreateXml();

        /// <summary>The core properties without the modification time as XML, and the times at full precision. A time that a save set doesn't count as a change.</summary>
        private (string Xml, DateTime? Created, DateTime? Modified, DateTime? LastPrinted) ReadMaterializedCorePropertiesSnapshot() {
            ExcelCorePropertyValues values = CoreProperties;
            DateTime? modified = values.GetDate("modified");
            if (modified != null && modified == _modificationStamp.Saved) modified = _modificationStamp.Before;
            return (values.CreateXml(includeModified: false), values.GetDate("created"), modified, values.GetDate("lastPrinted"));
        }

        /// <summary>The package's title, creator, subject and keywords, as its core properties hold them.</summary>
        internal (string? Title, string? Creator, string? Subject, string? Keywords) ReadInspectedPackageProperties() {
            ExcelCorePropertyValues values = CoreProperties;
            return (values.GetText("title"), values.GetText("creator"), values.GetText("subject"), values.GetText("keywords"));
        }

        /// <summary>The targets of the package's root relationships, without exposing the package to callers.</summary>
        internal IEnumerable<ExcelPartRef> ReadInspectedPackageRootParts() => ReadPackageRootParts();

        private void WriteCorePropertiesIfChanged() {
            if (_coreProperties is { Changed: true } values && _packageValue != null) values.WriteTo(_packageValue);
        }

        internal static string CreateCorePropertiesXml(ExcelCorePropertyValues properties) => properties.CreateXml();
    }

    /// <summary>The package's core properties as values, read from its core properties part and written back to it.</summary>
    internal sealed class ExcelCorePropertyValues {
        private static readonly string[] TextNames = {
            "title", "subject", "creator", "keywords", "description", "lastModifiedBy", "revision", "category", "version",
            "contentStatus", "identifier", "language", "contentType"
        };

        private readonly Dictionary<string, string?> _text = new(StringComparer.Ordinal);
        private readonly Dictionary<string, DateTime?> _dates = new(StringComparer.Ordinal);

        internal bool Changed { get; private set; }

        internal static ExcelCorePropertyValues Read(ExcelPackage package) {
            var values = new ExcelCorePropertyValues();
            ExcelPackagePart? part = CorePart(package);
            if (part == null || package.Tree(part) is not { } tree) return values;
            for (int node = tree.FirstChildOf(tree.Root); node != OfficeXmlTree.NoNode; node = tree.NextSiblingOf(node)) {
                if (tree.KindOf(node) != OfficeXmlTreeNodeKind.Element) continue;
                string name = tree.LocalNameOf(node);
                string text = tree.GetInnerText(node);
                if (name is "created" or "modified" or "lastPrinted") {
                    values._dates[name] = ParseDate(text);
                } else if (Array.IndexOf(TextNames, name) >= 0) {
                    values._text[name] = text;
                }
            }
            return values;
        }

        private static DateTime? ParseDate(string text) {
            if (string.IsNullOrWhiteSpace(text)) return null;
            try {
                return XmlConvert.ToDateTime(text.Trim(), XmlDateTimeSerializationMode.Utc);
            } catch (FormatException) {
                return null;
            }
        }

        private static ExcelPackagePart? CorePart(ExcelPackage package) {
            foreach (ExcelRelationship relationship in package.Relationships(null)) {
                if (relationship.IsExternal || relationship.TargetPart == null) continue;
                if (string.Equals(relationship.NormalizedType, ExcelPackagePartTypes.CorePropertiesRelationshipType, StringComparison.Ordinal))
                    return package.Part(relationship.TargetPart);
            }
            return null;
        }

        internal bool HasValues => _text.Values.Any(value => !string.IsNullOrEmpty(value)) || _dates.Values.Any(value => value.HasValue);

        internal string? GetText(string name) {
            if (Array.IndexOf(TextNames, name) < 0) throw new ArgumentOutOfRangeException(nameof(name), name, "Unknown text core property.");
            return _text.TryGetValue(name, out string? value) ? value : null;
        }

        internal void SetText(string name, string? value) {
            if (Array.IndexOf(TextNames, name) < 0) throw new ArgumentOutOfRangeException(nameof(name), name, "Unknown text core property.");
            if (value != null) XmlConvert.VerifyXmlChars(value);
            _text[name] = value;
            Changed = true;
        }

        internal DateTime? GetDate(string name) {
            if (name is not ("created" or "modified" or "lastPrinted")) throw new ArgumentOutOfRangeException(nameof(name), name, "Unknown date core property.");
            return _dates.TryGetValue(name, out DateTime? value) ? value : null;
        }

        internal void SetDate(string name, DateTime? value) {
            if (name is not ("created" or "modified" or "lastPrinted")) throw new ArgumentOutOfRangeException(nameof(name), name, "Unknown date core property.");
            _dates[name] = value;
            Changed = true;
        }

        /// <summary>The core properties part as the package writes it.</summary>
        internal string CreateXml(bool includeModified = true) {
            var builder = new StringBuilder(512);
            builder.Append("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
            builder.Append("<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" ");
            builder.Append("xmlns:dc=\"http://purl.org/dc/elements/1.1/\" ");
            builder.Append("xmlns:dcterms=\"http://purl.org/dc/terms/\" ");
            builder.Append("xmlns:dcmitype=\"http://purl.org/dc/dcmitype/\" ");
            builder.Append("xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">");
            AppendText(builder, "dc:title", GetText("title"));
            AppendText(builder, "dc:subject", GetText("subject"));
            AppendText(builder, "dc:creator", GetText("creator"));
            AppendText(builder, "cp:keywords", GetText("keywords"));
            AppendText(builder, "dc:description", GetText("description"));
            AppendText(builder, "cp:lastModifiedBy", GetText("lastModifiedBy"));
            AppendText(builder, "cp:revision", GetText("revision"));
            AppendText(builder, "cp:category", GetText("category"));
            AppendText(builder, "cp:version", GetText("version"));
            AppendText(builder, "cp:contentStatus", GetText("contentStatus"));
            AppendText(builder, "dc:identifier", GetText("identifier"));
            AppendText(builder, "dc:language", GetText("language"));
            AppendDate(builder, "cp:lastPrinted", GetDate("lastPrinted"), includeW3CType: false);
            AppendDate(builder, "dcterms:created", GetDate("created"), includeW3CType: true);
            if (includeModified) AppendDate(builder, "dcterms:modified", GetDate("modified"), includeW3CType: true);
            builder.Append("</cp:coreProperties>");
            return builder.ToString();
        }

        private static void AppendText(StringBuilder builder, string elementName, string? value) {
            if (string.IsNullOrEmpty(value)) return;
            builder.Append('<').Append(elementName).Append('>');
            builder.Append(System.Security.SecurityElement.Escape(value));
            builder.Append("</").Append(elementName).Append('>');
        }

        private static void AppendDate(StringBuilder builder, string elementName, DateTime? value, bool includeW3CType) {
            if (!value.HasValue) return;
            builder.Append('<').Append(elementName);
            if (includeW3CType) builder.Append(" xsi:type=\"dcterms:W3CDTF\"");
            builder.Append('>');
            builder.Append(value.Value.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture));
            builder.Append("</").Append(elementName).Append('>');
        }

        /// <summary>Writes the values into the package's core properties part, adding the part when there is none.</summary>
        internal void WriteTo(ExcelPackage package) {
            byte[] xml = Encoding.UTF8.GetBytes(CreateXml());
            ExcelPackagePart? part = CorePart(package);
            if (part == null) {
                if (!HasValues) {
                    Changed = false;
                    return;
                }
                // A relationship whose part is missing gives way to the new part, since a package has one core properties part.
                foreach (ExcelRelationship missing in package.Relationships(null).Where(relationship => !relationship.IsExternal
                    && string.Equals(relationship.NormalizedType, ExcelPackagePartTypes.CorePropertiesRelationshipType, StringComparison.Ordinal)).ToList()) {
                    package.RemoveRelationship(null, missing.Id);
                }
                // A part the package relationships do not point to can already hold the usual name; leave it as it is.
                string partName = package.Opc.FreePartName("/docProps/core", ".xml", firstNumber: 1);
                part = package.AddPartNamed(null, partName, ExcelPackagePartTypes.Get(ExcelPartKind.CoreProperties).ContentType!,
                    ExcelPackagePartTypes.CorePropertiesRelationshipType, null, ExcelPartKind.CoreProperties);
            }
            package.SetBytes(part, xml);
            Changed = false;
        }
    }
}
