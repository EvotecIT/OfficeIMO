using System.Globalization;
using System.Diagnostics;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>
    /// The bridge between OfficeIMO's own Open XML layer and the Open XML SDK model. The owned engine hands the bridge
    /// the package bytes it holds; the bridge opens the SDK package over them with the load's settings, binds the
    /// worksheets the document has handed out, writes the values recorded so far through the model, and from then on
    /// the SDK package owns the document's saving. Everything the engine does without the SDK lives outside this folder.
    /// </summary>
    public partial class ExcelDocument {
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
                // ValidateOpenXml has historically normalized the worksheet order before checking it.
                try {
                    foreach (ExcelSheet sheet in Sheets) sheet.EnsureWorksheetElementOrder();
                } catch { }
            }

            if (IsSdkDeferred && !RequiresDeferredMaterialization
                && WithDeferredOpenGate(() => SnapshotIncludingRecordedCells(includePendingCustomProperties: true)) is { } bytes)
                return new MemoryStream(bytes, writable: false);

            MaterializeDeferredDataSetImport();
            CommitPendingPartStreams();
            var worksheets = CollectLoadedWorksheetGrids();
            FileStream snapshot = OfficeTemporaryFile.Create("OfficeIMO.Excel-Validation-", ".tmp",
                FileOptions.SequentialScan, out _);
            try {
                using (_spreadSheetDocument.Clone(snapshot)) { }
                snapshot.Position = 0;
                if (worksheets.Count == 0) return snapshot;

                FileStream assembled = OfficeTemporaryFile.Create("OfficeIMO.Excel-Validation-Grid-", ".tmp",
                    FileOptions.SequentialScan, out _);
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

        private void ExposeMaterializedWorkbookForInspection() => _ = OpenXmlDocument;

        private void CollectHiddenPackageProperties(OfficeHiddenDataCollector collector) {
            OfficeOpenXmlHiddenData.InspectDocumentProperties(_spreadSheetDocument, collector);
            OfficeOpenXmlHiddenData.InspectCustomProperties(_spreadSheetDocument, collector, name => RemoveCustomDocumentProperty(name));
        }

        private void CollectHiddenPackagePayloads(OfficeHiddenDataCollector collector) {
            WorkbookPart workbook = WorkbookPartRoot;
            OfficeOpenXmlHiddenData.InspectCustomXml(workbook, workbook.CustomXmlParts, collector, part =>
                OfficeOpenXmlHiddenData.ReadRootNamespace(part) == DataMashupNamespace
                    ? "Power Query stores the workbook's queries here; delete the queries in Excel to remove it."
                    : null);
            OfficeOpenXmlHiddenData.InspectThumbnail(_spreadSheetDocument, collector);
            OfficeOpenXmlHiddenData.InspectImagesAndProvenance(_spreadSheetDocument, collector);
            OfficeOpenXmlHiddenData.InspectPrinterSettings(_spreadSheetDocument, collector);
        }

        private OfficeVbaProjectInfo? InspectMaterializedVbaProject(bool includeSha256, long maxBytes) =>
            WorkbookPartRoot.VbaProjectPart is { } part ? OfficeOpenXmlPackagePayload.CreateVbaProjectInfo(part, includeSha256, maxBytes) : null;

        private byte[]? ReadMaterializedMacroBytes(long? maxBytes) =>
            WorkbookPartRoot.VbaProjectPart is { } part ? OfficeOpenXmlPackagePayload.ReadBytes(part, maxBytes) : null;

        private void SaveMaterializedMacroBytes(string path, long? maxBytes) {
            if (WorkbookPartRoot.VbaProjectPart is { } part) OfficeOpenXmlPackagePayload.SaveBytes(part, path, maxBytes);
        }

        private IReadOnlyList<OfficeEmbeddedPayloadInfo> ReadMaterializedEmbeddedPayloads(bool includeSha256) =>
            OfficeOpenXmlPackagePayload.FindEmbeddedPayloads(_spreadSheetDocument)
                .Select(handle => OfficeOpenXmlPackagePayload.CreateInfo(handle, includeSha256)).ToArray();

        private byte[] ExtractMaterializedEmbeddedPayload(string id, long? maxBytes) =>
            OfficeOpenXmlPackagePayload.ReadBytes(OfficeOpenXmlPackagePayload.FindEmbeddedPayload(_spreadSheetDocument, id).Part, maxBytes);

        private void SaveMaterializedEmbeddedPayload(string id, string path, long? maxBytes) =>
            OfficeOpenXmlPackagePayload.SaveBytes(OfficeOpenXmlPackagePayload.FindEmbeddedPayload(_spreadSheetDocument, id).Part, path, maxBytes);

        private void ReplaceMaterializedEmbeddedPayload(string id, byte[] bytes) =>
            OfficeOpenXmlPackagePayload.ReplaceBytes(OfficeOpenXmlPackagePayload.FindEmbeddedPayload(_spreadSheetDocument, id).Part, bytes);

        private bool RemoveMaterializedEmbeddedPayload(string id) {
            OfficeOpenXmlPayloadHandle? handle = OfficeOpenXmlPackagePayload.FindEmbeddedPayloads(_spreadSheetDocument)
                .FirstOrDefault(candidate => string.Equals(candidate.Id, id, StringComparison.Ordinal));
            if (handle == null) return false;
            OfficeOpenXmlPackagePayload.RemovePart(handle);
            return true;
        }

        private void EnsureMacroEnabledDocumentType() {
            ExcelDocumentType type = ReadOpenDocumentType();
            ExcelDocumentType target = type == ExcelDocumentType.Template
                || type == ExcelDocumentType.MacroEnabledTemplate
                ? ExcelDocumentType.MacroEnabledTemplate
                : ExcelDocumentType.MacroEnabledWorkbook;
            if (type != target) {
                ChangeSpreadsheetDocumentType(target);
            }
        }

        private byte[]? ReadMaterializedVbaProject(long maximumBytes) {
            VbaProjectPart? part = WorkbookPartRoot?.VbaProjectPart;
            return part == null ? null : OfficeVbaProjectPartEditor.Read(part, maximumBytes);
        }

        private void EnsureCanReplaceMaterializedVbaProject(byte[] bytes, OfficeVbaWriteOptions options) =>
            OfficeVbaProjectPartEditor.EnsureCanApply(WorkbookPartRoot.VbaProjectPart, bytes, options);

        private bool ReplaceMaterializedVbaProject(byte[] bytes, OfficeVbaWriteOptions options) {
            WorkbookPart workbook = WorkbookPartRoot;
            return OfficeVbaProjectPartEditor.Apply(workbook, workbook.VbaProjectPart, bytes, options, out _);
        }

        private SpreadsheetDocument? _packageOnCopyOnWriteStream;

        /// <summary>
        /// Underlying Open XML spreadsheet document instance.
        /// </summary>
        internal SpreadsheetDocument _spreadSheetDocument {
            get {
                if (_deferredWorkbook != null || _deferredSdkOpening) OpenDeferredSdk(null);
                FlushPendingPackageEditsIfAny();
                return _spreadSheetDocumentValue;
            }
            set => _spreadSheetDocumentValue = value;
        }

        private SpreadsheetDocument _spreadSheetDocumentValue = null!;

        /// <summary>Gets the underlying package for the workbook metadata and relationships still managed by the SDK.</summary>
        internal SpreadsheetDocument OpenXmlDocument {
            get {
                _openXmlDocumentExposed = true;
                if (_materializedDirectDataSetFastSaveModel != null) {
                    // Rows kept for the direct writer would replace edits made through the package, so the worksheet
                    // holds them from here on and the save writes it.
                    MaterializeDirectDataSetFastSaveModelIfNeeded();
                    _materializedDirectDataSetFastSaveModel = null;
                    _materializedDirectDataSetFastSaveModelHasMaterializedWorksheet = false;
                }

                SpreadsheetDocument document = _spreadSheetDocument;
                CommitPendingPartStreams();
                MarkPackageExposed(document);
                ExcelPivotParts.MarkPackageExposed(document);
                return document;
            }
        }
        private bool _openXmlDocumentExposed;
        internal bool IsOpenXmlDocumentExposed => _openXmlDocumentExposed;
        private WorkbookPart _workBookPart {
            get {
                if (_deferredWorkbook != null || _deferredSdkOpening) OpenDeferredSdk(null);
                FlushPendingPackageEditsIfAny();
                return _workBookPartValue;
            }
            set => _workBookPartValue = value;
        }

        private WorkbookPart _workBookPartValue = null!;

        /// <summary>The workbook part of the open package, or none when no package is open.</summary>
        private ExcelPartRef OpenWorkbookPartOrNone => ExcelPartRef.FromSdk(_spreadSheetDocument?.WorkbookPart);

        private IDisposable GetMaterializedPackageLifetime() => _spreadSheetDocument;

        private bool HasMaterializedWorkbook() => _spreadSheetDocument != null;

        private void ClearMaterializedPackageReference() => _spreadSheetDocumentValue = null!;

        private bool IsPrivateCopyOnWritePackage() => ReferenceEquals(_spreadSheetDocument, _packageOnCopyOnWriteStream);

        private void StampMaterializedModificationTime() => _spreadSheetDocument.PackageProperties.Modified = DateTime.UtcNow;

        private void CopyMaterializedPackage(Stream destination, bool? isEditable = null) {
            using var copy = isEditable is bool writable
                ? _spreadSheetDocument.Clone(destination, writable)
                : _spreadSheetDocument.Clone(destination);
        }

        private void ReopenMaterializedPackage(Stream source) {
            _spreadSheetDocument = SpreadsheetDocument.Open(source, true, new OpenSettings { AutoSave = false });
            _workBookPart = WorkbookPartRoot;
            _sharedStringPart = default;
        }

        private static string? GetMaterializedMiscChildName(OfficeXmlNode root) =>
            root.SdkElement is OpenXmlElement element
                ? element.ChildElements.FirstOrDefault(static child => child is OpenXmlMiscNode)?.LocalName : null;

        private static bool IsMaterializedUnknownElement(OfficeXmlNode node) => node.SdkElement is OpenXmlUnknownElement;

        private static bool HasMaterializedUnknownDescendants(OfficeXmlNode root) =>
            root.SdkElement is OpenXmlElement element && element.Descendants<OpenXmlUnknownElement>().Any();

        private static ExcelStylesheet? ReadStylesForExtendedSave(ExcelPartRef part) =>
            part.SdkPart is WorkbookStylesPart styles
                && styles.GetParentParts().OfType<WorkbookPart>().FirstOrDefault() is { } workbook
                ? ReadAttachedStyles(workbook) : null;

        private string CreateMaterializedCorePropertiesXml() => CreateCorePropertiesXml(_spreadSheetDocument);

        internal static string CreateCorePropertiesXml(SpreadsheetDocument document) {
            var properties = document.PackageProperties;
            var builder = new System.Text.StringBuilder(512);
            builder.Append("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
            builder.Append("<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" ");
            builder.Append("xmlns:dc=\"http://purl.org/dc/elements/1.1/\" ");
            builder.Append("xmlns:dcterms=\"http://purl.org/dc/terms/\" ");
            builder.Append("xmlns:dcmitype=\"http://purl.org/dc/dcmitype/\" ");
            builder.Append("xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">");

            AppendCoreProperty(builder, "dc:title", properties.Title);
            AppendCoreProperty(builder, "dc:subject", properties.Subject);
            AppendCoreProperty(builder, "dc:creator", properties.Creator);
            AppendCoreProperty(builder, "cp:keywords", properties.Keywords);
            AppendCoreProperty(builder, "dc:description", properties.Description);
            AppendCoreProperty(builder, "cp:lastModifiedBy", properties.LastModifiedBy);
            AppendCoreProperty(builder, "cp:revision", properties.Revision);
            AppendCoreProperty(builder, "cp:category", properties.Category);
            AppendCoreProperty(builder, "cp:version", properties.Version);
            AppendCoreProperty(builder, "cp:contentStatus", properties.ContentStatus);
            AppendCoreProperty(builder, "dc:identifier", properties.Identifier);
            AppendCoreProperty(builder, "dc:language", properties.Language);
            AppendCoreDateProperty(builder, "cp:lastPrinted", properties.LastPrinted, includeW3CType: false);
            AppendCoreDateProperty(builder, "dcterms:created", properties.Created, includeW3CType: true);
            AppendCoreDateProperty(builder, "dcterms:modified", properties.Modified, includeW3CType: true);

            builder.Append("</cp:coreProperties>");
            return builder.ToString();
        }

        private static void AppendCoreProperty(System.Text.StringBuilder builder, string elementName, string? value) {
            if (string.IsNullOrEmpty(value)) {
                return;
            }

            builder.Append('<');
            builder.Append(elementName);
            builder.Append('>');
            AppendXmlEscaped(builder, value!);
            builder.Append("</");
            builder.Append(elementName);
            builder.Append('>');
        }

        private static void AppendCoreDateProperty(System.Text.StringBuilder builder, string elementName, DateTime? value, bool includeW3CType) {
            if (!value.HasValue) {
                return;
            }

            builder.Append('<');
            builder.Append(elementName);
            if (includeW3CType) {
                builder.Append(" xsi:type=\"dcterms:W3CDTF\"");
            }

            builder.Append('>');
            AppendXmlEscaped(builder, value.Value.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture));
            builder.Append("</");
            builder.Append(elementName);
            builder.Append('>');
        }

        private bool HasPackageRootHyperlinks() => _spreadSheetDocument.HyperlinkRelationships.Any();

        private static bool CanWriteMaterializedSimplePackage(ExcelDocument document, ExcelPartRef workbook, out string? skipReason) {
            SpreadsheetDocument package = document._spreadSheetDocument;
            return CanWriteSimplePackage(document.ReadPackageRootPartRelationships().Select(static pair => pair.Part), workbook,
                new[] { ExcelPartRef.FromSdk(package.CoreFilePropertiesPart), ExcelPartRef.FromSdk(package.ExtendedFilePropertiesPart),
                    ExcelPartRef.FromSdk(package.CustomFilePropertiesPart) }, package.HyperlinkRelationships.Any(),
                package.ExternalRelationships.Any(), package.DataPartReferenceRelationships.Any(), out skipReason);
        }

        private ExcelSheet GetMaterializedSaveWorksheet(OfficeXmlNode sheet) =>
            new(this, _spreadSheetDocument, (Sheet)sheet.SdkElement!);

        private static string? ReadMaterializedSheetStateText(OfficeXmlNode sheet) {
            var state = ((Sheet)sheet.SdkElement!).State;
            if (state == null) return null;
            // Reading the enum also checks the lexical form before the simple writer touches the destination.
            SheetStateValues value = state.Value;
            if (value == SheetStateValues.Hidden) return "hidden";
            if (value == SheetStateValues.VeryHidden) return "veryHidden";
            if (value == SheetStateValues.Visible) return "visible";
            return state.InnerText;
        }

        private static byte[]? ReadStylesForFastSave(ExcelPartRef workbook) =>
            workbook.SdkPart is WorkbookPart attached ? ReadAttachedStyles(attached)?.Write() : null;

        internal static bool HasMaterializedCarriageReturnText(OfficeXmlNode root) =>
            root.SdkElement is OpenXmlElement element && ExcelWorksheetMetadataScan.HasCarriageReturnText(element);

        // The schema validation callers still take SDK roots until they move to the owned package validator.
        internal static Dictionary<string, OpenXmlElement> CollectLoadedCarriageReturnParts(WorkbookPart workbookPart) =>
            CollectLoadedCarriageReturnParts(ExcelPartRef.FromSdk(workbookPart)).ToDictionary(
                pair => pair.Key, pair => (OpenXmlElement)pair.Value.SdkElement!, StringComparer.Ordinal);

        private static void RewritePackageWithOwnedParts(Stream source, Stream destination,
            IReadOnlyDictionary<string, OpenXmlElement> affected, IReadOnlyDictionary<string, ExcelWorksheetGrid> grids) =>
            RewritePackageWithOwnedParts(source, destination, affected.ToDictionary(pair => pair.Key,
                pair => OfficeXmlNode.FromSdk(pair.Value), StringComparer.Ordinal), grids);

        private static ExcelDocument OpenMaterializedFileBackedPackage(Stream packageStream, string filePath,
            ExcelLoadOptions options, CancellationToken cancellationToken) {
            OpenSettings settings = CreateOpenSettings(options.OpenSettings);
            bool normalized = ExcelPackageUtilities.NormalizeContentTypes(packageStream, leaveOpen: true,
                maxCharactersInPart: settings.MaxCharactersInPart);
            cancellationToken.ThrowIfCancellationRequested();
            packageStream.Position = 0;
            SpreadsheetDocument package = SpreadsheetDocument.Open(packageStream, options.AccessMode != DocumentAccessMode.ReadOnly, settings);
            try {
                cancellationToken.ThrowIfCancellationRequested();
                ExcelDocument document = CreateDocument(package, filePath, ownedOpenStream: packageStream,
                    packageContentTypesKnownNormalized: normalized, persistenceMode: options.PersistenceMode);
                document._sourceMaxCharactersInPart = settings.MaxCharactersInPart;
                document._usesFileBackedPackage = true;
                document._readSnapshotAllowed = settings.MaxCharactersInPart == 0
                    && settings.MarkupCompatibilityProcessSettings.ProcessMode == MarkupCompatibilityProcessMode.NoProcess;
                cancellationToken.ThrowIfCancellationRequested();
                return document;
            } catch {
                package.Dispose();
                throw;
            }
        }

        private void CloseMaterializedPackageBeforeReload() {
            try { _spreadSheetDocument.Dispose(); } catch { }
        }

        private void BindWorksheetAfterPackageReload(ExcelSheet wrapper, OfficeXmlNode sheet, ExcelPartRef part, bool packageWasSaved) =>
            wrapper.RebindAfterPackageReload(sheet, part, packageWasSaved);

        internal uint GetNextBoundWorksheetId() => id.Max() + 1U;

        internal void RecordBoundWorksheetId(uint sheetId) => id.Add(sheetId);

        internal static OfficeXmlNode SeedWorksheetWorkbookPart(ExcelPartRef workbook, string namespaceUri) =>
            ExcelDocument.CreateWorksheetPartRoot(workbook, namespaceUri, "workbook", "x");

        internal ExcelSheet GetWorksheetForPart(ExcelPartRef part) =>
            GetWorksheetForPart((WorksheetPart)part.SdkPart!);

        private PivotTablePart? FindPivotTablePart(ExcelPivotTableInfo pivot) {
            return WorkbookPartRoot.WorksheetParts
                .SelectMany(part => part.PivotTableParts)
                .FirstOrDefault(part =>
                    part.ReadPivotTableDefinitionXml()?.CacheId == pivot.CacheId
                    && string.Equals(part.ReadPivotTableDefinitionXml()?.Name, pivot.Name, StringComparison.OrdinalIgnoreCase));
        }

        private PivotXml.PivotCacheDefinition? ReadBoundInteractionCache(ExcelPivotTableInfo pivot) =>
            FindPivotTablePart(pivot)?.PivotTableCacheDefinitionPart?.ReadPivotCacheDefinitionXml();

        private IEnumerable<PivotXml.PivotCacheDefinition> ReadBoundPivotCacheDefinitions() {
            foreach (PivotTableCacheDefinitionPart part in WorkbookPartRoot.GetPartsOfType<PivotTableCacheDefinitionPart>()) {
                if (part.ReadPivotCacheDefinitionXml() is { } definition) yield return definition;
            }
        }

        private static bool IsLegacyOfficeImoPivotInteractionMetadataPart(OpenXmlPart part,
            ExcelPivotInteractionCacheKind kind) =>
            IsLegacyOfficeImoPivotInteractionMetadataPart(ExcelPartRef.FromSdk(part), kind);

        private static bool CombinedPivotInteractionMetadataContains(OpenXmlPart part,
            ExcelPivotInteractionCacheKind kind) =>
            CombinedPivotInteractionMetadataContains(ExcelPartRef.FromSdk(part), kind);

        private static ExcelDocument CreateDocument(
            SpreadsheetDocument spreadSheetDocument,
            string? filePath,
            Stream? packageStream = null,
            Stream? sourceStream = null,
            bool copyPackageToSourceOnDispose = false,
            bool leaveSourceStreamOpen = true,
            bool copyPackageToFilePathOnDispose = false,
            Stream? ownedOpenStream = null,
            bool packageContentTypesKnownNormalized = false,
            byte[]? unchangedPackageBytes = null,
            DocumentPersistenceMode persistenceMode = DocumentPersistenceMode.Explicit) {
            bool keepPackageStream = copyPackageToSourceOnDispose || copyPackageToFilePathOnDispose;
            var document = new ExcelDocument {
                FilePath = filePath,
                _spreadSheetDocument = spreadSheetDocument,
                _workBookPart = GetWorkbookPartOrThrow(spreadSheetDocument),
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

            document.Properties = new ExcelBuiltinDocumentProperties(document);
            document.ApplicationProperties = new ExcelApplicationProperties(document);
            document.CustomProperties.SetChangeHandler(document.MarkCustomDocumentPropertiesChanged);
            document.LoadCustomDocumentProperties();
            ExcelChartAxisIdGenerator.ReadChartRelationships(document._spreadSheetDocument);
            return document;
        }


        private static WorkbookPart GetWorkbookPartOrThrow(SpreadsheetDocument document) {
            ArgumentNullException.ThrowIfNull(document);

            var workbookPart = document.WorkbookPart;
            if (workbookPart != null) {
                return workbookPart;
            }

            workbookPart = document.GetPartsOfType<WorkbookPart>().FirstOrDefault();
            if (workbookPart != null) {
                return workbookPart;
            }

            throw new InvalidOperationException("WorkbookPart is null");
        }

        /// <summary>Opens the SDK package over a loaded, normalized package stream and creates the document around it.</summary>
        private static ExcelDocument OpenMaterializedDocument(
            Stream normalizedStream,
            bool readOnly,
            OfficeOpenXmlLoadSettings? loadSettings,
            string? filePath,
            bool retainPackageStream,
            Stream? associatedStream,
            bool copyBackToSource,
            bool leaveSourceStreamOpen,
            bool copyBackToFilePath,
            byte[] unchangedPackageBytes,
            DocumentPersistenceMode persistenceMode) {
            OpenSettings settings = CreateOpenSettings(loadSettings);
            var memDoc = readOnly
                ? OfficeIMO.OpenXml.Internal.OfficeOpenXmlReadOnlyPackage.OpenSpreadsheet(normalizedStream, settings)
                : SpreadsheetDocument.Open(normalizedStream, true, settings);
            ExcelDocument document = CreateDocument(
                memDoc,
                filePath,
                retainPackageStream ? normalizedStream : null,
                associatedStream,
                copyBackToSource,
                leaveSourceStreamOpen,
                copyPackageToFilePathOnDispose: copyBackToFilePath,
                packageContentTypesKnownNormalized: true,
                unchangedPackageBytes: unchangedPackageBytes,
                persistenceMode: persistenceMode);
            // A retained package must still write its final archive for the copy back, so it is never abandoned.
            document._packageCopyOnWriteStream = retainPackageStream ? null : normalizedStream as OfficeCopyOnWriteStream;
            document._packageOnCopyOnWriteStream = document._packageCopyOnWriteStream != null ? memDoc : null;
            document._sourceMaxCharactersInPart = settings.MaxCharactersInPart;
            // The streaming readers apply neither setting, so those loads stay on the SDK route.
            document._readSnapshotAllowed = IsPlainOpenSettings(settings);
            return document;
        }

        /// <summary>Whether <paramref name="exception"/> is the SDK's report of a package it cannot open.</summary>
        private static bool IsMaterializedPackageException(Exception exception) => exception is OpenXmlPackageException;

        /// <summary>The part size limit the settings apply, 0 for none.</summary>
        private static long ReadMaxCharactersInPart(OfficeOpenXmlLoadSettings? settings) => CreateOpenSettings(settings).MaxCharactersInPart;

        /// <summary>Whether the settings read parts as written: no size limit and no markup-compatibility processing.</summary>
        private static bool IsPlainLoadSettings(OfficeOpenXmlLoadSettings? settings) => IsPlainOpenSettings(CreateOpenSettings(settings));

        private static OpenSettings CreateOpenSettings(OfficeOpenXmlLoadSettings? openSettings) =>
            openSettings.ToOpenXml();

        /// <summary>Replaces the open package's main part with one of <paramref name="target"/>'s content type.</summary>
        private void ReplaceMaterializedMainPartType(ExcelDocumentType target) {
            // The SDK copies persisted main-part bytes, so save its DOM before replacing it.
            WorkbookPartRoot.Workbook?.Save();
            _spreadSheetDocument.ChangeDocumentType(target.ToOpenXml());
            ForgetKnownWorkbookPart();
            _workBookPart = _spreadSheetDocument.WorkbookPart
                ?? throw new InvalidOperationException("WorkbookPart is missing after the document type change.");
        }

        private ExcelDocumentType ReadOpenDocumentType() => _spreadSheetDocument.DocumentType switch {
            SpreadsheetDocumentType.Template => ExcelDocumentType.Template,
            SpreadsheetDocumentType.MacroEnabledWorkbook => ExcelDocumentType.MacroEnabledWorkbook,
            SpreadsheetDocumentType.MacroEnabledTemplate => ExcelDocumentType.MacroEnabledTemplate,
            SpreadsheetDocumentType.AddIn => ExcelDocumentType.AddIn,
            _ => ExcelDocumentType.Workbook
        };

        private void RestoreOpenDocumentType(ExcelDocumentType originalType, bool markDirty = true) {
            if (ReadOpenDocumentType() == originalType) return;
            ChangeSpreadsheetDocumentType(originalType);
            if (markDirty) MarkPackageDirty();
        }

        internal string? ReadMaterializedCorePropertiesXml() {
            SpreadsheetDocument package = _spreadSheetDocument;
            var properties = package.PackageProperties;
            bool hasValues = !string.IsNullOrEmpty(properties.Title) || !string.IsNullOrEmpty(properties.Subject)
                || !string.IsNullOrEmpty(properties.Creator) || !string.IsNullOrEmpty(properties.Keywords)
                || !string.IsNullOrEmpty(properties.Description) || !string.IsNullOrEmpty(properties.LastModifiedBy)
                || !string.IsNullOrEmpty(properties.Revision) || !string.IsNullOrEmpty(properties.Category)
                || !string.IsNullOrEmpty(properties.Version) || !string.IsNullOrEmpty(properties.ContentStatus)
                || !string.IsNullOrEmpty(properties.Identifier) || !string.IsNullOrEmpty(properties.Language)
                || properties.LastPrinted.HasValue || properties.Created.HasValue || properties.Modified.HasValue;
            return hasValues ? CreateCorePropertiesXml(package) : null;
        }

        internal ExcelPartRef GetMaterializedPropertiesPart(ExcelPartKind kind, bool create = false) {
            SpreadsheetDocument package = _spreadSheetDocument;
            switch (kind) {
                case ExcelPartKind.ApplicationProperties:
                    ExtendedFilePropertiesPart? application = package.ExtendedFilePropertiesPart;
                    if (create) {
                        application ??= package.AddExtendedFilePropertiesPart();
                        application.Properties ??= new DocumentFormat.OpenXml.ExtendedProperties.Properties();
                    }
                    return ExcelPartRef.FromSdk(application);
                case ExcelPartKind.CustomProperties:
                    CustomFilePropertiesPart? custom = package.CustomFilePropertiesPart;
                    if (create) {
                        custom ??= package.AddCustomFilePropertiesPart();
                        custom.Properties ??= new DocumentFormat.OpenXml.CustomProperties.Properties();
                    }
                    return ExcelPartRef.FromSdk(custom);
                default:
                    throw new ArgumentOutOfRangeException(nameof(kind));
            }
        }

        internal void DeleteMaterializedPropertiesPart(ExcelPartRef part) {
            if (part.SdkPart is OpenXmlPart sdkPart) _spreadSheetDocument.DeletePart(sdkPart);
        }

        /// <summary>Enumerates the materialized package's root relationship targets.</summary>
        internal IEnumerable<ExcelPartRef> ReadPackageRootParts() =>
            OpenXmlDocument.Parts.Select(pair => ExcelPartRef.FromSdk(pair.OpenXmlPart));

        private IEnumerable<(string Id, ExcelPartRef Part)> ReadPackageRootPartRelationships() =>
            _spreadSheetDocument.Parts.Select(pair => (pair.RelationshipId, ExcelPartRef.FromSdk(pair.OpenXmlPart)));

        private IEnumerable<(string Id, string Type, string Target, bool External)> ReadPackageRootReferenceRelationships() =>
            ExcelPartRef.ReadReferenceRelationships(_spreadSheetDocument);

        private bool HasPackageRootDataPartReferences() => _spreadSheetDocument.DataPartReferenceRelationships.Any();

        private bool HasMaterializedSignatureOrigin() => _spreadSheetDocument.DigitalSignatureOriginPart != null;

        private int CountMaterializedPackageSignatures() =>
            _spreadSheetDocument.DigitalSignatureOriginPart?.XmlSignatureParts.Count() ?? 0;

        private void RemoveMaterializedPackageSignatureOrigin() {
            if (_spreadSheetDocument.DigitalSignatureOriginPart is { } origin) _spreadSheetDocument.DeletePart(origin);
        }

        private bool HasLoadedCarriageReturnParts() => CollectLoadedCarriageReturnParts(ExcelPartRef.Workbook(this)).Count > 0;

        internal void CommitMaterializedPivotXml() => ExcelPivotParts.CommitLoadedXml(WorkbookPartRoot);

        private void FlushMaterializedPackage() => _spreadSheetDocument.Save();

        internal static bool HasPartRelationships(OpenXml.ExcelPartRef part, bool includeHyperlinks = true) =>
            part.SdkPart is OpenXmlPart sdk && (sdk.Parts.Any() || sdk.ExternalRelationships.Any()
                || includeHyperlinks && sdk.HyperlinkRelationships.Any());

        internal static bool HasMiscellaneousPartChildren(OfficeXmlNode node) =>
            node.SdkElement is OpenXmlElement element && element.ChildElements.OfType<OpenXmlMiscNode>().Any();

        internal static void WritePackagePartRoot(OpenXml.ExcelPartRef part, Stream destination) =>
            ((OpenXmlPart)part.SdkPart!).RootElement!.Save(destination);


        // The settings a deferred load opens the SDK package with; set while the SDK has not been opened.
        // The settings a deferred load opens the package with; set while the package has not been opened.
        private OfficeOpenXmlLoadSettings? _deferredLoadSettings;
        private readonly object _deferredOpenGate = new();
        // Set while one thread opens the package, so the SDK getters on other threads wait for it to finish.
        private volatile bool _deferredSdkOpening;

        /// <summary>
        /// Opens the SDK package of a deferred load over the bytes the load read, with its settings, and binds the
        /// worksheets the document has handed out. Does nothing when the package is already open.
        /// </summary>
        internal void OpenDeferredSdk(string? reason) {
            if (_deferredWorkbook == null && !_deferredSdkOpening) {
                if (_disposed && _spreadSheetDocumentValue == null) throw new ObjectDisposedException(nameof(ExcelDocument));
                return;
            }
            WithDeferredOpenGate(() => {
                OpenDeferredSdkGated(reason);
                return true;
            });
        }

        /// <summary>
        /// Runs <paramref name="action"/> under the open gate. A thread holding no document lock, or only the upgradeable
        /// one, takes the write lock first, the order every writer takes them in: replaying recorded values then never
        /// waits on a writer, or on a reader, that is itself waiting on the gate.
        /// </summary>
        private T WithDeferredOpenGate<T>(Func<T> action) {
            ReaderWriterLockSlim lck = EnsureLock();
            if (!Locking.IsNoLock && !lck.IsReadLockHeld && !lck.IsWriteLockHeld && !Monitor.IsEntered(_deferredOpenGate)) {
                return Locking.ExecuteWrite(lck, () => {
                    lock (_deferredOpenGate) return action();
                });
            }
            lock (_deferredOpenGate) return action();
        }

        private void OpenDeferredSdkGated(string? reason) {
            // One thread opens the package; others wait on the gate until its recorded changes are in the model. The
            // opening thread finds the workbook already taken when binding and replay come back through the SDK getters.
            ExcelDeferredWorkbook? deferred = _deferredWorkbook;
            if (_deferredSdkOpening) return;
            if (deferred == null) {
                if (_disposed && _spreadSheetDocumentValue == null) throw new ObjectDisposedException(nameof(ExcelDocument));
                return;
            }
            _deferredSdkOpening = true;
            try {
                OpenDeferredSdkLocked(deferred, reason);
            } finally {
                _deferredSdkOpening = false;
            }
        }

        // Set when the deferred bytes are a package OfficeIMO wrote (a new workbook, an added sheet, a theme change or an
        // owned save) rather than the file that was loaded.
        private bool _deferredPackageWrittenHere { get; set; }

        private void OpenDeferredSdkLocked(ExcelDeferredWorkbook deferred, string? reason) {
            byte[] bytes = _deferredPackageBytes!, originalBytes = bytes;
#if NETFRAMEWORK
            // .NET Framework's package API updates the ZIP in place and cannot move the blocks of a package that
            // System.IO.Compression wrote, so it gets the same package written by itself.
            if (_deferredPackageWrittenHere) bytes = RewriteWithPackageApi(bytes);
#endif
            Stream stream = OfficePackageLoadSource.CreatePackageStream(bytes, DocumentAccessMode.ReadWrite);
            SpreadsheetDocument document;
            try {
                document = _deferredReadOnly
                    ? OfficeIMO.OpenXml.Internal.OfficeOpenXmlReadOnlyPackage.OpenSpreadsheet(stream, CreateOpenSettings(_deferredLoadSettings))
                    : SpreadsheetDocument.Open(stream, true, CreateOpenSettings(_deferredLoadSettings));
            } catch {
                stream.Dispose();
                throw;
            }

            _deferredPackageBytes = null;
            _spreadSheetDocumentValue = document;
            _workBookPartValue = GetWorkbookPartOrThrow(document);
            _packageCopyOnWriteStream = stream as OfficeCopyOnWriteStream;
            _packageOnCopyOnWriteStream = _packageCopyOnWriteStream != null ? document : null;
            ExcelChartAxisIdGenerator.ReadChartRelationships(document);
            // Binding hides each sheet's workbook entry, so the changes recorded there move to the sheets that replay them.
            lock (_deferredEditsGate) {
                // Recording checks this under the same gate, so no change lands in an entry after it moves.
                _deferredWorkbook = null;
                foreach (ExcelSheet edited in _deferredEditedSheets) {
                    edited.DeferredCellsForReplay = edited.DeferredEntry?.Cells;
                    if (edited.DeferredEntry is { } entry) entry.Cells = null;
                }
            }
            // A read can open the package (the first SDK read of a workbook with recorded changes). Binding and replay
            // write to the model, which a read lock cannot be upgraded to; no writer can hold the lock meanwhile, and
            // other threads wait on the open gate, so they run without taking it.
            ReaderWriterLockSlim lck = EnsureLock();
            using (lck.IsReadLockHeld && !lck.IsWriteLockHeld && !lck.IsUpgradeableReadLockHeld ? Locking.EnterNoLockScope() : null) {
                BindDeferredSheets(deferred);
                // A new workbook keeps the save preparation the model gives one it creates, before replay buffers any value.
                if (_deferredCreated) MarkRequiresSavePreflight();
                RecordOpenedDeferredPackage(reason ?? DescribeSdkCaller(), originalBytes);
                // Values written before the package opened go through the model now, in the order they were written.
                ReplayDeferredCellEdits();
            }
        }

#if NETFRAMEWORK
        /// <summary>Copies every part and relationship of <paramref name="bytes"/> into a package System.IO.Packaging writes.</summary>
        private static byte[] RewriteWithPackageApi(byte[] bytes) {
            using var source = new MemoryStream(bytes, writable: false);
            using var target = new MemoryStream(bytes.Length + 4096);
            using (System.IO.Packaging.Package input = System.IO.Packaging.Package.Open(source, FileMode.Open, FileAccess.Read))
            using (System.IO.Packaging.Package output = System.IO.Packaging.Package.Open(target, FileMode.Create, FileAccess.ReadWrite)) {
                foreach (System.IO.Packaging.PackagePart part in input.GetParts()) {
                    // Relationship parts come back with the parts they belong to and are rebuilt from their relationships.
                    if (System.IO.Packaging.PackUriHelper.IsRelationshipPartUri(part.Uri)) continue;
                    System.IO.Packaging.PackagePart copy = output.CreatePart(part.Uri, part.ContentType, System.IO.Packaging.CompressionOption.Normal);
                    using (Stream from = part.GetStream(FileMode.Open, FileAccess.Read))
                    using (Stream to = copy.GetStream(FileMode.Create, FileAccess.Write)) {
                        from.CopyTo(to);
                    }
                    foreach (System.IO.Packaging.PackageRelationship relationship in part.GetRelationships()) {
                        copy.CreateRelationship(relationship.TargetUri, relationship.TargetMode, relationship.RelationshipType, relationship.Id);
                    }
                }
                foreach (System.IO.Packaging.PackageRelationship relationship in input.GetRelationships()) {
                    output.CreateRelationship(relationship.TargetUri, relationship.TargetMode, relationship.RelationshipType, relationship.Id);
                }
            }
            return target.ToArray();
        }
#endif

        /// <summary>Binds each handed-out sheet to its SDK element and part, and rebuilds the sheet cache around them.</summary>
        private void BindDeferredSheets(ExcelDeferredWorkbook deferred) {
            List<OfficeXmlNode> elements = ReadSheetElements();
            var byRelationship = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
            foreach (OfficeXmlNode element in elements) {
                if (ReadSheetRelationshipId(element) is { } id && !byRelationship.ContainsKey(id)) byRelationship[id] = element;
            }

            lock (_sheetWrapperCacheLock) {
                for (int index = _sheetWrappers.Count - 1; index >= 0; index--) {
                    if (!_sheetWrappers[index].TryGetTarget(out ExcelSheet? wrapper)) {
                        _sheetWrappers.RemoveAt(index);
                        continue;
                    }
                    ExcelDeferredSheet? entry = wrapper.DeferredEntry;
                    if (entry == null || !byRelationship.TryGetValue(entry.RelationshipId, out OfficeXmlNode element)) continue;
                    if (_workBookPartValue.GetPartById(entry.RelationshipId) is WorksheetPart part) {
                        wrapper.BindToSdk(_spreadSheetDocumentValue, (Sheet)element.SdkElement!, part);
                        if (_deferredCreated) wrapper.MarkAsNewWorksheet();
                    }
                }
            }

            lock (_sheetCacheRebuildGate) {
                UpdateSheetIdCache(elements);
                _cachedSheetElements = elements.ConvertAll(element => new CachedSheetElement(element));
                if (_cachedSheets != null) {
                    // The cached wrappers are the ones callers hold; they stay the document's sheets.
                    _cachedSheets = _cachedSheets.Where(sheet => sheet.DeferredEntry == null).ToList();
                    if (_cachedSheets.Count != elements.Count(IsWorksheetElement)) _sheetCacheDirty = true;
                }
            }
            _ = deferred;
        }

        private bool IsWorksheetElement(OfficeXmlNode sheet) =>
            ReadSheetRelationshipId(sheet) is { } id && _workBookPartValue.GetPartById(id) is WorksheetPart;

        // Settings beyond the defaults change how the SDK reads parts, so those loads open it right away.
        private static bool IsPlainOpenSettings(OpenSettings settings) =>
            settings.MaxCharactersInPart == 0
            && settings.MarkupCompatibilityProcessSettings.ProcessMode == MarkupCompatibilityProcessMode.NoProcess;
    }

    internal static class ExcelDocumentTypeExtensions {
        internal static SpreadsheetDocumentType ToOpenXml(this ExcelDocumentType documentType) =>
            documentType switch {
                ExcelDocumentType.Workbook => SpreadsheetDocumentType.Workbook,
                ExcelDocumentType.Template => SpreadsheetDocumentType.Template,
                ExcelDocumentType.MacroEnabledWorkbook => SpreadsheetDocumentType.MacroEnabledWorkbook,
                ExcelDocumentType.MacroEnabledTemplate => SpreadsheetDocumentType.MacroEnabledTemplate,
                ExcelDocumentType.AddIn => SpreadsheetDocumentType.AddIn,
                _ => throw new ArgumentOutOfRangeException(nameof(documentType), documentType, "Unsupported Excel document type.")
            };
    }
}
