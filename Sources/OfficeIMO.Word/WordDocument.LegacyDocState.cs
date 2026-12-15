using OfficeIMO.Word.Legacy;
using OfficeIMO.Word.LegacyDoc.Model;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        private DocImportDiagnostic[] _legacyDocImportDiagnostics = Array.Empty<DocImportDiagnostic>();
        private DocUnsupportedFeature[] _legacyDocUnsupportedFeatures = Array.Empty<DocUnsupportedFeature>();
        private DocPreservedFeature[] _legacyDocPreservedFeatures = Array.Empty<DocPreservedFeature>();
        private DocCompoundFeature[] _legacyDocCompoundFeatures = Array.Empty<DocCompoundFeature>();
        private OfficeCompoundFile? _legacyDocSourceCompoundFile;
        private string? _legacyDocSourcePath;
        private byte[]? _openXmlOriginalPackageBytes;

        /// <summary>
        /// Gets the detected physical format of the document source.
        /// </summary>
        public WordFileFormat SourceFormat { get; private set; } = WordFileFormat.Docx;

        /// <summary>Gets the concrete source format, including modern template and macro variants.</summary>
        public OfficeFormatDescriptor SourceFormatDescriptor => SourceFormat switch {
            WordFileFormat.Doc => WordFormatCatalog.GetDescriptor(SourceFormat, _legacyDocSourcePath),
            WordFileFormat.FlatOpc or WordFileFormat.WordMl2003 => GetXmlSourceFormatDescriptor(),
            _ when (_ownedModel ?? DisposedReadModel) is { } model => WordFormatCatalog.GetOpenXmlDescriptor(model.Package.GetContentType(model.MainPartName))!,
            _ => throw new ObjectDisposedException(nameof(WordDocument))
        };

        /// <summary>Gets the original binary or standalone XML source path, or the current Open XML file association.</summary>
        public string? SourcePath => SourceFormat switch {
            WordFileFormat.Doc => _legacyDocSourcePath,
            WordFileFormat.FlatOpc or WordFileFormat.WordMl2003 => _xmlSourcePath,
            _ => string.IsNullOrWhiteSpace(FilePath) ? null : FilePath
        };

        /// <summary>
        /// Gets diagnostics produced while importing the legacy `.doc` document.
        /// </summary>
        public IReadOnlyList<DocImportDiagnostic> LegacyDocImportDiagnostics => _legacyDocImportDiagnostics;

        /// <summary>
        /// Gets unsupported or preserve-only features discovered while importing the legacy `.doc` document.
        /// </summary>
        public IReadOnlyList<DocUnsupportedFeature> LegacyDocUnsupportedFeatures => _legacyDocUnsupportedFeatures;

        /// <summary>
        /// Gets preserve-only non-compound feature metadata discovered while importing the legacy `.doc` document.
        /// </summary>
        public IReadOnlyList<DocPreservedFeature> LegacyDocPreservedFeatures => _legacyDocPreservedFeatures;

        /// <summary>
        /// Gets preserve-only compound storage discovered while importing the legacy `.doc` document.
        /// </summary>
        public IReadOnlyList<DocCompoundFeature> LegacyDocCompoundFeatures => _legacyDocCompoundFeatures;

        /// <summary>Tries to read an original source retained by a compatibility conversion.</summary>
        public bool TryGetCompatibilitySourcePayload(
            out OfficeCompatibilitySourcePayload? payload,
            out string? error) {
            if (SourceFormat == WordFileFormat.Doc) {
                return OfficeCompatibilitySourceCarrier.TryRead(
                    _legacyDocSourceCompoundFile,
                    out payload,
                    out error);
            }

            if (_openXmlOriginalPackageBytes != null) {
                return OfficeCompatibilitySourceCarrier.TryReadPackage(
                    _openXmlOriginalPackageBytes,
                    out payload,
                    out error);
            }

            payload = null;
            error = null;
            return false;
        }

        internal bool IsWord69Source { get; private set; }

        internal OfficeCompoundFile? LegacyDocSourceCompoundFile => _legacyDocSourceCompoundFile;

        internal void MarkLoadedFromLegacyDoc(string? sourcePath, LegacyDocDocument document, bool attachSourcePathForSave = false) {
            SourceFormat = WordFileFormat.Doc;
            IsWord69Source = document.IsWord69;
            _legacyDocSourcePath = IsWord69Source && sourcePath != null ? Path.GetFullPath(sourcePath) : sourcePath;
            _legacyDocImportDiagnostics = document.Diagnostics.ToArray();
            _legacyDocPreservedFeatures = document.PreservedFeatures.ToArray();
            _legacyDocCompoundFeatures = document.CompoundFeatures.ToArray();
            _legacyDocUnsupportedFeatures = document.UnsupportedFeatures.ToArray();
            _legacyDocSourceCompoundFile = document.SourceCompoundFile;
            _openXmlOriginalPackageBytes = null;
            FilePath = attachSourcePathForSave && !IsWord69Source && sourcePath != null
                ? sourcePath
                : null;
        }

        private bool HasLossyLegacyDocImportState() {
            return _legacyDocUnsupportedFeatures.Length > 0
                || _legacyDocPreservedFeatures.Length > 0
                || _legacyDocCompoundFeatures.Length > 0;
        }

        /// <summary>Reports content of the imported legacy DOC that this document doesn't hold, which no save can write.</summary>
        private void ReportLegacyDocLoss() {
            if (SourceFormat == WordFileFormat.Doc && HasLossyLegacyDocImportState())
                _saveReport.Add(CreateLoadReport("Word", TimeSpan.Zero).Diagnostics.Where(static finding => finding.LossKind != OfficeConversionLossKind.None));
        }

        private bool RefusesLegacyDocImportLoss(WordSaveOptions? options) =>
            SourceFormat == WordFileFormat.Doc && HasLossyLegacyDocImportState() && options?.AcceptsLoss != true;

        private string LegacyDocSourceDescription => string.IsNullOrWhiteSpace(_legacyDocSourcePath)
            ? "a legacy binary DOC source"
            : $"legacy binary DOC source '{_legacyDocSourcePath}'";

        /// <summary>The DOC writer's refusal, with the losses of the DOC import listed beside it.</summary>
        private OfficeConversionException RefuseLegacyDocWriteWithImportLoss(OfficeConversionException writerRefusal) {
            ReportLegacyDocLoss();
            _saveReport.Add(writerRefusal.Report.Diagnostics);
            return _saveReport.Refused(writerRefusal.Message
                + $" This document was also loaded from {LegacyDocSourceDescription} with unsupported or preserve-only content; the report lists those losses too.",
                writerRefusal.InnerException ?? writerRefusal);
        }

        private void RefuseLegacyDocImportLoss(int writerLosses) {
            string source = LegacyDocSourceDescription;
            ReportLegacyDocLoss();
            string writer = writerLosses == 0 ? string.Empty
                : $" The binary DOC format also can't hold {writerLosses} kind(s) of content in it; the report lists them.";
            throw _saveReport.Refused($"Saving is blocked because this document was loaded from {source} with unsupported or preserve-only content.{writer} Review the load report, LegacyDocUnsupportedFeatures, LegacyDocPreservedFeatures, and LegacyDocCompoundFeatures. Set WordSaveOptions.LossPolicy to Report only when that loss is intentional.");
        }
    }
}
