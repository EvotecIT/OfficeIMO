using OfficeIMO.Core.Internal;
using OfficeIMO.Word.LegacyDoc.Model;

namespace OfficeIMO.Word.LegacyDoc.Write {
    internal static partial class LegacyDocWriter {
        internal static byte[] WriteDocument(WordDocument document, WordSaveOptions? options = null,
            bool isTemplate = false) => WriteDocument(document, out _, options, isTemplate);

        /// <summary>
        /// Encodes the document as binary DOC. Without <paramref name="omitUnsupported"/>, content the writer can't
        /// encode throws <see cref="NotSupportedException"/>. With it, the save follows the loss contract: every such
        /// element is found and listed, the default policy refuses with <see cref="OfficeConversionException"/>, and
        /// <see cref="OfficeLossPolicy.Report"/> writes the document without them. Format limits refuse either way.
        /// </summary>
        internal static byte[] WriteDocument(WordDocument document, out OfficeConversionReport report,
            WordSaveOptions? options = null, bool isTemplate = false, bool omitUnsupported = false) {
            ArgumentNullException.ThrowIfNull(document);
            var timer = System.Diagnostics.Stopwatch.StartNew();
            byte[] bytes;
            int sectionCount;
            IReadOnlyCollection<OfficeDiagnostic> approximations;
            IReadOnlyList<OfficeDiagnostic> omitted = Array.Empty<OfficeDiagnostic>();
            try {
                using var palette = new LegacyDocPaletteProjection();
                bytes = WriteDocumentCore(document, options, isTemplate, copy: null, out sectionCount);
                approximations = palette.Diagnostics;
            } catch (NotSupportedException exception) when (omitUnsupported && !OfficeBinaryWriteRefusal.IsUnwritable(exception)) {
                var omissions = new LegacyDocWriteOmissions();
                bytes = omissions.Write(document, options, isTemplate, out sectionCount, out approximations);
                omitted = omissions.Findings;
            }

            report = new OfficeConversionReport(document.FilePath ?? "Word", "Doc", itemsWritten: sectionCount,
                elapsed: timer.Elapsed, diagnostics: omitted.Concat(approximations));
            if (options?.AcceptsLoss == true) return bytes;
            if (omitted.Count > 0) throw new OfficeConversionException(DescribeRefusal(omitted), report);
            report.ThrowIfLoss();
            return bytes;
        }

        private static string DescribeRefusal(IReadOnlyList<OfficeDiagnostic> omitted) =>
            $"The binary DOC format can't hold {omitted.Count} kind(s) of content in this document, so nothing was saved. "
            + "Set LossPolicy to Report to save without it. "
            + string.Join(" ", omitted.Select(finding => finding.Message));

        private static byte[] WriteDocumentCore(
            WordDocument document,
            WordSaveOptions? options,
            bool isTemplate,
            LegacyDocSourcePackage? copy,
            out int sectionCount) {
            ArgumentNullException.ThrowIfNull(document);

            if (document.IsWord69Source) {
                throw OfficeBinaryWriteRefusal.Unwritable("Word 6/95 sources support migration to DOCX. Saving them as binary DOC is unavailable.");
            }

            ThrowIfUnsupportedLegacyDocImportState(document, options);

            using LegacyDocSourcePackage? opened = copy == null ? document.OpenLegacyDocSource() : null;
            LegacyDocSourcePackage source = copy ?? opened!;
            LegacyDocSourcePackage? previousSource = t_writingSource;
            t_writingSource = source;
            try {
                sectionCount = LegacyDocWordHelpers.GetDocumentSectionProperties(source).Count;
                return WriteDocumentBody(document, source, options, isTemplate);
            } finally {
                t_writingSource = previousSource;
            }
        }

        private static byte[] WriteDocumentBody(WordDocument document, LegacyDocSourcePackage source, WordSaveOptions? options, bool isTemplate) {
            LegacyDocWritableBody body = BuildBody(document, source);
            byte[] wordDocumentStream = PadToRegularOleStream(CreateWordDocumentStream(body, isTemplate));
            byte[] tableStream = PadToRegularOleStream(CreateTableStream(body));
            IReadOnlyList<OfficeCompoundStream> propertyStreams = LegacyDocPropertySetWriter.CreateDocumentPropertyStreams(document, source);
            var streams = new List<OfficeCompoundStream>(propertyStreams.Count + 2) {
                new OfficeCompoundStream("WordDocument", wordDocumentStream),
                new OfficeCompoundStream("1Table", tableStream)
            };
            if (body.HasPictures) {
                streams.Add(new OfficeCompoundStream("Data", body.PictureData));
            }
            foreach (OfficeCompoundStream propertyStream in propertyStreams) {
                streams.Add(new OfficeCompoundStream(propertyStream.Name, PadToRegularOleStream(propertyStream.Bytes)));
            }

            OfficeCompoundFile? sourceCompoundFile = document.LegacyDocSourceCompoundFile;
            if (sourceCompoundFile == null) {
                return OfficeCompoundFileWriter.Write(streams);
            }

            return OfficeCompoundFileWriter.Rewrite(
                sourceCompoundFile,
                streams.ToDictionary(stream => stream.Name, stream => stream.Bytes, StringComparer.OrdinalIgnoreCase),
                options?.SignatureMutationPolicy == OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures
                    ? GetSignatureEntryPaths(sourceCompoundFile)
                    : null);
        }

        private static string[] GetSignatureEntryPaths(OfficeCompoundFile sourceCompoundFile) =>
            sourceCompoundFile.Entries
                .Where(entry => entry.Name.Equals("_signatures", StringComparison.OrdinalIgnoreCase)
                    || entry.Name.Equals("_xmlsignatures", StringComparison.OrdinalIgnoreCase))
                .Select(entry => entry.Path)
                .ToArray();

    }
}
