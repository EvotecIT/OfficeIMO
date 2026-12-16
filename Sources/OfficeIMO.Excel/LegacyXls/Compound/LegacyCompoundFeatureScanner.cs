using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel.LegacyXls.Compound {
    internal static class LegacyCompoundFeatureScanner {
        private const string DigitalSignatureCode = "xls-compound-feature-digital-signature-diagnosed";

        internal static void AddPreserveOnlyFeatures(
            OfficeCompoundFile compoundFile,
            LegacyXlsWorkbook workbook,
            LegacyXlsImportOptions options) {
            if (TryGetVbaProjectEntries(
                compoundFile,
                out IReadOnlyList<string> entries,
                out IReadOnlyDictionary<string, XlsCompoundFeatureEntryRole> entryRoles,
                out IReadOnlyDictionary<string, long> entrySizes,
                out IReadOnlyDictionary<string, XlsCompoundFeatureEntryObjectType> entryObjectTypes,
                out IReadOnlyDictionary<string, XlsCompoundFeatureEntryContentKind> entryContentKinds,
                out string description)) {
                workbook.MutableCompoundFeatureRecords.Add(new XlsCompoundFeatureRecord(
                    XlsCompoundFeatureRecordKind.VbaProject,
                    entries,
                    entryRoles,
                    entrySizes,
                    entryObjectTypes,
                    entryContentKinds));
            }

            if (TryGetOleObjectEntries(
                compoundFile,
                out entries,
                out entryRoles,
                out entrySizes,
                out entryObjectTypes,
                out entryContentKinds,
                out description)) {
                workbook.MutableCompoundFeatureRecords.Add(new XlsCompoundFeatureRecord(
                    XlsCompoundFeatureRecordKind.OleObject,
                    entries,
                    entryRoles,
                    entrySizes,
                    entryObjectTypes,
                    entryContentKinds));
            }

            if (TryGetDigitalSignatureEntries(
                compoundFile,
                out entries,
                out entryRoles,
                out entrySizes,
                out entryObjectTypes,
                out entryContentKinds,
                out description)) {
                workbook.MutableCompoundFeatureRecords.Add(new XlsCompoundFeatureRecord(
                    XlsCompoundFeatureRecordKind.DigitalSignature,
                    entries,
                    entryRoles,
                    entrySizes,
                    entryObjectTypes,
                    entryContentKinds));
                AddFeature(workbook, options, new XlsUnsupportedFeature(
                    XlsUnsupportedFeatureKind.DigitalSignature,
                    DigitalSignatureCode,
                    description,
                    detailCode: "Compound:DigitalSignature"));
            }
        }

        private static void AddFeature(
            LegacyXlsWorkbook workbook,
            LegacyXlsImportOptions options,
            XlsUnsupportedFeature feature) {
            workbook.MutableUnsupportedFeatures.Add(feature);
            if (options.ReportUnsupportedContent) {
                workbook.MutableDiagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Information,
                    feature.Code,
                    feature.Description,
                    detailCode: feature.DetailCode));
            }
        }

        private static bool TryGetVbaProjectEntries(
            OfficeCompoundFile compoundFile,
            out IReadOnlyList<string> entries,
            out IReadOnlyDictionary<string, XlsCompoundFeatureEntryRole> entryRoles,
            out IReadOnlyDictionary<string, long> entrySizes,
            out IReadOnlyDictionary<string, XlsCompoundFeatureEntryObjectType> entryObjectTypes,
            out IReadOnlyDictionary<string, XlsCompoundFeatureEntryContentKind> entryContentKinds,
            out string description) {
            OfficeCompoundFileEntry[] matchingCompoundEntries = compoundFile.Entries
                .Where(IsVbaProjectEntry)
                .ToArray();
            Dictionary<string, XlsCompoundFeatureEntryRole> matchingEntries = matchingCompoundEntries
                .Select(entry => new KeyValuePair<string, XlsCompoundFeatureEntryRole>(
                    GetEntryKey(entry),
                    ClassifyVbaProjectEntry(entry)))
                .GroupBy(entry => entry.Key, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => group.First().Value, StringComparer.OrdinalIgnoreCase);
            List<string> orderedEntries = matchingEntries.Keys
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(entry => entry, StringComparer.OrdinalIgnoreCase)
                .ToList();
            if (orderedEntries.Count == 0) {
                entries = Array.Empty<string>();
                entryRoles = new Dictionary<string, XlsCompoundFeatureEntryRole>(StringComparer.OrdinalIgnoreCase);
                entrySizes = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
                entryObjectTypes = new Dictionary<string, XlsCompoundFeatureEntryObjectType>(StringComparer.OrdinalIgnoreCase);
                entryContentKinds = new Dictionary<string, XlsCompoundFeatureEntryContentKind>(StringComparer.OrdinalIgnoreCase);
                description = string.Empty;
                return false;
            }

            description = "The compound XLS container contains VBA project storage. Macro projects are preserve-only; OfficeIMO.Excel does not import, edit, or execute VBA code. Entries: "
                + string.Join("; ", orderedEntries.Take(8))
                + (orderedEntries.Count > 8 ? $"; +{orderedEntries.Count - 8} more" : string.Empty);
            entries = orderedEntries;
            entryRoles = matchingEntries;
            entrySizes = BuildEntrySizes(matchingCompoundEntries);
            entryObjectTypes = BuildEntryObjectTypes(matchingCompoundEntries);
            entryContentKinds = BuildEntryContentKinds(compoundFile, matchingCompoundEntries, matchingEntries);
            return true;
        }

        private static bool TryGetOleObjectEntries(
            OfficeCompoundFile compoundFile,
            out IReadOnlyList<string> entries,
            out IReadOnlyDictionary<string, XlsCompoundFeatureEntryRole> entryRoles,
            out IReadOnlyDictionary<string, long> entrySizes,
            out IReadOnlyDictionary<string, XlsCompoundFeatureEntryObjectType> entryObjectTypes,
            out IReadOnlyDictionary<string, XlsCompoundFeatureEntryContentKind> entryContentKinds,
            out string description) {
            OfficeCompoundFileEntry[] matchingCompoundEntries = compoundFile.Entries
                .Where(IsOleObjectEntry)
                .ToArray();
            Dictionary<string, XlsCompoundFeatureEntryRole> matchingEntries = matchingCompoundEntries
                .Select(entry => new KeyValuePair<string, XlsCompoundFeatureEntryRole>(
                    GetEntryKey(entry),
                    ClassifyOleObjectEntry(entry)))
                .GroupBy(entry => entry.Key, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => group.First().Value, StringComparer.OrdinalIgnoreCase);
            List<string> orderedEntries = matchingEntries.Keys
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(entry => entry, StringComparer.OrdinalIgnoreCase)
                .ToList();
            if (orderedEntries.Count == 0) {
                entries = Array.Empty<string>();
                entryRoles = new Dictionary<string, XlsCompoundFeatureEntryRole>(StringComparer.OrdinalIgnoreCase);
                entrySizes = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
                entryObjectTypes = new Dictionary<string, XlsCompoundFeatureEntryObjectType>(StringComparer.OrdinalIgnoreCase);
                entryContentKinds = new Dictionary<string, XlsCompoundFeatureEntryContentKind>(StringComparer.OrdinalIgnoreCase);
                description = string.Empty;
                return false;
            }

            description = "The compound XLS container contains embedded OLE object storage. Embedded objects are preserve-only; OfficeIMO.Excel does not import, edit, or execute embedded OLE content. Entries: "
                + string.Join("; ", orderedEntries.Take(8))
                + (orderedEntries.Count > 8 ? $"; +{orderedEntries.Count - 8} more" : string.Empty);
            entries = orderedEntries;
            entryRoles = matchingEntries;
            entrySizes = BuildEntrySizes(matchingCompoundEntries);
            entryObjectTypes = BuildEntryObjectTypes(matchingCompoundEntries);
            entryContentKinds = BuildEntryContentKinds(compoundFile, matchingCompoundEntries, matchingEntries);
            return true;
        }

        private static bool TryGetDigitalSignatureEntries(
            OfficeCompoundFile compoundFile,
            out IReadOnlyList<string> entries,
            out IReadOnlyDictionary<string, XlsCompoundFeatureEntryRole> entryRoles,
            out IReadOnlyDictionary<string, long> entrySizes,
            out IReadOnlyDictionary<string, XlsCompoundFeatureEntryObjectType> entryObjectTypes,
            out IReadOnlyDictionary<string, XlsCompoundFeatureEntryContentKind> entryContentKinds,
            out string description) {
            OfficeCompoundFileEntry[] matchingCompoundEntries = compoundFile.Entries
                .Where(IsDigitalSignatureEntry)
                .ToArray();
            Dictionary<string, XlsCompoundFeatureEntryRole> matchingEntries = matchingCompoundEntries
                .Select(entry => new KeyValuePair<string, XlsCompoundFeatureEntryRole>(
                    GetEntryKey(entry),
                    ClassifyDigitalSignatureEntry(entry)))
                .GroupBy(entry => entry.Key, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => group.First().Value, StringComparer.OrdinalIgnoreCase);
            List<string> orderedEntries = matchingEntries.Keys
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(entry => entry, StringComparer.OrdinalIgnoreCase)
                .ToList();
            if (orderedEntries.Count == 0) {
                entries = Array.Empty<string>();
                entryRoles = new Dictionary<string, XlsCompoundFeatureEntryRole>(StringComparer.OrdinalIgnoreCase);
                entrySizes = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
                entryObjectTypes = new Dictionary<string, XlsCompoundFeatureEntryObjectType>(StringComparer.OrdinalIgnoreCase);
                entryContentKinds = new Dictionary<string, XlsCompoundFeatureEntryContentKind>(StringComparer.OrdinalIgnoreCase);
                description = string.Empty;
                return false;
            }

            description = "The compound XLS container contains digital signature storage or streams. Legacy XLS signatures are diagnosed before conversion; OfficeIMO.Excel does not validate or preserve XLS digital signatures in converted .xlsx output. Entries: "
                + string.Join("; ", orderedEntries.Take(8))
                + (orderedEntries.Count > 8 ? $"; +{orderedEntries.Count - 8} more" : string.Empty);
            entries = orderedEntries;
            entryRoles = matchingEntries;
            entrySizes = BuildEntrySizes(matchingCompoundEntries);
            entryObjectTypes = BuildEntryObjectTypes(matchingCompoundEntries);
            entryContentKinds = BuildEntryContentKinds(compoundFile, matchingCompoundEntries, matchingEntries);
            return true;
        }

        private static IReadOnlyDictionary<string, long> BuildEntrySizes(IEnumerable<OfficeCompoundFileEntry> entries) {
            return entries
                .GroupBy(GetEntryKey, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => group.First().Size, StringComparer.OrdinalIgnoreCase);
        }

        private static IReadOnlyDictionary<string, XlsCompoundFeatureEntryObjectType> BuildEntryObjectTypes(IEnumerable<OfficeCompoundFileEntry> entries) {
            return entries
                .GroupBy(GetEntryKey, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => ToModelObjectType(group.First().ObjectType), StringComparer.OrdinalIgnoreCase);
        }

        private static IReadOnlyDictionary<string, XlsCompoundFeatureEntryContentKind> BuildEntryContentKinds(
            OfficeCompoundFile compoundFile,
            IEnumerable<OfficeCompoundFileEntry> entries,
            IReadOnlyDictionary<string, XlsCompoundFeatureEntryRole> entryRoles) {
            return entries
                .GroupBy(GetEntryKey, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(
                    group => group.Key,
                    group => {
                        OfficeCompoundFileEntry entry = group.First();
                        XlsCompoundFeatureEntryRole role = entryRoles.TryGetValue(group.Key, out XlsCompoundFeatureEntryRole value)
                            ? value
                            : XlsCompoundFeatureEntryRole.Unknown;
                        return ClassifyEntryContentKind(compoundFile, entry, role);
                    },
                    StringComparer.OrdinalIgnoreCase);
        }

        private static string GetEntryKey(OfficeCompoundFileEntry entry) {
            return string.IsNullOrWhiteSpace(entry.Path) ? entry.Name : entry.Path;
        }

        private static XlsCompoundFeatureEntryObjectType ToModelObjectType(byte objectType) {
            return objectType switch {
                1 => XlsCompoundFeatureEntryObjectType.Storage,
                2 => XlsCompoundFeatureEntryObjectType.Stream,
                5 => XlsCompoundFeatureEntryObjectType.RootStorage,
                _ => XlsCompoundFeatureEntryObjectType.Unknown
            };
        }

        private static XlsCompoundFeatureEntryContentKind ClassifyEntryContentKind(
            OfficeCompoundFile compoundFile,
            OfficeCompoundFileEntry entry,
            XlsCompoundFeatureEntryRole role) {
            if (entry.IsStorage) {
                return XlsCompoundFeatureEntryContentKind.Storage;
            }

            if (role == XlsCompoundFeatureEntryRole.VbaProjectStream) {
                return XlsCompoundFeatureEntryContentKind.VbaProjectMetadataStream;
            }

            if (role == XlsCompoundFeatureEntryRole.OleNativeStream
                || role == XlsCompoundFeatureEntryRole.OleStream) {
                return XlsCompoundFeatureEntryContentKind.OlePayloadStream;
            }

            if (role == XlsCompoundFeatureEntryRole.DigitalSignatureStream
                || role == XlsCompoundFeatureEntryRole.XmlDigitalSignatureStream) {
                return XlsCompoundFeatureEntryContentKind.DigitalSignatureStream;
            }

            if (!entry.IsStream || !TryGetStreamBytes(compoundFile, entry, out byte[] bytes)) {
                return XlsCompoundFeatureEntryContentKind.Unknown;
            }

            if (bytes.Length == 0) {
                return XlsCompoundFeatureEntryContentKind.EmptyStream;
            }

            if (role == XlsCompoundFeatureEntryRole.VbaDirStream
                || role == XlsCompoundFeatureEntryRole.VbaModuleStream) {
                return bytes[0] == 0x01
                    ? XlsCompoundFeatureEntryContentKind.VbaCompressedContainer
                    : XlsCompoundFeatureEntryContentKind.BinaryStream;
            }

            return XlsCompoundFeatureEntryContentKind.BinaryStream;
        }

        private static bool TryGetStreamBytes(OfficeCompoundFile compoundFile, OfficeCompoundFileEntry entry, out byte[] bytes) {
            if (compoundFile.Streams.TryGetValue(entry.Path, out byte[]? streamBytes) && streamBytes != null) {
                bytes = streamBytes;
                return true;
            }

            if (compoundFile.Streams.TryGetValue(entry.Name, out streamBytes) && streamBytes != null) {
                bytes = streamBytes;
                return true;
            }

            string key = GetEntryKey(entry);
            if (compoundFile.Streams.TryGetValue(key, out streamBytes) && streamBytes != null) {
                bytes = streamBytes;
                return true;
            }

            bytes = Array.Empty<byte>();
            return false;
        }

        private static bool IsVbaProjectEntry(OfficeCompoundFileEntry entry) {
            if (entry.Name.Equals("_VBA_PROJECT_CUR", StringComparison.OrdinalIgnoreCase)
                || entry.Name.Equals("_VBA_PROJECT", StringComparison.OrdinalIgnoreCase)) {
                return true;
            }

            return entry.Path.IndexOf("/_VBA_PROJECT_CUR/", StringComparison.OrdinalIgnoreCase) >= 0
                || entry.Path.EndsWith("/_VBA_PROJECT_CUR", StringComparison.OrdinalIgnoreCase)
                || entry.Path.IndexOf("/VBA/", StringComparison.OrdinalIgnoreCase) >= 0
                || entry.Path.EndsWith("/VBA", StringComparison.OrdinalIgnoreCase);
        }

        private static XlsCompoundFeatureEntryRole ClassifyVbaProjectEntry(OfficeCompoundFileEntry entry) {
            if (entry.Name.Equals("_VBA_PROJECT_CUR", StringComparison.OrdinalIgnoreCase)) {
                return XlsCompoundFeatureEntryRole.VbaProjectStorage;
            }

            if (entry.Path.EndsWith("/VBA", StringComparison.OrdinalIgnoreCase)
                || entry.Name.Equals("VBA", StringComparison.OrdinalIgnoreCase)) {
                return XlsCompoundFeatureEntryRole.VbaStorage;
            }

            if (entry.Name.Equals("dir", StringComparison.OrdinalIgnoreCase)
                && entry.Path.IndexOf("/VBA/", StringComparison.OrdinalIgnoreCase) >= 0) {
                return XlsCompoundFeatureEntryRole.VbaDirStream;
            }

            if (entry.Name.Equals("_VBA_PROJECT", StringComparison.OrdinalIgnoreCase)) {
                return XlsCompoundFeatureEntryRole.VbaProjectStream;
            }

            if (entry.Path.IndexOf("/VBA/", StringComparison.OrdinalIgnoreCase) >= 0) {
                return XlsCompoundFeatureEntryRole.VbaModuleStream;
            }

            return XlsCompoundFeatureEntryRole.Unknown;
        }

        private static bool IsOleObjectEntry(OfficeCompoundFileEntry entry) {
            return entry.Name.Equals("ObjectPool", StringComparison.OrdinalIgnoreCase)
                || entry.Name.Equals("Ole", StringComparison.OrdinalIgnoreCase)
                || entry.Name.Equals("\u0001Ole", StringComparison.OrdinalIgnoreCase)
                || entry.Name.Equals("Ole10Native", StringComparison.OrdinalIgnoreCase)
                || entry.Path.IndexOf("/ObjectPool/", StringComparison.OrdinalIgnoreCase) >= 0
                || entry.Path.EndsWith("/ObjectPool", StringComparison.OrdinalIgnoreCase)
                || entry.Path.IndexOf("/Ole10Native", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static XlsCompoundFeatureEntryRole ClassifyOleObjectEntry(OfficeCompoundFileEntry entry) {
            if (entry.Name.Equals("ObjectPool", StringComparison.OrdinalIgnoreCase)
                || entry.Path.EndsWith("/ObjectPool", StringComparison.OrdinalIgnoreCase)) {
                return XlsCompoundFeatureEntryRole.OleObjectPoolStorage;
            }

            if (entry.Name.Equals("Ole10Native", StringComparison.OrdinalIgnoreCase)
                || entry.Path.IndexOf("/Ole10Native", StringComparison.OrdinalIgnoreCase) >= 0) {
                return XlsCompoundFeatureEntryRole.OleNativeStream;
            }

            if (entry.Name.Equals("Ole", StringComparison.OrdinalIgnoreCase)
                || entry.Name.Equals("\u0001Ole", StringComparison.OrdinalIgnoreCase)) {
                return XlsCompoundFeatureEntryRole.OleStream;
            }

            if (entry.Path.IndexOf("/ObjectPool/", StringComparison.OrdinalIgnoreCase) >= 0) {
                return XlsCompoundFeatureEntryRole.OleObjectStorage;
            }

            return XlsCompoundFeatureEntryRole.Unknown;
        }

        private static bool IsDigitalSignatureEntry(OfficeCompoundFileEntry entry) {
            return entry.Name.Equals("_signatures", StringComparison.OrdinalIgnoreCase)
                || entry.Name.Equals("_xmlsignatures", StringComparison.OrdinalIgnoreCase)
                || entry.Path.IndexOf("/_xmlsignatures/", StringComparison.OrdinalIgnoreCase) >= 0
                || entry.Path.EndsWith("/_xmlsignatures", StringComparison.OrdinalIgnoreCase);
        }

        private static XlsCompoundFeatureEntryRole ClassifyDigitalSignatureEntry(OfficeCompoundFileEntry entry) {
            if (entry.Name.Equals("_signatures", StringComparison.OrdinalIgnoreCase)) {
                return entry.IsStorage
                    ? XlsCompoundFeatureEntryRole.DigitalSignatureStorage
                    : XlsCompoundFeatureEntryRole.DigitalSignatureStream;
            }

            if (entry.Name.Equals("_xmlsignatures", StringComparison.OrdinalIgnoreCase)
                || entry.Path.EndsWith("/_xmlsignatures", StringComparison.OrdinalIgnoreCase)) {
                return XlsCompoundFeatureEntryRole.XmlDigitalSignatureStorage;
            }

            if (entry.Path.IndexOf("/_xmlsignatures/", StringComparison.OrdinalIgnoreCase) >= 0) {
                return XlsCompoundFeatureEntryRole.XmlDigitalSignatureStream;
            }

            return XlsCompoundFeatureEntryRole.Unknown;
        }
    }
}
