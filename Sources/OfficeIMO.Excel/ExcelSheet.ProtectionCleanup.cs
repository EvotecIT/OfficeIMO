using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal void CleanupProtectionArtifacts() {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode worksheet = WorksheetMetadataRoot;

            var protections = worksheet.Children(spreadsheet, "sheetProtection").ToList();
            OfficeXmlNode primaryProtection = protections.FirstOrDefault();
            if (primaryProtection.Exists) {
                foreach (var duplicateProtection in protections.Skip(1)) {
                    duplicateProtection.Remove();
                }

                primaryProtection.SetBooleanAttribute("sheet", true);
            }

            var protectedRanges = worksheet.Child(spreadsheet, "protectedRanges");
            if (protectedRanges.IsNone) {
                return;
            }

            if (primaryProtection.IsNone) {
                protectedRanges.Remove();
                return;
            }

            var seenNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var protectedRange in protectedRanges.Children(spreadsheet, "protectedRange").ToList()) {
                string? name = protectedRange.Attribute("name");
                string? range = protectedRange.Attribute("sqref");
                if (string.IsNullOrWhiteSpace(name) ||
                    string.IsNullOrWhiteSpace(range) ||
                    !seenNames.Add(name!) ||
                    !TryValidateProtectedRangeReferences(range!)) {
                    protectedRange.Remove();
                }
            }

            if (protectedRanges.Child(spreadsheet, "protectedRange").IsNone) {
                protectedRanges.Remove();
            }
        }

        private static bool TryValidateProtectedRangeReferences(string referenceList) {
            string[] split = referenceList.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
            foreach (var rawCandidate in split) {
                var candidate = rawCandidate.Trim();
                if (string.IsNullOrWhiteSpace(candidate)) {
                    return false;
                }

                if (!TryParseProtectedRangeReference(candidate)) {
                    return false;
                }
            }

            return true;
        }

        private static bool TryParseProtectedRangeReference(string candidate) {
            string normalized = candidate.Trim();
            int bangIndex = normalized.LastIndexOf('!');
            if (bangIndex >= 0) {
                normalized = normalized.Substring(bangIndex + 1);
            }

            if (ExcelA1.TryParseRange(normalized, out _, out _, out _, out _)) {
                return true;
            }

            var cell = ExcelA1.ParseCellRef(normalized);
            return cell.Row > 0 && cell.Col > 0;
        }
    }
}
