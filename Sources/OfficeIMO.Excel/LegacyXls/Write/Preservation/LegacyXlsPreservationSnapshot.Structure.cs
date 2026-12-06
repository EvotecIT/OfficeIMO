using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.Utilities;

namespace OfficeIMO.Excel.LegacyXls.Write;

internal sealed partial class LegacyXlsPreservationSnapshot {
    private bool ValidateDefinedNames(ExcelDocument document, IReadOnlyList<ExcelLegacySheetBindings.Binding> bindings,
        IReadOnlyDictionary<string, string> renames) {
        OfficeXmlNode expected = _definedNames.Clone();
        foreach (OfficeXmlNode name in expected.Children(Ns, "definedName").ToList()) {
            if (name.UInt32Attribute("localSheetId") is not uint oldIndex) continue;
            var current = bindings.FirstOrDefault(binding => binding.Original?.ProjectedIndex == oldIndex);
            if (current == null) name.Remove(); else name.SetUInt32Attribute("localSheetId", checked((uint)current.Index));
        }
        OfficeXmlNode actual = ExcelPartRef.Workbook(document).Root.Child(Ns, "definedNames");
        if (actual.Exists) actual = ExcelPackageReferenceNormalizer.Copy(actual, renames);
        string Canonical(OfficeXmlNode names) => names.FirstChild.Exists || ExcelDocument.HasMiscellaneousPartChildren(names) ? MarkupText(names) : string.Empty;
        return Canonical(expected) == Canonical(actual);
    }

    private bool PartsMatch(Dictionary<string, string> actual, IReadOnlyList<ExcelLegacySheetBindings.Binding> bindings) {
        var currentUris = new HashSet<string>(bindings.Select(binding => binding.Part.Name), StringComparer.Ordinal);
        foreach (var original in _bindings.Originals)
            if (!original.Value.Worksheet && !currentUris.Contains(original.Key)) return false;
        foreach (var item in _parts) {
            if (actual.TryGetValue(item.Key, out string? value)) { if (value != item.Value) return false; continue; }
            if (!_partOwners.TryGetValue(item.Key, out var owners) || owners.Any(currentUris.Contains)) return false;
        }
        var newWorksheets = new HashSet<string>(bindings.Where(binding => binding.Original == null && binding.Part.Kind == ExcelPartKind.Worksheet)
            .Select(binding => binding.Part.Name), StringComparer.Ordinal);
        return actual.Keys.All(key => _parts.ContainsKey(key) || newWorksheets.Contains(key));
    }

    private static Dictionary<string, HashSet<string>> CapturePartOwners(ExcelDocument document) => ExcelWorksheetPartOwnership.Capture(document);
}
