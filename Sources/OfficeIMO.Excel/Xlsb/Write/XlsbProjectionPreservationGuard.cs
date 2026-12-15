using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Read;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;

namespace OfficeIMO.Excel.Xlsb.Write;

/// <summary>Protects retained chart/VBA graphs and detects direct worksheet DOM edits before unchanged-source copying.</summary>
internal sealed class XlsbProjectionPreservationGuard {
    private readonly Dictionary<string, string> _preservedParts;
    private readonly Dictionary<string, string> _worksheets;
    private readonly ExcelLegacySheetBindings _bindings;
    private readonly Dictionary<string, string> _originalSheetNames;
    private readonly Dictionary<string, HashSet<string>> _owners;
    internal Dictionary<string, string> AllocatedCodeNames { get; } = new(StringComparer.Ordinal);

    private XlsbProjectionPreservationGuard(ExcelDocument document) {
        _bindings = new ExcelLegacySheetBindings(document);
        _owners = ExcelWorksheetPartOwnership.Capture(document);
        // Reversing a rename can change formula quoting. Use the same spelling for the captured and current chart references.
        _originalSheetNames = _bindings.Originals.Values.Select(sheet => sheet.Name)
            .Distinct(StringComparer.OrdinalIgnoreCase).ToDictionary(name => name, name => name, StringComparer.OrdinalIgnoreCase);
        _preservedParts = CaptureParts(document, worksheets: false, chartNames: _originalSheetNames);
        _worksheets = CaptureParts(document, worksheets: true);
    }

    internal static XlsbProjectionPreservationGuard Capture(ExcelDocument document) => new(document);

    /// <param name="document">The workbook being saved.</param>
    /// <param name="leftOutWorksheets">Worksheet parts whose drawing change a collecting save has already reported: parts
    /// only they reach are not compared again.</param>
    internal void Validate(ExcelDocument document, IReadOnlyCollection<string>? leftOutWorksheets = null) {
        var bindings = ReadCurrent(document);
        var currentUris = new HashSet<string>(bindings.Select(binding => binding.Part.Name), StringComparer.Ordinal);
        var renames = _bindings.GetReverseRenames(document);
        var chartNames = new Dictionary<string, string>(_originalSheetNames, StringComparer.OrdinalIgnoreCase);
        foreach (var rename in renames) chartNames[rename.Key] = rename.Value;
        var actual = CaptureParts(document, worksheets: false, renames, chartNames);
        var preserved = _preservedParts;
        if (leftOutWorksheets?.Count > 0) {
            var currentOwners = ExcelWorksheetPartOwnership.Capture(document);
            bool LeftOut(Dictionary<string, HashSet<string>> owners, string part) =>
                owners.TryGetValue(part, out var reachedFrom) && reachedFrom.All(leftOutWorksheets.Contains);
            actual = actual.Where(item => !LeftOut(currentOwners, item.Key)).ToDictionary(item => item.Key, item => item.Value, StringComparer.Ordinal);
            preserved = _preservedParts.Where(item => !LeftOut(_owners, item.Key)).ToDictionary(item => item.Key, item => item.Value, StringComparer.Ordinal);
        }
        bool valid = _bindings.Originals.Where(item => !item.Value.Worksheet).All(item => currentUris.Contains(item.Key))
            && preserved.All(item => actual.TryGetValue(item.Key, out string? value) ? value == item.Value
                : _owners.TryGetValue(item.Key, out var owners) && owners.All(owner => !currentUris.Contains(owner)))
            && actual.Keys.All(preserved.ContainsKey);
        if (!valid) throw new NotSupportedException("Native XLSB rewriting cannot modify retained chart, VBA or related-part graphs.");
    }

    internal IReadOnlyList<ExcelLegacySheetBindings.Binding> ReadCurrent(ExcelDocument document) => _bindings.ReadCurrent(document);
    internal IReadOnlyDictionary<string, string> ReverseRenames(ExcelDocument document) => _bindings.GetReverseRenames(document);

    internal bool HasWorksheetChanges(ExcelDocument document) => !Matches(_worksheets, CaptureParts(document, worksheets: true));

    /// <summary>True when <paramref name="part"/> is an editable part whose content and relationships equal the captured state.</summary>
    internal bool MatchesCaptured(ExcelPartRef part) =>
        _worksheets.TryGetValue(part.Name, out string? expected)
        && expected == Fingerprint(part, worksheets: true, renames: null);

    private static bool Matches(Dictionary<string, string> expected, Dictionary<string, string> actual) =>
        expected.Count == actual.Count && expected.All(item => actual.TryGetValue(item.Key, out string? value) && value == item.Value);

    private static Dictionary<string, string> CaptureParts(ExcelDocument document, bool worksheets,
        IReadOnlyDictionary<string, string>? renames = null, IReadOnlyDictionary<string, string>? chartNames = null) {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        const string relationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;
        var visited = new HashSet<ExcelPartRef>();
        var queue = new Queue<ExcelPartRef>(document.ReadPackageRootParts());
        while (queue.Count > 0) {
            ExcelPartRef part = queue.Dequeue();
            if (!visited.Add(part)) continue;
            foreach (var pair in part.Parts) queue.Enqueue(pair.Part);
            // Document properties are edited through the workbook API and rewritten from the model. A save also stamps
            // the core modified time, so a copy saved in between must not count as an edit to a retained part.
            string? type = part.RelationshipType;
            if (type is XlsbDocumentPropertyParts.CoreRelationshipType or XlsbDocumentPropertyParts.ExtendedRelationshipType
                or XlsbDocumentPropertyParts.CustomRelationshipType) continue;
            // Parts that the native writers compare directly to their source.
            bool worksheetOwned = part.Kind is ExcelPartKind.Worksheet or ExcelPartKind.Table
                || type is XlsbCommentRelationships.Comments or XlsbCommentRelationships.VmlDrawing;
            bool sharedContent = type == relationship + "styles" || type == relationship + "sharedStrings";
            bool editablePart = worksheetOwned || part.Kind == ExcelPartKind.Workbook || sharedContent;
            if (worksheets ? !editablePart : worksheetOwned || sharedContent) continue;
            bool normalizeChartNames = !worksheets && part.Kind == ExcelPartKind.Chart;
            result.Add(part.Name, Fingerprint(part, worksheets, normalizeChartNames ? chartNames : renames, normalizeChartNames));
        }
        return result;
    }

    private static string Fingerprint(ExcelPartRef part, bool worksheets, IReadOnlyDictionary<string, string>? renames,
        bool normalizeChartNames = false) {
        OfficeXmlNode root = renames?.Count > 0 ? part.Root : default;
        return ExcelPackagePartFingerprint.Compute(part, includeContent: worksheets || part.Kind != ExcelPartKind.Workbook,
            writeContent: root.IsNone ? null : writer => ExcelPartRef.WriteMarkup(ExcelPackageReferenceNormalizer.Copy(root, renames, normalizeChartNames), writer),
            includeChildPart: part.Kind == ExcelPartKind.Workbook ? child => child.Kind != ExcelPartKind.Worksheet : null);
    }

}
