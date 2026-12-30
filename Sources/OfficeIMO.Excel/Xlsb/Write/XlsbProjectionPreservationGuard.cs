using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Read;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;

namespace OfficeIMO.Excel.Xlsb.Write;

/// <summary>Protects retained chart sheet and custom XML graphs and detects direct worksheet DOM edits before unchanged-source copying.</summary>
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

    internal void Validate(ExcelDocument document) {
        var bindings = ReadCurrent(document);
        var currentUris = new HashSet<string>(bindings.Select(binding => binding.Part.Name), StringComparer.Ordinal);
        var renames = _bindings.GetReverseRenames(document);
        var chartNames = new Dictionary<string, string>(_originalSheetNames, StringComparer.OrdinalIgnoreCase);
        foreach (var rename in renames) chartNames[rename.Key] = rename.Value;
        var actual = CaptureParts(document, worksheets: false, renames, chartNames);
        string[] added = actual.Keys.Where(name => !_preservedParts.ContainsKey(name)).OrderBy(name => name, StringComparer.Ordinal).ToArray();
        if (added.Length > 0)
            throw new NotSupportedException($"Native XLSB rewriting does not yet support adding workbook part '{string.Join("', '", added)}'.");
        bool valid = _bindings.Originals.Where(item => !item.Value.Worksheet).All(item => currentUris.Contains(item.Key))
            && _preservedParts.All(item => actual.TryGetValue(item.Key, out string? value) ? value == item.Value
                : _owners.TryGetValue(item.Key, out var owners) && owners.All(owner => !currentUris.Contains(owner)));
        if (!valid) throw new NotSupportedException("Native XLSB rewriting cannot modify chart sheet or custom XML parts.");
    }

    internal IReadOnlyList<ExcelLegacySheetBindings.Binding> ReadCurrent(ExcelDocument document) => _bindings.ReadCurrent(document);
    internal IReadOnlyDictionary<string, string> ReverseRenames(ExcelDocument document) => _bindings.GetReverseRenames(document);

    internal bool HasWorksheetChanges(ExcelDocument document) => !Matches(_worksheets, CaptureParts(document, worksheets: true));

    /// <summary>True when <paramref name="part"/> is an editable part whose content and relationships equal the captured state.</summary>
    internal bool MatchesCaptured(ExcelPartRef part) =>
        _worksheets.TryGetValue(part.Name, out string? expected)
        && expected == Fingerprint(part, worksheets: true, renames: null);

    /// <summary>True when neither <paramref name="part"/> nor anything it relates to changed since the state was captured.</summary>
    internal bool MatchesCapturedGraph(ExcelPartRef part) {
        var visited = new HashSet<ExcelPartRef>();
        var queue = new Queue<ExcelPartRef>();
        queue.Enqueue(part);
        while (queue.Count > 0) {
            ExcelPartRef current = queue.Dequeue();
            if (!visited.Add(current)) continue;
            if (!MatchesCaptured(current)) return false;
            foreach (var (_, child) in current.Parts) queue.Enqueue(child);
        }
        return true;
    }

    // Drawings, header pictures, pictures and linked data in cells, threaded comments, pivot tables, links to other workbooks, the theme and the VBA project have writers for both formats, so the rewrite can write them again.
    private static HashSet<ExcelPartRef> FindRewrittenGraphs(ExcelDocument document, RichValueParts richValues) {
        var result = new HashSet<ExcelPartRef>();
        var queue = new Queue<ExcelPartRef>(ExcelPartRef.WorksheetParts(document).SelectMany(worksheet => worksheet.Parts)
            .Concat(ExcelPartRef.Workbook(document).Parts.Where(pair => IsRewrittenWorkbookPart(pair.Part.Kind)))
            .Select(pair => pair.Part)
            .Concat(richValues.IsCarried ? richValues.Written : Enumerable.Empty<ExcelPartRef>())
            .Where(part => richValues.Written.Contains(part) || part.Kind is ExcelPartKind.Drawings or ExcelPartKind.VmlDrawing or ExcelPartKind.ThreadedComments or ExcelPartKind.Pivot
                || IsRewrittenWorkbookPart(part.Kind)));
        while (queue.Count > 0) {
            ExcelPartRef part = queue.Dequeue();
            if (!result.Add(part)) continue;
            foreach (var (_, child) in part.Parts) queue.Enqueue(child);
        }
        return result;
    }

    private static bool IsRewrittenWorkbookPart(ExcelPartKind kind) => kind is ExcelPartKind.WorkbookPeople or ExcelPartKind.ExternalWorkbook
        or ExcelPartKind.PivotCacheDefinition or ExcelPartKind.Theme or ExcelPartKind.VbaProject;

    private static bool Matches(Dictionary<string, string> expected, Dictionary<string, string> actual) =>
        expected.Count == actual.Count && expected.All(item => actual.TryGetValue(item.Key, out string? value) && value == item.Value);

    private static Dictionary<string, string> CaptureParts(ExcelDocument document, bool worksheets,
        IReadOnlyDictionary<string, string>? renames = null, IReadOnlyDictionary<string, string>? chartNames = null) {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        const string relationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;
        RichValueParts richValues = RichValueParts.Find(ExcelPartRef.Workbook(document));
        HashSet<ExcelPartRef> rewritten = FindRewrittenGraphs(document, richValues);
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
            // The save adds what cells with a dynamic array or an error such as #SPILL! need to the source's metadata.
            if (!richValues.IsCarried && richValues.Written.Contains(part)) continue;
            // Parts that the native writers compare directly to their source.
            bool worksheetOwned = part.Kind is ExcelPartKind.Worksheet or ExcelPartKind.Table || rewritten.Contains(part)
                || type is XlsbCommentRelationships.Comments or XlsbCommentRelationships.VmlDrawing;
            bool sharedContent = type == relationship + "styles" || type == relationship + "sharedStrings";
            bool editablePart = worksheetOwned || part.Kind == ExcelPartKind.Workbook || sharedContent;
            if (worksheets ? !editablePart : worksheetOwned || sharedContent) continue;
            bool normalizeChartNames = !worksheets && part.Kind == ExcelPartKind.Chart;
            result.Add(part.Name, Fingerprint(part, worksheets, normalizeChartNames ? chartNames : renames, normalizeChartNames, richValues.Written));
        }
        return result;
    }

    private static string Fingerprint(ExcelPartRef part, bool worksheets, IReadOnlyDictionary<string, string>? renames,
        bool normalizeChartNames = false, HashSet<ExcelPartRef>? richValues = null) {
        OfficeXmlNode root = renames?.Count > 0 ? part.Root : default;
        return ExcelPackagePartFingerprint.Compute(part, includeContent: worksheets || part.Kind != ExcelPartKind.Workbook,
            writeContent: root.IsNone ? null : writer => ExcelPartRef.WriteMarkup(ExcelPackageReferenceNormalizer.Copy(root, renames, normalizeChartNames), writer),
            includeChildPart: part.Kind == ExcelPartKind.Workbook ? child => richValues?.Contains(child) != true && child.Kind != ExcelPartKind.Worksheet && !IsRewrittenWorkbookPart(child.Kind) : null,
            includeContentType: part.Kind != ExcelPartKind.Workbook); // Macros give the workbook another type, except in an XLSB file.
    }

}
