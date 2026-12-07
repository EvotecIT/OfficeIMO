using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel.Utilities;

/// <summary>Tracks native sheet identity through projected package parts rather than mutable tab names or positions.</summary>
internal sealed class ExcelLegacySheetBindings {
    private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
    private readonly Dictionary<string, OriginalSheet> _original;

    internal ExcelLegacySheetBindings(ExcelDocument document, IReadOnlyDictionary<string, int>? nativeIndexes = null) {
        _original = Read(document).ToDictionary(binding => binding.Part.Name,
            binding => new OriginalSheet(binding.Name, nativeIndexes == null ? binding.Index : NativeIndex(nativeIndexes, binding.Name),
                binding.Part.Kind == ExcelPartKind.Worksheet, binding.CodeName, binding.Index), StringComparer.Ordinal);
    }

    // The projection renames sheets whose native names are empty, duplicated or invalid, and those cannot be bound back.
    private static int NativeIndex(IReadOnlyDictionary<string, int> nativeIndexes, string name) =>
        nativeIndexes.TryGetValue(name, out int index)
            ? index
            : throw new NotSupportedException("The projected sheet name does not match a native sheet name.");

    internal IReadOnlyList<Binding> ReadCurrent(ExcelDocument document) => Read(document).Select(binding => {
        _original.TryGetValue(binding.Part.Name, out OriginalSheet? original);
        return binding with { Original = original };
    }).ToArray();

    internal IReadOnlyDictionary<string, string> GetReverseRenames(ExcelDocument document) => ReadCurrent(document)
        .Where(binding => binding.Original != null && binding.Name != binding.Original.Name)
        .ToDictionary(binding => binding.Name, binding => binding.Original!.Name, StringComparer.OrdinalIgnoreCase);

    internal IReadOnlyDictionary<string, OriginalSheet> Originals => _original;
    internal IReadOnlyCollection<string> OriginalUris => _original.Keys;

    private static IReadOnlyList<Binding> Read(ExcelDocument document) {
        var result = new List<Binding>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        ExcelPartRef workbook = ExcelPartRef.Workbook(document);
        foreach (OfficeXmlNode sheet in workbook.Root.Child(Spreadsheet, "sheets").Children(Spreadsheet, "sheet")) {
            string id = sheet.Attribute(OfficeXmlNamespaces.Relationships, "id")
                ?? throw new NotSupportedException("A native sheet requires a package relationship.");
            ExcelPartRef part = workbook.GetPartById(id);
            if (part.Kind is not (ExcelPartKind.Worksheet or ExcelPartKind.Chartsheet))
                throw new NotSupportedException("The native sheet type is not supported for structure editing.");
            if (!seen.Add(part.Name)) throw new NotSupportedException("A worksheet part cannot have multiple native sheet identities.");
            uint state = sheet.Attribute("state") switch { "hidden" => 1U, "veryHidden" => 2U, _ => 0U };
            result.Add(new Binding(sheet.Attribute("name") ?? string.Empty, part, state, result.Count, null));
        }
        return result;
    }

    internal sealed record OriginalSheet(string Name, int NativeIndex, bool Worksheet, string? CodeName, int ProjectedIndex);
    internal sealed record Binding(string Name, ExcelPartRef Part, uint State, int Index, OriginalSheet? Original) {
        internal string? CodeName => Part.Kind == ExcelPartKind.Worksheet
            ? Part.Root.Child(Spreadsheet, "sheetPr").Attribute("codeName")
            : null;
    }
}
