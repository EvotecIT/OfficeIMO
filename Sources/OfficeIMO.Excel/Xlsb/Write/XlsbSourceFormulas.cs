using OfficeIMO.Excel.Utilities;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write;

/// <summary>Decides whether a formula still is the one that was loaded, so that its records can stay as they are.</summary>
internal sealed class XlsbSourceFormulas {
    // Stands for a sheet the loaded workbook didn't have; no sheet name holds this character.
    private const string NewSheet = "\u0001";
    private readonly HashSet<int> _movedLinks = new();
    private readonly List<(string Table, string[] Columns)> _changedColumns;
    private readonly Dictionary<string, string> _currentNames = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _sourceNames = new(StringComparer.OrdinalIgnoreCase);

    /// <param name="source">The workbook as it was loaded.</param>
    /// <param name="bindings">The sheets of the workbook being saved.</param>
    /// <param name="links">The links to other workbooks that the save writes.</param>
    /// <param name="references">The columns that tables lost or renamed.</param>
    internal XlsbSourceFormulas(XlsbWorkbook source, IReadOnlyList<ExcelLegacySheetBindings.Binding> bindings, XlsbExternalLinkTable links, XlsbReferenceMap references) {
        _changedColumns = references.ChangedColumnNames;
        for (int index = 0; index < source.ExternalLinks.Count; index++) {
            if (links.SourceOf(index + 1) != source.ExternalLinks[index]) _movedLinks.Add(index + 1);
        }
        var names = new HashSet<string>(source.Sheets.Select(static sheet => sheet.Name), StringComparer.OrdinalIgnoreCase);
        if (!bindings.Any(binding => binding.Original == null ? names.Contains(binding.Name) : binding.Name != binding.Original.Name)) return;
        foreach (string name in names) _currentNames[name] = _sourceNames[name] = name;
        foreach (ExcelLegacySheetBindings.Binding binding in bindings) _currentNames[binding.Name] = binding.Original?.Name ?? NewSheet;
    }

    /// <summary>Whether <paramref name="current"/> says the same as the loaded formula and its sheets, link numbers and table columns still mean the same.</summary>
    internal bool Matches(string? source, string? current) {
        if (source == null || current == null) return source == current;
        if (_movedLinks.Count != 0) {
            var used = new HashSet<int>();
            ExcelDocument.CollectExternalLinkIndexes(source, used);
            if (used.Overlaps(_movedLinks)) return false;
        }
        if (NamesChangedColumn(source)) return false;
        // Undoing a rename can change the quotes around a name, so both sides get the same spelling.
        return _currentNames.Count == 0 || source.IndexOf('!') < 0 ? string.Equals(source, current, StringComparison.Ordinal)
            : string.Equals(ExcelDocument.ReplaceSheetNameReferences(source, _sourceNames, normalizeMappedNames: true),
                ExcelDocument.ReplaceSheetNameReferences(current, _currentNames, normalizeMappedNames: true), StringComparison.Ordinal);
    }

    /// <summary>Whether a table still is the one that was loaded, with formulas that mean the same.</summary>
    internal bool Matches(OfficeXmlNode current, XlsbTable source) => XlsbProjectionXmlComparer.SameContent(current, source.Definition)
        && !ExcelSheet.ReadTableColumnFormulas(source.Definition).Any(formula => NamesChangedColumn(formula.InnerText));

    // Another column can have the name of a removed or renamed one now, so the text decides which column is meant.
    private bool NamesChangedColumn(string formula) {
        if (_changedColumns.Count == 0 || formula.IndexOf('[') < 0) return false;
        bool found = false;
        try {
            ExcelFormulaSyntaxTree.Parse(formula).RewriteStructuredReferences((name, selector) => {
                found |= _changedColumns.Any(item => (name == null || string.Equals(item.Table, name, StringComparison.OrdinalIgnoreCase))
                    && ExcelFormulaSyntaxTree.ContainsStructuredColumn(selector, item.Columns));
                return null;
            });
        } catch (ArgumentException) {
            return true;
        }
        return found;
    }
}
