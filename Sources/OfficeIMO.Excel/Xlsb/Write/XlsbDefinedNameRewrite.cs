using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write;

/// <summary>
/// The defined names of a loaded workbook that were added, changed or removed since. Kept names keep their records, and
/// new ones follow them, because formulas refer to a name by the position of its record.
/// </summary>
internal sealed class XlsbDefinedNameRewrite {
    private const string FilterName = "_FilterDatabase";
    private readonly IReadOnlyList<ExcelSheet> _sheets;
    private readonly HashSet<int> _removed = new();
    private readonly Dictionary<int, Name> _changed = new();
    private readonly List<Name> _added = new();
    private readonly List<Name> _leftOut = new();
    private readonly List<int> _missing = new();
    private readonly ExcelDocument _document;
    private readonly XlsbWorkbook _source;
    private readonly IReadOnlyList<ExcelLegacySheetBindings.Binding> _bindings;
    private IReadOnlyDictionary<uint, HashSet<uint>> _uses = new Dictionary<uint, HashSet<uint>>();

    internal XlsbDefinedNameRewrite(ExcelDocument document, XlsbWorkbook source, IReadOnlyList<ExcelLegacySheetBindings.Binding> bindings, Func<int, int> map,
        XlsbKeptContent kept, XlsbSourceFormulas sourceFormulas) {
        _document = document;
        _source = source;
        _bindings = bindings;
        _sheets = document.Sheets.ToArray();
        OfficeXmlNode collection = XlsbWorkbookMarkup.Child(XlsbWorkbookMarkup.Root(document), XlsbDefinedNameProjector.CollectionName);
        var names = new Dictionary<(string Name, uint Scope), Name>(new KeyComparer());
        var order = new List<(string Name, uint Scope)>();
        foreach (OfficeXmlNode node in XlsbDefinedNameProjector.Names(collection)) {
            uint scope = XlsbWorkbookMarkup.ReadUInt32(node, "localSheetId") ?? uint.MaxValue;
            string text = node.Attribute("name") ?? string.Empty;
            var key = (XlsbDefinedNameWriter.IsFilterDatabaseName(text) ? FilterName : text, scope);
            int sheet = scope == uint.MaxValue ? -1 : Array.FindIndex((ExcelSheet[])_sheets,
                item => bindings.Any(binding => binding.Index == scope && binding.Name == item.Name));
            if (names.ContainsKey(key) || scope != uint.MaxValue && scope >= bindings.Count) {
                XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.DefinedName, null, $"Defined name '{key.Item1}' is repeated or belongs to a sheet the workbook doesn't have.");
                continue;
            }
            names.Add(key, new Name(new XlsbDefinedNameSource(node, key.Item1, sheet < 0 ? uint.MaxValue : (uint)sheet), scope));
            order.Add(key);
        }
        AddFilterNames(names, order, map);
        var paired = new HashSet<(string Name, uint Scope)>(new KeyComparer());
        for (int index = 0; index < source.DefinedNames.Count; index++) {
            XlsbDefinedName original = source.DefinedNames[index];
            uint scope = original.LocalSheetIndex;
            if (scope != uint.MaxValue) {
                int mapped = map(checked((int)scope));
                if (mapped < 0) { _removed.Add(index); continue; }
                scope = (uint)mapped;
            }
            var key = (XlsbDefinedNameProjector.ToOpenXmlName(original), scope);
            // A name whose formula could not be read is missing from the model, so its absence says nothing.
            bool projected = !string.IsNullOrWhiteSpace(original.FormulaText);
            if (!names.TryGetValue(key, out Name? current)) {
                if (!projected || XlsbFutureFunctions.IsFutureFunctionName(original)) continue;
                _missing.Add(index);
                continue;
            }
            paired.Add(key);
            if (projected && XlsbDefinedNameProjector.Matches(current.Source.Node, original)
                && sourceFormulas.Matches(original.FormulaText, current.Source.Node.InnerText)) continue;
            if (!projected && !XlsbFutureFunctions.IsUndefinedNameRecord(original) || !original.IsSimpleName) {
                XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.DefinedName, null, $"Native XLSB rewriting cannot change defined name '{original.Name}'. Save that change as .xlsx.");
                continue;
            }
            _changed.Add(index, current);
        }
        // Formulas kept from the source would turn into #REF! instead of keeping the text of a missing name.
        if (_missing.Count != 0 && XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.DefinedName, null, () => _uses = XlsbKeptFormulas.FindNames(document, source, kept, sourceFormulas))) {
            _removed.UnionWith(_missing);
            KeepUsed();
        }
        _added.AddRange(order.Where(key => !paired.Contains(key)).Select(key => names[key]));
    }

    /// <summary>Names the range of every new or resized AutoFilter and drops the name of a removed one, which the document model doesn't do.</summary>
    private void AddFilterNames(Dictionary<(string Name, uint Scope), Name> names, List<(string Name, uint Scope)> order, Func<int, int> map) {
        for (int index = 0; index < _sheets.Count; index++) {
            ExcelSheet sheet = _sheets[index];
            if (_bindings.FirstOrDefault(item => item.Name == sheet.Name) is not { } binding) continue;
            XlsbSheet? loaded = binding.Original == null ? null : _source.Sheets[binding.Original.NativeIndex];
            var key = (FilterName, (uint)binding.Index);
            bool named = names.TryGetValue(key, out Name? current);
            // After a save, the loaded workbook and the document model can differ in this name.
            bool sourceNamed = _source.DefinedNames.Any(name => name.LocalSheetIndex != uint.MaxValue && XlsbDefinedNameWriter.IsFilterDatabaseName(name.Name)
                && !string.IsNullOrWhiteSpace(name.FormulaText) && map((int)name.LocalSheetIndex) == binding.Index);
            if (!XlsbWorksheetAutoFilterPlan.HasFilter(sheet)) {
                // An advanced filter has the name without an AutoFilter, so a loaded name goes only with its AutoFilter.
                // The name of an AutoFilter that an earlier save dropped is hidden; one that the caller added isn't.
                if (named && loaded != null && (loaded.AutoFilter != null || !sourceNamed && current!.Source.Node.BooleanAttribute("hidden") == true)) {
                    names.Remove(key);
                    order.RemoveAll(item => item.Scope == key.Item2 && XlsbDefinedNameWriter.IsFilterDatabaseName(item.Name));
                }
                continue;
            }
            if (XlsbWorksheetAutoFilterPlan.FindRange(sheet, loaded, out bool moved) is not { } range) continue;
            if (!moved && (named || !sourceNamed)) continue;
            if (named && current!.Source.Node.InnerText.Replace("$", string.Empty).EndsWith("!" + range.ToA1Reference(), StringComparison.OrdinalIgnoreCase)) continue;
            string first = "$" + ExcelA1.ColumnIndexToLetters(range.FirstColumn) + "$" + InvariantNumberText.Get(range.FirstRow);
            string last = "$" + ExcelA1.ColumnIndexToLetters(range.LastColumn) + "$" + InvariantNumberText.Get(range.LastRow);
            OfficeXmlNode node = OfficeXmlNode.None.CreateElement(OfficeXmlNamespaces.SpreadsheetML, XlsbDefinedNameProjector.ElementName);
            node.SetAttribute("name", FilterName);
            node.SetBooleanAttribute("hidden", true);
            node.SetUInt32Attribute("localSheetId", (uint)binding.Index);
            node.SetInnerText("'" + sheet.Name.Replace("'", "''") + "'!" + first + (first == last ? string.Empty : ":" + last));
            names[key] = new Name(new XlsbDefinedNameSource(node, FilterName, (uint)index), (uint)binding.Index);
            if (!named) order.Add(key);
        }
    }

    /// <summary>Added names in record order, after the kept ones.</summary>
    internal IReadOnlyList<Name> Added => _added;

    /// <summary>Added names the save leaves out.</summary>
    internal IReadOnlyList<Name> LeftOut => _leftOut;

    internal bool Removes(int sourceIndex) => _removed.Contains(sourceIndex);

    /// <summary>Whether the record of a source name goes or gets a new formula.</summary>
    internal bool Replaces(int sourceIndex) => _removed.Contains(sourceIndex) || _changed.ContainsKey(sourceIndex);

    /// <summary>Whether a loaded name is missing from the document, even if the save keeps it.</summary>
    internal bool HasMissing => _missing.Count != 0;

    internal bool HasRemoved => _removed.Count != 0;

    internal bool HasRecords => _changed.Count + _added.Count != 0;

    /// <summary>The new record of a changed source name, or null when the source record stays.</summary>
    internal byte[]? Changed(int sourceIndex) => _changed.TryGetValue(sourceIndex, out Name? name) ? name.Record : null;

    /// <summary>Encodes the changed and added names; one that can't be written is reported and left out of every other formula.</summary>
    /// <param name="formulas">Encodes the formulas.</param>
    /// <param name="bind">Assigns the positions of the source names again after one of them came back.</param>
    internal void Encode(XlsbFormulaWriteContext formulas, Action bind) {
        bool Write(Name name) => XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.DefinedName, null, () => {
            if (name.Scope != uint.MaxValue && name.Source.Scope == uint.MaxValue) {
                throw new NotSupportedException($"Defined name '{name.Source.Name}' belongs to a sheet that native XLSB rewriting can't bind names to.");
            }
            name.Record = XlsbDefinedNameWriter.CreateNamePayload(name.Source, _sheets, formulas, formulas.ReferToSheet, name.Scope);
        });
        while (true) {
            formulas.ResetNames();
            int[] keptSource = _changed.Where(item => !Write(item.Value)).Select(static item => item.Key).ToArray();
            foreach (int index in keptSource) _changed.Remove(index);
            // A name that falls back to its source formula needs the names in it.
            if (keptSource.Length != 0 && KeepUsed()) {
                bind();
                continue;
            }
            Name[] failed = _added.Where(name => !Write(name)).ToArray();
            if (failed.Length == 0) return;
            // Later names move up, so what was encoded against the old positions is encoded again.
            _added.RemoveAll(failed.Contains);
            _leftOut.AddRange(failed);
        }
    }

    /// <summary>Puts back and reports the removed names that something in the saved file still uses.</summary>
    private bool KeepUsed() {
        bool Used(int index) => _uses.TryGetValue((uint)index + 1U, out HashSet<uint>? users) && users.Any(user => user == 0U || !Replaces((int)user - 1))
            || IsPivotSource(_source.DefinedNames[index]);
        bool restored = false;
        // A name that stays keeps the names in its own formula.
        while (_missing.Where(index => _removed.Contains(index) && Used(index)).ToArray() is { Length: > 0 } used) {
            restored = true;
            foreach (int index in used) {
                XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.DefinedName, null,
                    $"Native XLSB rewriting cannot remove defined name '{_source.DefinedNames[index].Name}' because formulas or pivot tables in the source refer to it. Save that change as .xlsx.");
                _removed.Remove(index);
            }
        }
        return restored;
    }

    private bool IsPivotSource(XlsbDefinedName name) {
        if (name.LocalSheetIndex == uint.MaxValue) return XlsbPivotCacheTable.IsSource(_document, name.Name);
        // A kept cache may name the sheet as it was called when the workbook was loaded.
        string? current = _bindings.FirstOrDefault(binding => binding.Original?.NativeIndex == name.LocalSheetIndex)?.Name;
        string original = _source.Sheets[(int)name.LocalSheetIndex].Name;
        return XlsbPivotCacheTable.IsSource(_document, name.Name, original, current ?? original);
    }

    internal sealed class Name {
        internal Name(XlsbDefinedNameSource source, uint scope) {
            Source = source;
            Scope = scope;
        }

        /// <summary>The name with its scope as a worksheet index.</summary>
        internal XlsbDefinedNameSource Source { get; }

        /// <summary>The scope as a position among all sheets, chart sheets included, or uint.MaxValue for the workbook.</summary>
        internal uint Scope { get; }

        internal byte[]? Record { get; set; }
    }

    private sealed class KeyComparer : IEqualityComparer<(string Name, uint Scope)> {
        public bool Equals((string Name, uint Scope) x, (string Name, uint Scope) y) => x.Scope == y.Scope && string.Equals(x.Name, y.Name, StringComparison.OrdinalIgnoreCase);
        public int GetHashCode((string Name, uint Scope) key) => StringComparer.OrdinalIgnoreCase.GetHashCode(key.Name) ^ (int)key.Scope;
    }
}
