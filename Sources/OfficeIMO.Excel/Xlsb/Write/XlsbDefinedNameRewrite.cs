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
    private readonly IReadOnlyList<ExcelSheet> _sheets;
    private readonly HashSet<int> _removed = new();
    private readonly Dictionary<int, Name> _changed = new();
    private readonly List<Name> _added = new();
    private readonly List<Name> _leftOut = new();

    internal XlsbDefinedNameRewrite(ExcelDocument document, XlsbWorkbook source, IReadOnlyList<ExcelLegacySheetBindings.Binding> bindings, Func<int, int> map) {
        _sheets = document.Sheets.ToArray();
        IReadOnlyDictionary<string, string> renames = document.NativeXlsbPreservation.ReverseRenames(document);
        OfficeXmlNode collection = XlsbWorkbookMarkup.Child(XlsbWorkbookMarkup.Root(document), XlsbDefinedNameProjector.CollectionName);
        var names = new Dictionary<(string Name, uint Scope), Name>(new KeyComparer());
        var order = new List<(string Name, uint Scope)>();
        foreach (OfficeXmlNode node in XlsbDefinedNameProjector.Names(collection)) {
            uint scope = XlsbWorkbookMarkup.ReadUInt32(node, "localSheetId") ?? uint.MaxValue;
            var key = (node.Attribute("name") ?? string.Empty, scope);
            int sheet = scope == uint.MaxValue ? -1 : Array.FindIndex((ExcelSheet[])_sheets,
                item => bindings.Any(binding => binding.Index == scope && binding.Name == item.Name));
            if (names.ContainsKey(key) || scope != uint.MaxValue && scope >= bindings.Count) {
                XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.DefinedName, null, $"Defined name '{key.Item1}' is repeated or belongs to a sheet the workbook doesn't have.");
                continue;
            }
            names.Add(key, new Name(new XlsbDefinedNameSource(node, key.Item1, sheet < 0 ? uint.MaxValue : (uint)sheet), scope));
            order.Add(key);
        }
        var missing = new List<int>();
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
                if (!projected || XlsbFutureFunctions.IsFutureFunctionName(original.Flags, original.FormulaTokens)) continue;
                missing.Add(index);
                continue;
            }
            paired.Add(key);
            if (projected && XlsbDefinedNameProjector.Matches(current.Source.Node, original, renames)) continue;
            if (!projected || !original.IsSimpleName) {
                XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.DefinedName, null, $"Native XLSB rewriting cannot change defined name '{original.Name}'. Save that change as .xlsx.");
                continue;
            }
            _changed.Add(index, current);
        }
        Remove(document, source, missing);
        _added.AddRange(order.Where(key => !paired.Contains(key)).Select(key => names[key]));
    }

    /// <summary>Added names in record order, after the kept ones.</summary>
    internal IReadOnlyList<Name> Added => _added;

    /// <summary>Added names the save leaves out.</summary>
    internal IReadOnlyList<Name> LeftOut => _leftOut;

    internal bool Removes(int sourceIndex) => _removed.Contains(sourceIndex);

    internal bool HasRemoved => _removed.Count != 0;

    internal bool HasRecords => _changed.Count + _added.Count != 0;

    /// <summary>The new record of a changed source name, or null when the source record stays.</summary>
    internal byte[]? Changed(int sourceIndex) => _changed.TryGetValue(sourceIndex, out Name? name) ? name.Record : null;

    /// <summary>Encodes the changed and added names; one that can't be written is reported and left out of every other formula.</summary>
    internal void Encode(XlsbFormulaWriteContext formulas) {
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
            Name[] failed = _added.Where(name => !Write(name)).ToArray();
            if (failed.Length == 0) return;
            // Later names move up, so what was encoded against the old positions is encoded again.
            _added.RemoveAll(failed.Contains);
            _leftOut.AddRange(failed);
        }
    }

    /// <summary>
    /// Takes out the names that the model no longer has. Formulas kept from the source would turn into #REF! instead of
    /// keeping the text of a missing name, so a name they use stays and is reported.
    /// </summary>
    private void Remove(ExcelDocument document, XlsbWorkbook source, IReadOnlyCollection<int> missing) {
        if (missing.Count == 0) return;
        IReadOnlyDictionary<uint, HashSet<uint>> uses = null!;
        if (!XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.DefinedName, null, () => uses = XlsbKeptFormulas.FindNames(document, source))) return;
        _removed.UnionWith(missing);
        bool Stays(int index) => uses.TryGetValue((uint)index + 1U, out HashSet<uint>? users)
                && users.Any(user => user == 0U || !_removed.Contains((int)user - 1) && !_changed.ContainsKey((int)user - 1))
            || XlsbPivotCacheTable.IsSource(document, source.DefinedNames[index].Name);
        // A name that stays keeps the names in its own formula.
        while (missing.Where(index => _removed.Contains(index) && Stays(index)).ToArray() is { Length: > 0 } used) {
            foreach (int index in used) {
                XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.DefinedName, null,
                    $"Native XLSB rewriting cannot remove defined name '{source.DefinedNames[index].Name}' because formulas or pivot tables in the source refer to it. Save that change as .xlsx.");
                _removed.Remove(index);
            }
        }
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
