using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Word;

public partial class WordTable {
    // Model-only state: source and directly authored grids have their own geometry. Grids
    // generated from preferences must continue to follow later edits to those preferences.
    private sealed class DerivedGrid { }

    private static readonly ConditionalWeakTable<OfficeXmlTree, HashSet<int>> DerivedGridsByTree = new();
    private static readonly ConditionalWeakTable<object, DerivedGrid> DerivedGridsByElement = new();

    private bool HasDerivedGrid => HasDerivedGridState(TableNode);

    private void ClearDerivedGrid() => SetDerivedGridState(TableNode, false);

    private static bool HasDerivedGridState(OfficeXmlNode table) =>
        table.Tree is { } tree
            ? DerivedGridsByTree.TryGetValue(tree, out HashSet<int>? ids) && ids.Contains(table.Node)
            : table.SdkElement is { } element && DerivedGridsByElement.TryGetValue(element, out _);

    private static void SetDerivedGridState(OfficeXmlNode table, bool derived) {
        if (table.Tree is { } tree) {
            if (derived) DerivedGridsByTree.GetOrCreateValue(tree).Add(table.Node);
            else if (DerivedGridsByTree.TryGetValue(tree, out HashSet<int>? ids)) ids.Remove(table.Node);
        } else if (table.SdkElement is { } element) {
            if (derived) DerivedGridsByElement.GetValue(element, static _ => new DerivedGrid());
            else DerivedGridsByElement.Remove(element);
        }
    }

    internal static void BindOwnedGridNormalizationState(OfficeXmlTree tree, object?[] sdkElements) {
        if (!DerivedGridsByTree.TryGetValue(tree, out HashSet<int>? ids)) return;
        foreach (int id in ids) {
            OfficeXmlNode table = OfficeXmlNode.FromSdk(sdkElements[id]);
            if (table.Is(W, "tbl")) SetDerivedGridState(table, true);
        }
    }

    internal static void CopyPackageGridNormalizationState(WordPackageView source, WordPackageView copy) {
        var copiedParts = new Dictionary<string, WordPartView>(StringComparer.OrdinalIgnoreCase);
        foreach (WordPartView part in EnumerateWordParts(copy.Main)) copiedParts.Add(part.PartName, part);
        foreach (WordPartView part in EnumerateWordParts(source.Main)) {
            OfficeXmlNode original = part.RootIfLoaded;
            if (original.Exists && copiedParts.TryGetValue(part.PartName, out WordPartView? copiedPart) && copiedPart.Root.Exists)
                CopyGridNormalizationState(original, copiedPart.Root);
        }

        static IEnumerable<WordPartView> EnumerateWordParts(WordPartView? main) {
            if (main == null) yield break;
            var pending = new Stack<WordPartView>();
            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            pending.Push(main);
            while (pending.Count > 0) {
                WordPartView part = pending.Pop();
                if (!visited.Add(part.PartName)) continue;
                yield return part;
                foreach (WordPartView child in part.ChildParts()) pending.Push(child);
            }
        }
    }

    internal static void CopyGridNormalizationState(OfficeXmlNode source, OfficeXmlNode copy) {
        if (source.Is(W, "tbl") && copy.Is(W, "tbl")) SetDerivedGridState(copy, HasDerivedGridState(source));
        if (source.Tree is { } tree && !DerivedGridsByTree.TryGetValue(tree, out _)) return;
        using var originals = source.ContentDescendants(W, "tbl").GetEnumerator();
        using var copies = copy.ContentDescendants(W, "tbl").GetEnumerator();
        while (originals.MoveNext() && copies.MoveNext()) SetDerivedGridState(copies.Current, HasDerivedGridState(originals.Current));
    }

    private int TableWidthNativeValue => WordTableWidthNative.NumericValue(this.PropertiesNode().WChild("tblW")) ?? 0;
    private double TableWidthFraction => WordTableWidthNative.Percentage(this.PropertiesNode().WChild("tblW").WAttr("w")) ?? 0;

    /// <summary>Rebuilds only physical grid geometry. Native preferences are never rewritten by inference.</summary>
    private void RefreshTblGridFromColumnWidths() {
        if (_suppressGridRefresh) return;
        _suppressGridRefresh = true;
        try {
            // Rows are walked lazily: the scan normally stops at the first row with full preferences,
            // so appending rows one at a time doesn't rebuild the whole row list per call.
            if (!WordTableXml.Rows(TableNode).Any()) return;
            // Unknown native declarations are preserved rather than treated as Auto.
            if (WordTableWidthNative.NativeType(this.PropertiesNode().WChild("tblW")) == null) return;
            int count = TableNode.WChild("tblGrid").WElements("gridCol").Count();
            if (count == 0) count = WordTableXml.Rows(TableNode).Max(row =>
                WordTableXml.Cells(row).Sum(cell => Math.Max(1, WordTableCellSpanResolver.GetColumnSpan(cell))));
            if (count <= 0) return;
            List<WordTableWidth?>? fallback = null;
            List<WordTableWidth?>? preferences = null;
            foreach (OfficeXmlNode tableRow in WordTableXml.Rows(TableNode)) {
                var widths = new List<WordTableWidth?>();
                int offset = WordTableXml.GridBefore(tableRow);
                for (int i = 0; i < offset && widths.Count < count; i++) widths.Add(null);
                foreach (OfficeXmlNode cell in WordTableXml.Cells(tableRow)) {
                    if (WordTableXml.ContinuesMerge(cell, "hMerge")) continue;
                    WordTableWidth? width = WordTableWidthNative.Read(cell.WChild("tcPr").WChild("tcW"));
                    int span = Math.Max(1, WordTableCellSpanResolver.GetColumnSpan(cell));
                    for (int i = 0; i < span && widths.Count < count; i++) {
                        widths.Add(width?.Kind == WordTableWidthKind.Length
                            ? WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(width.Value.LengthValue!.Value.ToEmus() / span))
                            : width?.Kind == WordTableWidthKind.Percent ? WordTableWidth.Percent(width.Value.PercentValue!.Value / span) : width);
                    }
                }
                while (widths.Count < count) widths.Add(null);
                if (widths.All(width => width.HasValue)) { preferences = widths; break; }
                if (fallback == null && widths.Any(width => width.HasValue)) fallback = widths;
            }
            preferences ??= fallback ?? Enumerable.Repeat<WordTableWidth?>(null, count).ToList();
            int target = Math.Max(0, EstimateTableWidthInDxa());
            var previous = GridColumnWidth;
            bool allPercent = preferences.All(width => width?.Kind == WordTableWidthKind.Percent);
            bool allLength = preferences.All(width => width?.Kind == WordTableWidthKind.Length);
            bool explicitTable = (WordTableWidthNative.ResolveType(this.PropertiesNode().WChild("tblW")) == "dxa" && TableWidthNativeValue > 0)
                || (WordTableWidthNative.ResolveType(this.PropertiesNode().WChild("tblW")) == "pct" && TableWidthFraction > 0);
            double[] resolved = preferences.Select((width, index) => width?.Kind == WordTableWidthKind.Length
                ? (double)width.Value.LengthValue!.Value.ToTwips()
                : width?.Kind == WordTableWidthKind.Percent ? target * width.Value.PercentValue!.Value / 100d
                : index < previous.Count ? previous[index].ToTwips() : target / (double)count).ToArray();
            // Homogeneous preferences retain existing normalization. Mixed preferences are resolved separately.
            bool normalize = allPercent || (allLength && explicitTable);
            double total = resolved.Sum();
            var columns = new List<global::OfficeIMO.OfficeLength>(count);
            int allocated = 0;
            for (int i = 0; i < count; i++) {
                int twips = checked((int)Math.Round(normalize && total > 0 ? target * resolved[i] / total : resolved[i]));
                if (normalize && total > 0 && i == count - 1) twips = Math.Max(0, target - allocated);
                twips = Math.Max(1, twips);
                allocated = checked(allocated + twips);
                columns.Add(global::OfficeIMO.OfficeLength.Emus((long)twips * 635));
            }
            GridColumnWidth = columns;
            SetDerivedGridState(TableNode, true);
        } catch (NotSupportedException) {
            // Unsupported native preferences retain their original declarations and grid.
        } catch (OverflowException) {
            // Preserve existing geometry if an imported preference cannot be resolved in native range.
        } finally { _suppressGridRefresh = false; }
    }
}
