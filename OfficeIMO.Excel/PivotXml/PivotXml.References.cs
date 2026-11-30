using System.Xml.Linq;

namespace OfficeIMO.Excel.PivotXml;

internal static class PivotReferences {
    // Extension payloads may define their own formula and address syntax.
    private static IEnumerable<XElement> Content(XElement root) {
        var pending = new Stack<XElement>(Element.ProjectedChildren(root).Reverse());
        while (pending.Count != 0) {
            XElement child = pending.Pop();
            if (child.Name.Namespace != Element.Main || child.Name.LocalName == "extLst") continue;
            yield return child;
            foreach (XElement descendant in Element.ProjectedChildren(child).Reverse()) pending.Push(descendant);
        }
    }

    internal static IEnumerable<XElement> FormulaElements(PivotTableDefinition? table) =>
        table == null ? Enumerable.Empty<XElement>() : Content(table.Node).Where(element => !element.HasElements &&
            (element.Name.LocalName is "f" or "definedName" || element.Name.LocalName.IndexOf("formula", StringComparison.OrdinalIgnoreCase) >= 0));

    internal static bool RewriteFormulas(this PivotTableDefinition table, Func<string, string> rewrite) {
        bool changed = false;
        foreach (XElement formula in FormulaElements(table)) {
            string oldValue = formula.Value;
            string newValue = rewrite(oldValue);
            if (string.Equals(oldValue, newValue, StringComparison.Ordinal)) continue;
            formula.Value = newValue;
            changed = true;
        }
        return changed;
    }

    internal static void RewriteAddresses(this PivotTableDefinition table, Func<string, string> rewrite) {
        foreach (XElement element in Content(table.Node).ToArray()) {
            foreach (XAttribute address in element.Attributes().Where(a => a.Name == "ref" || a.Name == "sqref")) {
                string value = rewrite(address.Value);
                if (value.Length == 0) {
                    element.Remove();
                    break;
                }
                address.Value = value;
            }
        }
    }
}
