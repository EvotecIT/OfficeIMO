using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.Visio {
    /// <summary>Counts the rows taken from masters, once for each shape that uses them.</summary>
    internal sealed class VisioInheritedGeometryBudget {
        internal const int DefaultLimit = 1_000_000;
        private readonly int _limit;
        private int _rows;

        internal VisioInheritedGeometryBudget(int limit = DefaultLimit) => _limit = limit;

        internal void ChargeRounding(int corners) {
            // Each rounded corner replaces one point with a tangent and eight curve samples.
            if (corners > (_limit - _rows) / 8)
                throw new OfficeLimitExceededException(OfficeLimitOwners.Visio, "MaxGeometryPoints", _limit);
            _rows += corners * 8;
        }

        internal void Charge(VisioShape master) {
            foreach (XElement section in master.PreservedGeometrySections)
                foreach (XElement row in section.Elements()) {
                    // A row has a handful of cells; count longer ones as several.
                    int rows = 1;
                    if (row.HasElements) rows += row.Elements().Count() / 16;
                    if (rows > _limit - _rows) throw new OfficeLimitExceededException(OfficeLimitOwners.Visio, "MaxGeometryPoints", _limit,
                        message: "The outlines that Visio shapes take from their masters exceed MaxGeometryPoints.");
                    _rows += rows;
                }
        }
    }

    internal static partial class VisioShapeGeometry {
        /// <summary>
        /// Completes geometry with the sections, rows and cells it leaves to its master, or returns null when it needs
        /// none. Visio stores only what differs, such as the X of a bend but not its row type, start or NoFill.
        /// </summary>
        /// <param name="own">The sections the object has of its own.</param>
        /// <param name="master">The master shape the object was made from.</param>
        /// <param name="budget">The rows that may still be taken from masters.</param>
        /// <param name="target">The shape that takes the master's formulas at its own size, or null to keep the master's values.</param>
        internal static IReadOnlyList<XElement>? CompleteSections(IList<XElement> own, VisioShape? master, VisioInheritedGeometryBudget budget, VisioShape? target = null) {
            if (own.Count == 0 || master == null || master.PreservedGeometrySections.Count == 0) return null;
            budget.Charge(master);
            if (target != null && target.WidthInches == master.WidthInches && target.HeightInches == master.HeightInches) target = null;
            XNamespace ns = own[0].Name.Namespace;
            Dictionary<string, XElement> ownSections = ByIndex(own, "0");
            var inheritedKeys = new HashSet<string>(StringComparer.Ordinal);
            var sections = new List<XElement>();
            foreach (XElement inherited in master.PreservedGeometrySections) {
                inheritedKeys.Add(IndexOf(inherited, "0"));
                ownSections.TryGetValue(IndexOf(inherited, "0"), out XElement? local);
                if (local != null && IsDeleted(local)) {
                    sections.Add(new XElement(local));
                    continue;
                }
                var complete = new XElement(ns + "Section", (local ?? inherited).Attributes());
                AddCells(complete, local, inherited);
                Dictionary<string, XElement> changes = ByIndex(local?.Elements(ns + "Row"), "");
                var keys = new HashSet<string>(StringComparer.Ordinal);
                var rows = new List<XElement>();
                foreach (XElement row in inherited.Elements(ns + "Row")) {
                    keys.Add(IndexOf(row, ""));
                    changes.TryGetValue(IndexOf(row, ""), out XElement? change);
                    var copy = new XElement(ns + "Row", row.Attributes());
                    foreach (XAttribute attribute in change?.Attributes() ?? Enumerable.Empty<XAttribute>()) copy.SetAttributeValue(attribute.Name, attribute.Value);
                    // A row of another type shares no cells with the master's.
                    bool sameType = change?.Attribute("T") == null || (string?)change.Attribute("T") == (string?)row.Attribute("T");
                    AddCells(copy, change, sameType ? row : null);
                    rows.Add(copy);
                }
                int inheritedCount = rows.Count;
                foreach (XElement row in local?.Elements(ns + "Row") ?? Enumerable.Empty<XElement>())
                    if (!keys.Contains(IndexOf(row, ""))) rows.Add(new XElement(row));
                // Rows draw in the order of their numbers.
                if (rows.Count > inheritedCount && rows.All(row => TryNumber(row, out _)))
                    rows = rows.OrderBy(row => TryNumber(row, out int number) ? number : 0).ToList();
                complete.Add(rows);
                sections.Add(complete);
            }
            sections.AddRange(own.Where(section => !inheritedKeys.Contains(IndexOf(section, "0"))).Select(section => new XElement(section)));
            return sections;

            void AddCells(XElement to, XElement? local, XElement? inherited) {
                var names = new HashSet<string>(StringComparer.Ordinal);
                foreach (XElement cell in local?.Elements(ns + "Cell") ?? Enumerable.Empty<XElement>()) {
                    names.Add((string?)cell.Attribute("N") ?? "");
                    to.Add(new XElement(cell));
                }
                foreach (XElement cell in inherited?.Elements(ns + "Cell") ?? Enumerable.Empty<XElement>()) {
                    if (names.Contains((string?)cell.Attribute("N") ?? "")) continue;
                    var copy = new XElement(cell);
                    copy.Attribute("F")?.Remove();
                    // A formula of the master gives the value for the size the shape has.
                    if (target != null && (string?)cell.Attribute("F") is { Length: > 0 } formula &&
                        TryParseCellLiteral((string?)cell.Attribute("V"), master, out double cached) &&
                        TryParseCellLiteral(formula, master, out double check) && Math.Abs(check - cached) <= 1e-6 &&
                        TryParseCellLiteral(formula, target, out double value))
                        copy.SetAttributeValue("V", value.ToString("R", CultureInfo.InvariantCulture));
                    to.Add(copy);
                }
            }
        }

        private static string IndexOf(XElement element, string fallback) => (string?)element.Attribute("IX") ?? fallback;

        private static bool TryNumber(XElement row, out int number) =>
            int.TryParse(IndexOf(row, ""), NumberStyles.Integer, CultureInfo.InvariantCulture, out number);

        private static Dictionary<string, XElement> ByIndex(IEnumerable<XElement>? elements, string fallback) {
            var result = new Dictionary<string, XElement>(StringComparer.Ordinal);
            foreach (XElement element in elements ?? Enumerable.Empty<XElement>()) {
                string key = IndexOf(element, fallback);
                if (!result.ContainsKey(key)) result.Add(key, element);
            }
            return result;
        }
    }
}
