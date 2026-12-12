using System.Collections.ObjectModel;
using System.Xml.Linq;

namespace OfficeIMO.Visio {
    /// <summary>One typed cell in a Visio ShapeSheet row.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioShapeSheetCell {
        internal VisioShapeSheetCell(XElement element) {
            Element = new XElement(element);
        }

        /// <summary>Creates a ShapeSheet cell.</summary>
        public VisioShapeSheetCell(string name, string? value = null,
            string? formula = null, string? unit = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(name);
            Element = new XElement(VisioShapeSheetSection.VisioNamespace + "Cell",
                new XAttribute("N", name));
            Value = value;
            Formula = formula;
            Unit = unit;
        }

        internal XElement Element { get; }

        internal bool ValueAssigned { get; private set; }

        /// <summary>Gets the ShapeSheet cell name.</summary>
        public string Name => (string?)Element.Attribute("N") ?? string.Empty;

        /// <summary>Gets or sets the cached cell value. Explicit assignments replace imported native null conditions when the section is installed, even when unchanged.</summary>
        public string? Value {
            get => (string?)Element.Attribute("V");
            set { Element.SetAttributeValue("V", value); ValueAssigned = true; }
        }

        /// <summary>Gets or sets the native ShapeSheet formula. Changing it clears the previous producer error.</summary>
        public string? Formula {
            get => (string?)Element.Attribute("F");
            set {
                if (Formula != value) {
                    Element.SetAttributeValue("E", null);
                    Element.SetAttributeValue("Err", null);
                }
                Element.SetAttributeValue("F", value);
                ValueAssigned = true;
            }
        }

        /// <summary>Gets or sets the native unit token.</summary>
        public string? Unit {
            get => (string?)Element.Attribute("U");
            set { Element.SetAttributeValue("U", value); ValueAssigned = true; }
        }

        /// <summary>Gets the producer error token, when present.</summary>
        public string? Error => (string?)Element.Attribute("E");
    }

    /// <summary>One named or indexed row in a Visio ShapeSheet section.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioShapeSheetRow {
        private readonly List<VisioShapeSheetCell> _cells;

        internal VisioShapeSheetRow(XElement element) {
            Element = new XElement(element);
            OriginalIdentity = VisioNativeCellMetadata.Step(Element);
            _cells = Element.Elements(VisioShapeSheetSection.VisioNamespace + "Cell")
                .Select(cell => new VisioShapeSheetCell(cell)).ToList();
        }

        /// <summary>Creates a named ShapeSheet row.</summary>
        public VisioShapeSheetRow(string name) {
            ArgumentException.ThrowIfNullOrWhiteSpace(name);
            Element = new XElement(VisioShapeSheetSection.VisioNamespace + "Row",
                new XAttribute("N", name));
            _cells = new List<VisioShapeSheetCell>();
        }

        internal XElement Element { get; }

        internal string? OriginalIdentity { get; }

        /// <summary>Gets or sets the universal row name.</summary>
        public string? Name {
            get => (string?)Element.Attribute("N");
            set => Element.SetAttributeValue("N", value);
        }

        /// <summary>Gets or sets the native row index using the owning section's indexing convention.</summary>
        public int? Index {
            get => int.TryParse((string?)Element.Attribute("IX"), out int value) ? value : (int?)null;
            set => Element.SetAttributeValue("IX", value);
        }

        /// <summary>Gets the row's typed cells.</summary>
        public IReadOnlyList<VisioShapeSheetCell> Cells =>
            new ReadOnlyCollection<VisioShapeSheetCell>(_cells);

        /// <summary>Finds a cell by native name.</summary>
        public VisioShapeSheetCell? FindCell(string name) =>
            _cells.FirstOrDefault(cell => string.Equals(cell.Name, name,
                StringComparison.OrdinalIgnoreCase));

        /// <summary>Sets or creates a cell while retaining unmodeled row content. A changed formula clears its previous error state.</summary>
        public VisioShapeSheetCell SetCell(string name, string? value = null,
            string? formula = null, string? unit = null) {
            VisioShapeSheetCell? cell = FindCell(name);
            if (cell == null) {
                cell = new VisioShapeSheetCell(name);
                _cells.Add(cell);
            }
            cell.Value = value;
            cell.Formula = formula;
            cell.Unit = unit;
            return cell;
        }

        internal XElement ToXElement() {
            XElement clone = new(Element);
            XElement[] existing = clone.Elements(
                VisioShapeSheetSection.VisioNamespace + "Cell").ToArray();
            int retained = Math.Min(existing.Length, _cells.Count);
            for (int index = 0; index < retained; index++)
                existing[index].ReplaceWith(new XElement(_cells[index].Element));
            for (int index = retained; index < existing.Length; index++)
                existing[index].Remove();
            for (int index = retained; index < _cells.Count; index++)
                clone.Add(new XElement(_cells[index].Element));
            return clone;
        }
    }

    /// <summary>
    /// Typed, source-preserving view of a Visio ShapeSheet section, including native text rows.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioShapeSheetSection {
        internal static readonly XNamespace VisioNamespace =
            "http://schemas.microsoft.com/office/visio/2012/main";
        private readonly List<VisioShapeSheetRow> _rows;

        internal VisioShapeSheetSection(XElement element) {
            Element = new XElement(element);
            _rows = Element.Elements(VisioNamespace + "Row")
                .Select(row => new VisioShapeSheetRow(row)).ToList();
        }

        /// <summary>Creates a named ShapeSheet section.</summary>
        public VisioShapeSheetSection(string name) {
            ArgumentException.ThrowIfNullOrWhiteSpace(name);
            Element = new XElement(VisioNamespace + "Section",
                new XAttribute("N", name));
            _rows = new List<VisioShapeSheetRow>();
        }

        internal XElement Element { get; }

        /// <summary>Gets or sets the native section name.</summary>
        public string? Name {
            get => (string?)Element.Attribute("N");
            set => Element.SetAttributeValue("N", value);
        }

        /// <summary>Gets or sets the native section index.</summary>
        public int? Index {
            get => int.TryParse((string?)Element.Attribute("IX"), out int value) ? value : (int?)null;
            set => Element.SetAttributeValue("IX", value);
        }

        /// <summary>Gets the typed rows while unmodeled attributes and child elements remain preserved.</summary>
        public IReadOnlyList<VisioShapeSheetRow> Rows =>
            new ReadOnlyCollection<VisioShapeSheetRow>(_rows);

        /// <summary>Finds a row by universal name.</summary>
        public VisioShapeSheetRow? FindRow(string name) =>
            _rows.FirstOrDefault(row => string.Equals(row.Name, name,
                StringComparison.OrdinalIgnoreCase));

        /// <summary>Gets or creates a named row.</summary>
        public VisioShapeSheetRow GetOrAddRow(string name) {
            VisioShapeSheetRow? row = FindRow(name);
            if (row != null) return row;
            row = new VisioShapeSheetRow(name);
            _rows.Add(row);
            return row;
        }

        internal XElement ToXElement() {
            XElement clone = new(Element);
            XElement[] existing = clone.Elements(VisioNamespace + "Row").ToArray();
            int retained = Math.Min(existing.Length, _rows.Count);
            for (int index = 0; index < retained; index++)
                existing[index].ReplaceWith(_rows[index].ToXElement());
            for (int index = retained; index < existing.Length; index++)
                existing[index].Remove();
            for (int index = retained; index < _rows.Count; index++)
                clone.Add(_rows[index].ToXElement());
            return clone;
        }

        internal IEnumerable<string> AssignedValueAddresses() {
            string section = VisioNativeCellMetadata.Step(Element);
            foreach (VisioShapeSheetRow row in _rows) {
                string identity = VisioNativeCellMetadata.Step(row.Element);
                bool replaced = identity != row.OriginalIdentity;
                foreach (VisioShapeSheetCell cell in row.Cells) {
                    if (!replaced && !cell.ValueAssigned) continue;
                    string name = VisioNativeCellMetadata.Step(cell.Element);
                    yield return string.Join("/", section, identity, name);
                    if (replaced && row.OriginalIdentity != null)
                        yield return string.Join("/", section, row.OriginalIdentity, name);
                }
            }
        }
    }
}
