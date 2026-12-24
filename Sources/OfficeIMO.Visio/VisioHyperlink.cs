using System.Xml.Linq;

namespace OfficeIMO.Visio {
    /// <summary>
    /// Represents a Visio ShapeSheet Hyperlink row on a shape or connector.
    /// Explicit cell value assignments replace imported formulas, null conditions and errors, even when unchanged.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioHyperlink {
        private string? _description, _address, _subAddress, _extraInfo, _frame, _sortKey;
        private bool _newWindow, _default, _invisible;
        private readonly HashSet<string> _assignedValues = new(StringComparer.Ordinal);

        internal static readonly string[] CellOrder = {
            "Description",
            "Address",
            "SubAddress",
            "ExtraInfo",
            "Frame",
            "NewWindow",
            "Default",
            "Invisible",
            "SortKey"
        };

        /// <summary>
        /// Initializes a new hyperlink row.
        /// </summary>
        /// <param name="address">External hyperlink address.</param>
        /// <param name="description">Display description shown by Visio.</param>
        /// <param name="subAddress">Optional internal sub-address.</param>
        public VisioHyperlink(string? address = null, string? description = null, string? subAddress = null) {
            Address = address;
            Description = description;
            SubAddress = subAddress;
        }

        /// <summary>
        /// Row name stored in the Hyperlink section. When omitted on a new row, OfficeIMO chooses
        /// an unused Row_1, Row_2, and so on, respecting explicit and inherited master row names.
        /// Explicit names must be unique within the local section; matching a master row overrides it.
        /// </summary>
        public string? RowName { get; set; }

        /// <summary>
        /// Description displayed for the hyperlink.
        /// </summary>
        public string? Description { get => _description; set => Assign(ref _description, value, "Description"); }

        /// <summary>
        /// External hyperlink address.
        /// </summary>
        public string? Address { get => _address; set => Assign(ref _address, value, "Address"); }

        /// <summary>
        /// Optional target inside the addressed document.
        /// </summary>
        public string? SubAddress { get => _subAddress; set => Assign(ref _subAddress, value, "SubAddress"); }

        /// <summary>
        /// Optional query-string style extra information.
        /// </summary>
        public string? ExtraInfo { get => _extraInfo; set => Assign(ref _extraInfo, value, "ExtraInfo"); }

        /// <summary>
        /// Optional target frame.
        /// </summary>
        public string? Frame { get => _frame; set => Assign(ref _frame, value, "Frame"); }

        /// <summary>
        /// Opens the hyperlink in a new window when supported by Visio.
        /// </summary>
        public bool NewWindow { get => _newWindow; set => Assign(ref _newWindow, value, "NewWindow"); }

        /// <summary>
        /// Marks this hyperlink as the default hyperlink for the shape.
        /// </summary>
        public bool Default { get => _default; set => Assign(ref _default, value, "Default"); }

        /// <summary>
        /// Hides the hyperlink from normal Visio hyperlink UI.
        /// </summary>
        public bool Invisible { get => _invisible; set => Assign(ref _invisible, value, "Invisible"); }

        /// <summary>
        /// Optional sort key used by Visio.
        /// </summary>
        public string? SortKey { get => _sortKey; set => Assign(ref _sortKey, value, "SortKey"); }

        internal IEnumerable<string> AssignedValues => _assignedValues;
        internal void ResetValueAssignments() => _assignedValues.Clear();
        internal void CopyValueAssignmentsFrom(VisioHyperlink source) {
            _assignedValues.Clear();
            _assignedValues.UnionWith(source._assignedValues);
            _inherits = source._inherits;
            _inheritedRowName = source._inheritedRowName;
        }

        private void Assign<T>(ref T field, T value, string cellName) {
            field = value;
            _assignedValues.Add(cellName);
            if (!PreservedKnownCells.TryGetValue(cellName, out XElement? cell)) return;
            cell.Attribute("F")?.Remove();
            cell.Attribute("E")?.Remove();
            cell.Attribute("Err")?.Remove();
        }

        internal int? RowIndex { get; set; }

        private bool _inherits;
        private string? _inheritedRowName;

        /// <summary>
        /// Whether the loaded row leaves the cell to its master and nothing was assigned to it since. A renamed row no
        /// longer matches the master's.
        /// </summary>
        internal bool IsInherited(string cellName) =>
            _inherits && RowName == _inheritedRowName && !PreservedKnownCells.ContainsKey(cellName) && !_assignedValues.Contains(cellName);

        internal void InheritFrom(VisioHyperlink source) {
            _inherits = true;
            _inheritedRowName = RowName;
            if (IsInherited("Description")) _description = source._description;
            if (IsInherited("Address")) _address = source._address;
            if (IsInherited("SubAddress")) _subAddress = source._subAddress;
            if (IsInherited("ExtraInfo")) _extraInfo = source._extraInfo;
            if (IsInherited("Frame")) _frame = source._frame;
            if (IsInherited("NewWindow")) _newWindow = source._newWindow;
            if (IsInherited("Default")) _default = source._default;
            if (IsInherited("Invisible")) _invisible = source._invisible;
            if (IsInherited("SortKey")) _sortKey = source._sortKey;
        }

        internal void KeepInheritedCells() => _inherits = false;

        internal IList<XAttribute> PreservedRowAttributes { get; } = new List<XAttribute>();

        internal IDictionary<string, XElement> PreservedKnownCells { get; } = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);

        internal IList<XElement> PreservedCells { get; } = new List<XElement>();
    }
}
