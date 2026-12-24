using System.Xml.Linq;

namespace OfficeIMO.Visio {
    /// <summary>
    /// Represents one row in the Visio ShapeSheet Shape Data (Prop) section.
    /// Explicit assignments to string values replace imported native null conditions, even when unchanged.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioShapeDataRow {
        private string? _value, _label, _prompt, _format, _sortKey, _calendar, _langId;
        private readonly HashSet<string> _assignedValues = new(StringComparer.Ordinal);
        /// <summary>
        /// Initializes a new Shape Data row.
        /// </summary>
        /// <param name="name">ShapeSheet row name.</param>
        /// <param name="value">Initial value.</param>
        public VisioShapeDataRow(string name, string? value = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(name);

            Name = name;
            Value = value;
        }

        /// <summary>ShapeSheet row name.</summary>
        public string Name { get; }

        /// <summary>Shape data value.</summary>
        public string? Value { get => _value; set => Assign(ref _value, value, "Value"); }

        /// <summary>Optional value unit.</summary>
        public string? ValueUnit { get => _valueUnit; set => Assign(ref _valueUnit, value, "Value"); }
        private string? _valueUnit;

        /// <summary>Optional value formula.</summary>
        public string? ValueFormula { get => _valueFormula; set => Assign(ref _valueFormula, value, "Value"); }
        private string? _valueFormula;

        /// <summary>Label shown in the Visio Shape Data window.</summary>
        public string? Label { get => _label; set => Assign(ref _label, value, "Label"); }

        /// <summary>Optional label formula.</summary>
        public string? LabelFormula { get => _labelFormula; set => Assign(ref _labelFormula, value, "Label"); }
        private string? _labelFormula;

        /// <summary>Prompt shown as help text in the Visio Shape Data window.</summary>
        public string? Prompt { get => _prompt; set => Assign(ref _prompt, value, "Prompt"); }

        /// <summary>Optional prompt formula.</summary>
        public string? PromptFormula { get => _promptFormula; set => Assign(ref _promptFormula, value, "Prompt"); }
        private string? _promptFormula;

        /// <summary>Shape data type.</summary>
        public VisioShapeDataType? Type { get => _type; set { _type = value; _assignedValues.Add("Type"); } }
        private VisioShapeDataType? _type;

        /// <summary>Optional type formula.</summary>
        public string? TypeFormula { get => _typeFormula; set => Assign(ref _typeFormula, value, "Type"); }
        private string? _typeFormula;

        /// <summary>Format picture or list items, depending on the shape data type.</summary>
        public string? Format { get => _format; set => Assign(ref _format, value, "Format"); }

        /// <summary>Optional format formula.</summary>
        public string? FormatFormula { get => _formatFormula; set => Assign(ref _formatFormula, value, "Format"); }
        private string? _formatFormula;

        /// <summary>Sort key used by Visio's Shape Data window.</summary>
        public string? SortKey { get => _sortKey; set => Assign(ref _sortKey, value, "SortKey"); }

        /// <summary>Optional sort key formula.</summary>
        public string? SortKeyFormula { get => _sortKeyFormula; set => Assign(ref _sortKeyFormula, value, "SortKey"); }
        private string? _sortKeyFormula;

        /// <summary>Whether the data row is hidden in the Shape Data window.</summary>
        public bool? Invisible { get => _invisible; set { _invisible = value; _assignedValues.Add("Invisible"); } }
        private bool? _invisible;

        /// <summary>Optional invisible formula.</summary>
        public string? InvisibleFormula { get => _invisibleFormula; set => Assign(ref _invisibleFormula, value, "Invisible"); }
        private string? _invisibleFormula;

        /// <summary>Whether Visio asks for this value when the shape is created, copied, or duplicated.</summary>
        public bool? Verify { get => _verify; set { _verify = value; _assignedValues.Add("Verify"); } }
        private bool? _verify;

        /// <summary>Optional verify formula.</summary>
        public string? VerifyFormula { get => _verifyFormula; set => Assign(ref _verifyFormula, value, "Verify"); }
        private string? _verifyFormula;

        /// <summary>Whether this row is linked to an external data recordset.</summary>
        public bool? DataLinked { get => _dataLinked; set { _dataLinked = value; _assignedValues.Add("DataLinked"); } }
        private bool? _dataLinked;

        /// <summary>Optional data-linked formula.</summary>
        public string? DataLinkedFormula { get => _dataLinkedFormula; set => Assign(ref _dataLinkedFormula, value, "DataLinked"); }
        private string? _dataLinkedFormula;

        /// <summary>Calendar type used for date values.</summary>
        public string? Calendar { get => _calendar; set => Assign(ref _calendar, value, "Calendar"); }

        /// <summary>Optional calendar formula.</summary>
        public string? CalendarFormula { get => _calendarFormula; set => Assign(ref _calendarFormula, value, "Calendar"); }
        private string? _calendarFormula;

        /// <summary>Language identifier used for the value.</summary>
        public string? LangId { get => _langId; set => Assign(ref _langId, value, "LangID"); }

        internal IEnumerable<string> AssignedValues => _assignedValues;
        internal void ResetValueAssignments() => _assignedValues.Clear();
        internal void CopyValueAssignmentsFrom(VisioShapeDataRow source) {
            _assignedValues.Clear();
            _assignedValues.UnionWith(source._assignedValues);
            InheritedCells = source.InheritedCells;
        }

        /// <summary>
        /// Makes the cells the row took from the master its own when <paramref name="data"/> belongs to the shape they were
        /// inherited for. They stay listed, so one that is cleared is still written empty.
        /// </summary>
        internal void KeepInheritedCells(IDictionary<string, string> data) {
            if (ReferenceEquals(InheritedFor, data)) InheritedFor = null;
        }

        private void Assign(ref string? field, string? value, string cellName) {
            field = value;
            _assignedValues.Add(cellName);
        }

        /// <summary>Optional language identifier formula.</summary>
        public string? LangIdFormula { get => _langIdFormula; set => Assign(ref _langIdFormula, value, "LangID"); }
        private string? _langIdFormula;

        internal void MarkValueAssigned() => _assignedValues.Add("Value");

        // A copy rebinds references without changing the source cell's meaning.
        internal void RemapFormulas(IReadOnlyDictionary<string, string> ids) {
            _valueFormula = VisioShapeFormulaReferences.Rewrite(_valueFormula, ids);
            _labelFormula = VisioShapeFormulaReferences.Rewrite(_labelFormula, ids);
            _promptFormula = VisioShapeFormulaReferences.Rewrite(_promptFormula, ids);
            _typeFormula = VisioShapeFormulaReferences.Rewrite(_typeFormula, ids);
            _formatFormula = VisioShapeFormulaReferences.Rewrite(_formatFormula, ids);
            _sortKeyFormula = VisioShapeFormulaReferences.Rewrite(_sortKeyFormula, ids);
            _invisibleFormula = VisioShapeFormulaReferences.Rewrite(_invisibleFormula, ids);
            _verifyFormula = VisioShapeFormulaReferences.Rewrite(_verifyFormula, ids);
            _dataLinkedFormula = VisioShapeFormulaReferences.Rewrite(_dataLinkedFormula, ids);
            _calendarFormula = VisioShapeFormulaReferences.Rewrite(_calendarFormula, ids);
            _langIdFormula = VisioShapeFormulaReferences.Rewrite(_langIdFormula, ids);
        }

        internal string? LoadedValue { get; set; }

        internal string? MirroredDataValue { get; set; }

        internal int? RowIndex { get; set; }

        /// <summary>The value of each cell the loaded row left to its master.</summary>
        internal IReadOnlyDictionary<string, string>? InheritedCells { get; set; }

        // The data of the shape the cells were inherited for. The same row added to another shape writes them there.
        internal IDictionary<string, string>? InheritedFor { get; set; }

        internal void ClearValueFormula() {
            ValueFormula = null;
            if (!PreservedKnownCells.TryGetValue("Value", out XElement? cell)) return;
            cell.Attribute("F")?.Remove();
            cell.Attribute("E")?.Remove();
            cell.Attribute("Err")?.Remove();
        }

        internal IList<XAttribute> PreservedRowAttributes { get; } = new List<XAttribute>();

        internal IDictionary<string, XElement> PreservedKnownCells { get; } = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);

        internal IList<string> PreservedCellOrder { get; } = new List<string>();

        internal IList<XElement> PreservedCells { get; } = new List<XElement>();

        internal static readonly string[] CellOrder = {
            "Value",
            "Label",
            "Prompt",
            "Type",
            "Format",
            "SortKey",
            "Invisible",
            "Verify",
            "DataLinked",
            "Calendar",
            "LangID"
        };
    }
}
