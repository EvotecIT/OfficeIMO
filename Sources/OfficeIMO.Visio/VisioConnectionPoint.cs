using System.Xml.Linq;

namespace OfficeIMO.Visio {
    /// <summary>
    /// Represents a connection point on a Visio shape.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioConnectionPoint {
        /// <summary>
        /// Initializes a new instance of the <see cref="VisioConnectionPoint"/> class.
        /// </summary>
        /// <param name="x">X coordinate relative to the shape.</param>
        /// <param name="y">Y coordinate relative to the shape.</param>
        /// <param name="dirX">Directional X component.</param>
        /// <param name="dirY">Directional Y component.</param>
        public VisioConnectionPoint(OfficeLength x, OfficeLength y, double dirX, double dirY) : this(x.ToInches(), y.ToInches(), dirX, dirY) {
        }

        internal VisioConnectionPoint(double x, double y, double dirX, double dirY) {
            XInches = x;
            YInches = y;
            _dirX = dirX;
            _dirY = dirY;
        }

        private double _dirX;
        private double _dirY;

        // Coordinates and directions set through the model, by cell name. A loaded row can leave a cell to its master,
        // so the value alone does not tell whether it was set on purpose.
        private HashSet<string>? _editedCells;

        internal bool IsCellEdited(string name) => _editedCells?.Contains(name) == true;

        private void MarkEdited(string name) => (_editedCells ??= new HashSet<string>(StringComparer.Ordinal)).Add(name);

        // Coordinates the loaded row takes from the master's formula, which follows the size of the shape.
        private Func<double>? _inheritedX, _inheritedY;

        /// <summary>Takes the coordinates the loaded row leaves to its master. A formula stays in use when the shape is resized.</summary>
        internal void InheritX(double value, Func<double>? formula) { XInches = formula?.Invoke() ?? value; _inheritedX = formula; }

        internal void InheritY(double value, Func<double>? formula) { YInches = formula?.Invoke() ?? value; _inheritedY = formula; }

        internal void InheritDirection(double? x, double? y) { _dirX = x ?? _dirX; _dirY = y ?? _dirY; }

        /// <summary>
        /// Moves the point with its resized shape. A coordinate left to the master's formula goes where the formula puts
        /// it, as when the file is opened. Any other takes the scaled value and is stored in the shape's row.
        /// </summary>
        internal void MoveWithShape(VisioShape shape, double x, double y) {
            bool loaded = HasSourceRowFor(shape);
            if (loaded && _inheritedX != null && !IsCellEdited("X")) x = _inheritedX();
            else if (x != XInches) MarkEdited("X");
            if (loaded && _inheritedY != null && !IsCellEdited("Y")) y = _inheritedY();
            else if (y != YInches) MarkEdited("Y");
            XInches = x;
            YInches = y;
        }

        internal int? SectionIndex { get; set; }

        // The loaded Connection row, so saving keeps its formulas and the cells the model does not hold (Type, AutoGen, Prompt...).
        // It is used only for the shape it was loaded with, because another shape may inherit other values from its master.
        internal XElement? SourceRow { get; set; }

        internal VisioShape? SourceShape { get; set; }

        internal int SourceMasterChanges { get; set; }

        internal bool HasSourceRowFor(VisioShape shape) =>
            SourceRow != null && SourceShape == shape && SourceMasterChanges == shape.MasterChanges;

        /// <summary>
        /// Gets or sets the X coordinate of the connection point relative to the shape.
        /// </summary>
        public OfficeLength X { get => OfficeLength.Inches(XInches); set { XInches = value.ToInches(); MarkEdited("X"); } }

        internal double XInches { get; set; }

        /// <summary>
        /// Gets or sets the Y coordinate of the connection point relative to the shape.
        /// </summary>
        public OfficeLength Y { get => OfficeLength.Inches(YInches); set { YInches = value.ToInches(); MarkEdited("Y"); } }

        internal double YInches { get; set; }

        /// <summary>
        /// Gets or sets the directional X component of the connection point.
        /// </summary>
        public double DirX { get => _dirX; set { _dirX = value; MarkEdited("DirX"); } }

        /// <summary>
        /// Gets or sets the directional Y component of the connection point.
        /// </summary>
        public double DirY { get => _dirY; set { _dirY = value; MarkEdited("DirY"); } }
    }
}
