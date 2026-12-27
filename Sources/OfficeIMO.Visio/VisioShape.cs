using System.Xml.Linq;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    /// <summary>
    /// Represents a shape on a Visio page.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed partial class VisioShape {
        internal readonly struct PreservedShapeChildEntry {
            public PreservedShapeChildEntry(XElement rawElement) {
                RawElement = new XElement(rawElement);
            }

            public PreservedShapeChildEntry(string token) {
                Token = token;
            }

            public XElement? RawElement { get; }

            public string? Token { get; }
        }

        internal List<VisioForeignResource> ForeignResources { get; } = new();

        private readonly List<VisioShape> _children = new();
        private readonly IList<VisioShape> _childCollection;

        /// <summary>
        /// Default line weight used when Visio does not specify a value.
        /// </summary>
        internal const double DefaultLineWeight = 0.0138889;

        /// <summary>
        /// Initializes a new instance of the <see cref="VisioShape"/> class with the specified identifier.
        /// </summary>
        /// <param name="id">Identifier of the shape.</param>
        internal VisioShape(string id) {
            Data = new VisioShapeDataDictionary(_shapeData);
            Id = id;
            LineWeight = DefaultLineWeight;
            Angle = 0;
            LineColor = Color.Black;
            FillColor = Color.White;
            LinePattern = 1; // Solid line
            FillPattern = 1; // Solid fill
            _childCollection = new ChildShapeCollection(this);
        }

        /// <summary>
        /// Initializes a new instance of the <see cref="VisioShape"/> class.
        /// </summary>
        /// <param name="id">Identifier of the shape.</param>
        /// <param name="pinX">X coordinate of the pin.</param>
        /// <param name="pinY">Y coordinate of the pin.</param>
        /// <param name="width">Width of the shape.</param>
        /// <param name="height">Height of the shape.</param>
        /// <param name="text">Text contained within the shape.</param>
        internal VisioShape(string id, double pinX, double pinY, double width, double height, string text) : this(id) {
            PinXInches = pinX;
            PinYInches = pinY;
            WidthInches = width;
            HeightInches = height;
            LocPinXInches = width / 2;
            LocPinYInches = height / 2;
            Text = text;
        }

        /// <summary>
        /// Identifier of the shape.
        /// </summary>
        public string Id { get; }

        /// <summary>
        /// Identifier stored in the package when different from <see cref="Id"/>.
        /// </summary>
        internal string? PersistedId { get; set; }
        internal VisioNativeCellMetadata? NativeCellMetadata { get; set; }
        internal VisioNativeStyleReferences? NativeStyleReferences { get; set; }
        /// <summary>Render-only text background inherited from the text style sheet chain; never serialized.</summary>
        internal OfficeIMO.OfficeColor? StyleSheetTextBackground { get; set; }
        internal VisioMasterFontScope? NativeFontScope { get; set; }

        // Raw parse-presence flags used by the loader so explicit zero values are
        // not mistaken for missing geometry when master defaults are applied.
        internal bool HasExplicitWidth { get; set; }

        internal bool HasExplicitHeight { get; set; }

        internal bool HasExplicitLocPinX { get; set; }

        internal bool HasExplicitLocPinY { get; set; }

        // Whether the line and fill cells are local to the shape. Setting a value marks it;
        // loading clears the marks for cells the shape inherits from its master or style,
        // so saving does not turn those resolved values into local overrides.
        internal bool HasExplicitLineWeight { get; set; }

        internal bool HasExplicitLinePattern { get; set; }

        internal bool HasExplicitLineColor { get; set; }

        internal bool HasExplicitFillPattern { get; set; }

        internal bool HasExplicitFillColor { get; set; }

        /// <summary>Makes the line and fill the shape shows its own, for when it no longer inherits them.</summary>
        internal void KeepResolvedLineAndFill() {
            HasExplicitLineWeight = HasExplicitLinePattern = HasExplicitLineColor = true;
            HasExplicitFillPattern = HasExplicitFillColor = true;
        }

        /// <summary>
        /// Gets or sets the shape name.
        /// </summary>
        public string? Name { get; set; }

        /// <summary>
        /// Gets or sets the universal name of the shape.
        /// </summary>
        public string? NameU { get; set; }

        /// <summary>
        /// Gets or sets the Visio type of the shape (for example "Group").
        /// </summary>
        public string? Type { get; internal set; }

        /// <summary>
        /// Gets or sets the master associated with the shape.
        /// </summary>
        public VisioMaster? Master {
            get => _master;
            set {
                if (_master != null && !ReferenceEquals(_master, value)) {
                    KeepLineAndFillFrom(this, _master);
                    // Loaded cells may inherit from the old master ("Inh"), so they are written from the model instead.
                    NativeFrameCells = null;
                    MasterChanges++;
                }
                _master = value;
            }
        }

        private VisioMaster? _master;

        // A shape keeps its look when it leaves its master, and so do the shapes inside it.
        private static void KeepLineAndFillFrom(VisioShape shape, VisioMaster master) {
            shape.KeepResolvedLineAndFill();
            shape.KeepInheritedRowCells();
            foreach (VisioShape child in shape.Children) if (ReferenceEquals(child.Master, master)) KeepLineAndFillFrom(child, master);
        }

        // The rows keep the values they took from the master, too.
        private void KeepInheritedRowCells() {
            foreach (VisioShapeDataRow row in ShapeDataList) row.KeepInheritedCells(Data);
            foreach (VisioUserCell cell in UserCellList) cell.KeepInheritedCells();
            foreach (VisioHyperlink link in HyperlinkList) link.KeepInheritedCells();
        }

        // Counts replaced masters. A connection row loaded before the last one is not written back, even after its point
        // was removed and added again.
        internal int MasterChanges { get; private set; }

        /// <summary>
        /// Gets the identifier of the referenced master shape when <see cref="Master"/> is defined.
        /// </summary>
        public string? MasterShapeId { get; internal set; }

        /// <summary>
        /// Gets the master shape instance referenced by <see cref="MasterShapeId"/>, if any.
        /// </summary>
        public VisioShape? MasterShape { get; internal set; }

        /// <summary>
        /// Gets the universal name of the master.
        /// </summary>
        public string? MasterNameU => Master?.NameU ?? NameU;

        /// <summary>
        /// Gets or sets the X coordinate of the pin.
        /// </summary>
        internal double PinXInches { get; set; }

        /// <summary>
        /// Gets or sets the Y coordinate of the pin.
        /// </summary>
        internal double PinYInches { get; set; }

        /// <summary>
        /// Gets or sets the width of the shape.
        /// </summary>
        internal double WidthInches { get; set; }

        /// <summary>
        /// Gets or sets the height of the shape.
        /// </summary>
        internal double HeightInches { get; set; }

        // Native line weight in inches; the public form is StrokeWidth.
        internal double LineWeight { get => _lineWeight; set { _lineWeight = value; HasExplicitLineWeight = true; IsHairline = false; } }
        private double _lineWeight;

        /// <summary>
        /// Gets or sets the X coordinate of the local pin.
        /// </summary>
        internal double LocPinXInches { get => _locPinX; set { _locPinX = value; HasExplicitLocPinX = true; } }
        private double _locPinX;

        /// <summary>
        /// Gets or sets the Y coordinate of the local pin.
        /// </summary>
        internal double LocPinYInches { get => _locPinY; set { _locPinY = value; HasExplicitLocPinY = true; } }
        private double _locPinY;

        // Native Angle cell in radians, counterclockwise; the public form is Rotation.
        internal double Angle { get; set; }

        /// <summary>
        /// Gets or sets the text contained in the shape.
        /// </summary>
        public string? Text { get; set; }

        /// <summary>Transforms the stored shape text while preserving all shape and text formatting.</summary>
        public VisioShape TransformTextCase(OfficeIMO.Drawing.OfficeTextCase textCase, System.Globalization.CultureInfo? culture = null) {
            if (Text != null) Text = OfficeIMO.Drawing.OfficeTextCaseTransformer.Apply(Text, textCase, culture);
            return this;
        }

        /// <summary>
        /// Gets or sets whole-shape text formatting.
        /// </summary>
        public VisioTextStyle? TextStyle { get; set; }
        
        // Native LineColor cell; the public form is StrokeColor.
        internal Color LineColor { get => _lineColor; set { _lineColor = value.Resolve(OfficeTheme.Default); HasExplicitLineColor = true; } }
        private Color _lineColor;
        
        /// <summary>
        /// Fill color of the shape.
        /// </summary>
        public Color FillColor { get => _fillColor; set { _fillColor = value.Resolve(OfficeTheme.Default); HasExplicitFillColor = true; } }
        private Color _fillColor;
        
        // Native LinePattern cell (0 = no line); the public forms are StrokeDashStyle and NativeLinePattern.
        internal int LinePattern { get => _linePattern; set { _linePattern = value; HasExplicitLinePattern = true; } }
        private int _linePattern;
        
        /// <summary>
        /// Fill pattern (0=None, 1=Solid, etc.).
        /// </summary>
        public int FillPattern { get => _fillPattern; set { _fillPattern = value; HasExplicitFillPattern = true; } }
        private int _fillPattern;

        /// <summary>
        /// Parent shape when part of a group hierarchy.
        /// </summary>
        public VisioShape? Parent { get; internal set; }

        internal VisioPage? OwnerPage { get; private set; }

        /// <summary>
        /// Child shapes when this shape represents a group. Add children with <see cref="AddChild"/> and remove them with <see cref="Remove"/>.
        /// </summary>
        public IReadOnlyList<VisioShape> Children => _children.AsReadOnly();

        // Ownership-tracking view used by the engine while it builds and edits groups.
        internal IList<VisioShape> ChildList => _childCollection;

        private readonly List<VisioConnectionPoint> _connectionPoints = new List<VisioConnectionPoint>();

        /// <summary>
        /// Connection points associated with the shape.
        /// </summary>
        public IReadOnlyList<VisioConnectionPoint> ConnectionPoints => _connectionPoints;

        internal List<VisioConnectionPoint> ConnectionPointList => _connectionPoints;

        /// <summary>Adds a connection point at the end, or at <paramref name="index"/>.</summary>
        /// <param name="point">The connection point to add.</param>
        /// <param name="index">Zero-based position, or null to append.</param>
        /// <returns>The added connection point.</returns>
        [PowerForge.Fluent.FluentMutator("ConnectionPoint")]
        public VisioConnectionPoint AddConnectionPoint(VisioConnectionPoint point, int? index = null) => VisioChildList.Add(_connectionPoints, point, index, nameof(point));

        /// <summary>Removes a connection point.</summary>
        /// <returns>True when the connection point was found and removed.</returns>
        public bool RemoveConnectionPoint(VisioConnectionPoint point) => VisioChildList.Remove(_connectionPoints, point, nameof(point));

        /// <summary>
        /// Page layer names this shape belongs to.
        /// </summary>
        public VisioLayerNameCollection LayerNames { get; } = new VisioLayerNameCollection();

        /// <summary>
        /// Hyperlinks attached to this shape.
        /// </summary>
        public IReadOnlyList<VisioHyperlink> Hyperlinks => HyperlinkList.AsReadOnly();

        internal List<VisioHyperlink> HyperlinkList { get; } = new List<VisioHyperlink>();

        private readonly List<VisioUserCell> _userCells = new List<VisioUserCell>();

        /// <summary>
        /// User-defined ShapeSheet cells attached to this shape. Use <see cref="SetUserCell"/> to add or change one.
        /// </summary>
        public IReadOnlyList<VisioUserCell> UserCells => _userCells;

        internal List<VisioUserCell> UserCellList => _userCells;

        /// <summary>Removes a user-defined cell.</summary>
        /// <returns>True when the cell was found and removed.</returns>
        public bool RemoveUserCell(VisioUserCell cell) => VisioChildList.Remove(_userCells, cell, nameof(cell));

        private readonly List<VisioShapeDataRow> _shapeData = new List<VisioShapeDataRow>();

        /// <summary>
        /// Visio Shape Data rows attached to this shape. Use <see cref="SetShapeData"/> to set a value by row name.
        /// </summary>
        public IReadOnlyList<VisioShapeDataRow> ShapeData => _shapeData;

        internal List<VisioShapeDataRow> ShapeDataList => _shapeData;

        /// <summary>Adds a Shape Data row at the end, or at <paramref name="index"/>.</summary>
        /// <param name="row">The row to add.</param>
        /// <param name="index">Zero-based position, or null to append.</param>
        /// <returns>The added row.</returns>
        public VisioShapeDataRow AddShapeData(VisioShapeDataRow row, int? index = null) => VisioChildList.Add(_shapeData, row, index, nameof(row));

        /// <summary>Removes a Shape Data row and its value.</summary>
        /// <param name="row">The row to remove.</param>
        /// <returns>True when the row was found and removed.</returns>
        public bool RemoveShapeData(VisioShapeDataRow row) {
            if (!VisioChildList.Remove(_shapeData, row, nameof(row))) return false;
            // The row can be added again after the shape got another master, so it keeps its values as its own.
            row.KeepInheritedCells(Data);
            if (!_shapeData.Any(other => string.Equals(other.Name, row.Name, StringComparison.Ordinal))) Data.Remove(row.Name);
            return true;
        }

        // Value mirror of the Shape Data section, including rows read without a typed row.
        internal IDictionary<string, string> Data { get; }

        /// <summary>
        /// Visio ShapeSheet protection cells controlling interactive editing in Visio.
        /// </summary>
        public VisioProtection Protection { get; } = new VisioProtection();

        /// <summary>
        /// Gets or sets the shape-level placement style Visio uses during page layout.
        /// </summary>
        public VisioPlacementStyle? PlacementStyle { get; set; }

        /// <summary>
        /// Gets or sets how Visio may flip or rotate this shape during page layout.
        /// </summary>
        public VisioPlacementFlip? PlacementFlip { get; set; }

        /// <summary>
        /// Gets or sets whether this shape moves away when another placeable shape is dropped nearby.
        /// </summary>
        public VisioShapePlowCode? PlowCode { get; set; }

        /// <summary>
        /// Gets or sets whether other placeable shapes may be placed on top of this shape during layout.
        /// </summary>
        public bool? AllowPlacementOnTop { get; set; }

        /// <summary>
        /// Gets or sets whether connectors may route horizontally through this shape.
        /// </summary>
        public bool? AllowHorizontalConnectorRoutingThrough { get; set; }

        /// <summary>
        /// Gets or sets whether connectors may route vertically through this shape.
        /// </summary>
        public bool? AllowVerticalConnectorRoutingThrough { get; set; }

        /// <summary>
        /// Gets or sets whether this shape may split other splittable shapes.
        /// </summary>
        public bool? CanSplitShapes { get; set; }

        /// <summary>
        /// Gets or sets whether this shape can be split by another shape.
        /// </summary>
        public bool? CanBeSplit { get; set; }

        /// <summary>
        /// Shape identifiers this shape contains when it is used as a container.
        /// </summary>
        public IReadOnlyList<string> ContainerMemberIds => ContainerMemberIdList;

        internal List<string> ContainerMemberIdList { get; } = new List<string>();

        /// <summary>
        /// Container shape identifiers this shape belongs to.
        /// </summary>
        public IReadOnlyList<string> ContainerOwnerIds => ContainerOwnerIdList;

        internal List<string> ContainerOwnerIdList { get; } = new List<string>();

        /// <summary>
        /// Gets whether this shape is marked as a Visio container.
        /// </summary>
        public bool IsContainer =>
            string.Equals(GetUserCellValue("msvStructureType"), "Container", StringComparison.OrdinalIgnoreCase);

        /// <summary>
        /// Gets whether this shape is marked as an OfficeIMO callout or annotation.
        /// </summary>
        public bool IsCallout =>
            string.Equals(GetUserCellValue(VisioSemanticUserCells.Kind), VisioSemanticUserCells.CalloutKind, StringComparison.OrdinalIgnoreCase);

        /// <summary>
        /// Gets whether this shape is marked as a background surface such as a region, zone, lane, or band.
        /// </summary>
        public bool IsBackgroundSurface =>
            IsBackgroundSurfaceKind(GetUserCellValue(VisioSemanticUserCells.Kind));

        /// <summary>
        /// Gets whether this shape is marked as a generated diagram adornment such as a title, legend item, or zone caption.
        /// </summary>
        public bool IsDiagramAdornment =>
            string.Equals(GetUserCellValue(VisioSemanticUserCells.Kind), VisioSemanticUserCells.DiagramAdornmentKind, StringComparison.OrdinalIgnoreCase);

        /// <summary>
        /// Gets the target shape identifier for an OfficeIMO callout, if available.
        /// </summary>
        public string? CalloutTargetId => GetUserCellValue(VisioSemanticUserCells.CalloutTargetId);

        internal IList<int> LayerIndexes { get; } = new List<int>();

        internal VisioLayerMembership? NativeLayerMembership { get; set; }

        internal string? RelationshipsValue { get; set; }

        internal string? RelationshipsFormula { get; set; }

        /// <summary>
        /// Geometry sections captured from a loaded package so custom shape outlines can be preserved on save.
        /// </summary>
        internal IList<XElement> PreservedGeometrySections { get; } = new List<XElement>();

        internal IList<XElement> PreservedCellElements { get; } = new List<XElement>();

        /// <summary>Entries for shapes of the master this group leaves out.</summary>
        internal IList<XElement> DeletedChildElements { get; } = new List<XElement>();

        internal IList<XElement> PreservedNonGeometrySections { get; } = new List<XElement>();

        internal IList<PreservedShapeChildEntry> PreservedShapeChildren { get; } = new List<PreservedShapeChildEntry>();

        internal XElement? PreservedTextElement { get; set; }

        internal string? PreservedTextValue { get; set; }

        internal bool HasInheritedText { get; set; }

        internal bool HasModeledCharSection { get; set; }

        internal bool HasModeledParaSection { get; set; }

        internal VisioTextSectionSource? CharacterSectionSource { get; set; }

        internal VisioTextSectionSource? ParagraphSectionSource { get; set; }

        // Loaded transform and text-block cells with a formula, unit or other native attribute, by cell name.
        internal Dictionary<string, XElement>? NativeFrameCells { get; set; }

        internal IList<XElement> PreservedDataRows { get; } = new List<XElement>();

        internal string ShapeDataSectionName { get; set; } = "Prop";


        /// <summary>
        /// Adds a hyperlink to this shape.
        /// </summary>
        /// <param name="address">External hyperlink address.</param>
        /// <param name="description">Optional display description.</param>
        /// <param name="subAddress">Optional internal sub-address.</param>
        /// <returns>The created hyperlink row.</returns>
        public VisioHyperlink AddHyperlink(string address, string? description = null, string? subAddress = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(address);

            VisioHyperlink hyperlink = new(address, description, subAddress);
            HyperlinkList.Add(hyperlink);
            return hyperlink;
        }

        /// <summary>
        /// Adds a hyperlink to this shape.
        /// </summary>
        /// <param name="address">External hyperlink address.</param>
        /// <param name="description">Optional display description.</param>
        /// <param name="subAddress">Optional internal sub-address.</param>
        /// <returns>The created hyperlink row.</returns>
        public VisioHyperlink AddHyperlink(Uri address, string? description = null, string? subAddress = null) {
            ArgumentNullException.ThrowIfNull(address);

            return AddHyperlink(address.ToString(), description, subAddress);
        }

        /// <summary>
        /// Adds an internal hyperlink to another page in the same Visio document.
        /// </summary>
        /// <param name="pageName">Target page name.</param>
        /// <param name="description">Optional display description.</param>
        /// <returns>The created hyperlink row.</returns>
        public VisioHyperlink AddPageHyperlink(string pageName, string? description = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(pageName);

            VisioHyperlink hyperlink = new(null, description, pageName);
            HyperlinkList.Add(hyperlink);
            return hyperlink;
        }

        /// <summary>
        /// Finds a user-defined ShapeSheet cell by row name.
        /// </summary>
        /// <param name="name">User cell row name.</param>
        public VisioUserCell? FindUserCell(string name) {
            ArgumentException.ThrowIfNullOrWhiteSpace(name);

            foreach (VisioUserCell cell in UserCells) {
                if (string.Equals(cell.Name, name, StringComparison.OrdinalIgnoreCase)) {
                    return cell;
                }
            }

            return null;
        }

        /// <summary>
        /// Gets a user-defined ShapeSheet cell value by row name.
        /// </summary>
        /// <param name="name">User cell row name.</param>
        public string? GetUserCellValue(string name) {
            return FindUserCell(name)?.Value;
        }

        /// <summary>
        /// Sets or creates a user-defined ShapeSheet cell.
        /// </summary>
        /// <param name="name">User cell row name.</param>
        /// <param name="value">Value cell contents.</param>
        /// <param name="unit">Optional unit.</param>
        /// <param name="formula">Optional ShapeSheet formula.</param>
        /// <param name="prompt">Optional prompt.</param>
        public VisioUserCell SetUserCell(string name, string? value, string? unit = null, string? formula = null, string? prompt = null) {
            VisioUserCell? cell = FindUserCell(name);
            if (cell == null) {
                cell = new VisioUserCell(name);
                _userCells.Add(cell);
            }

            cell.Value = value;
            cell.Unit = unit;
            cell.Formula = formula;
            cell.Prompt = prompt;
            return cell;
        }

        /// <summary>
        /// Finds a Shape Data row by row name.
        /// </summary>
        /// <param name="name">Shape Data row name.</param>
        public VisioShapeDataRow? FindShapeData(string name) {
            ArgumentException.ThrowIfNullOrWhiteSpace(name);

            foreach (VisioShapeDataRow row in ShapeData) {
                if (string.Equals(row.Name, name, StringComparison.OrdinalIgnoreCase)) {
                    return row;
                }
            }

            return null;
        }

        /// <summary>
        /// Gets a Shape Data value by row name.
        /// </summary>
        /// <param name="name">Shape Data row name.</param>
        public string? GetShapeDataValue(string name) {
            VisioShapeDataRow? row = FindShapeData(name);
            if (row != null) {
                if (Data.TryGetValue(row.Name, out string? current) &&
                    !string.Equals(current, row.MirroredDataValue, StringComparison.Ordinal) &&
                    !string.Equals(current, row.Value, StringComparison.Ordinal)) {
                    return current;
                }

                return row.Value;
            }

            return Data.TryGetValue(name, out string? value) ? value : null;
        }

        /// <summary>
        /// Sets or creates a Shape Data row.
        /// </summary>
        /// <param name="name">Shape Data row name.</param>
        /// <param name="value">Shape Data value.</param>
        /// <param name="label">Optional label shown in Visio's Shape Data window.</param>
        /// <param name="type">Optional Shape Data type.</param>
        /// <param name="prompt">Optional help prompt.</param>
        /// <param name="format">Optional format picture or list values.</param>
        public VisioShapeDataRow SetShapeData(string name, string? value, string? label = null, VisioShapeDataType? type = null, string? prompt = null, string? format = null) {
            VisioShapeDataRow? row = FindShapeData(name);
            if (row == null) {
                row = new VisioShapeDataRow(name);
                _shapeData.Add(row);
            }

            row.Value = value ?? string.Empty;
            row.ClearValueFormula();

            if (label != null) row.Label = label;
            if (type.HasValue) row.Type = type.Value;
            if (prompt != null) row.Prompt = prompt;
            if (format != null) row.Format = format;

            string dataKey = row.Name;
            if (value != null) {
                Data[dataKey] = value;
                row.MirroredDataValue = value;
            } else {
                Data.Remove(dataKey);
                row.MirroredDataValue = null;
            }

            if (!string.Equals(dataKey, name, StringComparison.Ordinal)) {
                Data.Remove(name);
            }

            return row;
        }

        /// <summary>
        /// Configures ShapeSheet protection cells for this shape.
        /// </summary>
        /// <param name="configure">Protection configuration delegate.</param>
        public VisioShape Protect(Action<VisioProtection> configure) {
            ArgumentNullException.ThrowIfNull(configure);

            configure(Protection);
            return this;
        }

        /// <summary>
        /// Locks or unlocks this shape's size.
        /// </summary>
        public VisioShape LockSize(bool locked = true) {
            Protection.Size(locked);
            return this;
        }

        /// <summary>
        /// Locks or unlocks this shape's position.
        /// </summary>
        public VisioShape LockPosition(bool locked = true) {
            Protection.Position(locked);
            return this;
        }

        /// <summary>
        /// Clears explicit ShapeSheet protection cells from this shape.
        /// </summary>
        public VisioShape ClearProtection() {
            Protection.Clear();
            return this;
        }

        /// <summary>
        /// Clears explicit Shape Layout override cells from this shape.
        /// </summary>
        public VisioShape ClearLayoutPolicy() {
            PlacementStyle = null;
            PlacementFlip = null;
            PlowCode = null;
            AllowPlacementOnTop = null;
            AllowHorizontalConnectorRoutingThrough = null;
            AllowVerticalConnectorRoutingThrough = null;
            CanSplitShapes = null;
            CanBeSplit = null;
            return this;
        }

        /// <summary>
        /// Recursively searches the shape hierarchy for a shape with the provided identifier.
        /// </summary>
        /// <param name="id">Identifier to locate.</param>
        /// <returns>The matching shape when found; otherwise <c>null</c>.</returns>
        public VisioShape? FindDescendantById(string id) {
            if (Id == id) {
                return this;
            }

            foreach (VisioShape child in Children) {
                VisioShape? result = child.FindDescendantById(id);
                if (result != null) {
                    return result;
                }
            }

            return null;
        }

        /// <summary>
        /// Ensures the shape has four side connection points (Left, Right, Bottom, Top).
        /// If they already exist (>=4), nothing is added.
        /// Internal: users should not call this; side points are added automatically
        /// by the connector API when explicit sides are requested.
        /// </summary>
        internal void EnsureSideConnectionPoints() {
            if (ConnectionPoints.Count >= 4) return;
            _connectionPoints.Add(new VisioConnectionPoint(0,       HeightInches / 2,  1, 0));   // Left
            _connectionPoints.Add(new VisioConnectionPoint(WidthInches,   HeightInches / 2, -1, 0));   // Right
            _connectionPoints.Add(new VisioConnectionPoint(WidthInches/2, 0,           0, 1));   // Bottom
            _connectionPoints.Add(new VisioConnectionPoint(WidthInches/2, HeightInches,      0,-1));   // Top
        }

        internal VisioConnectionPoint EnsureSideConnectionPoint(VisioSide side) {
            foreach (VisioConnectionPoint point in ConnectionPoints) {
                if (MatchesSide(point, side)) {
                    return point;
                }
            }

            VisioConnectionPoint created = side switch {
                VisioSide.Left => new VisioConnectionPoint(0, HeightInches / 2, 1, 0),
                VisioSide.Right => new VisioConnectionPoint(WidthInches, HeightInches / 2, -1, 0),
                VisioSide.Bottom => new VisioConnectionPoint(WidthInches / 2, 0, 0, 1),
                VisioSide.Top => new VisioConnectionPoint(WidthInches / 2, HeightInches, 0, -1),
                _ => throw new ArgumentOutOfRangeException(nameof(side))
            };
            _connectionPoints.Add(created);
            return created;
        }

        internal void NormalizeDescendantParentLinks() {
            foreach (VisioShape child in _children) {
                child.Parent = this;
                child.NormalizeDescendantParentLinks();
            }
        }

        internal void SetOwnerPage(VisioPage? page) {
            OwnerPage = page;
            for (int index = 0; index < _children.Count; index++) {
                _children[index].SetOwnerPage(page);
            }
        }

        internal bool ContainsInHierarchy(VisioShape candidate) {
            if (ReferenceEquals(this, candidate)) {
                return true;
            }

            foreach (VisioShape child in _children) {
                if (child.ContainsInHierarchy(candidate)) {
                    return true;
                }
            }

            return false;
        }

        private void PrepareChildForParent(VisioShape child, VisioShape? ignoredChild = null) {
            ArgumentNullException.ThrowIfNull(child);

            if (ReferenceEquals(child, this)) {
                throw new InvalidOperationException("A shape cannot be added as a child of itself.");
            }

            if (_children.Contains(child)) {
                throw new InvalidOperationException("The shape is already a child of this parent.");
            }

            if (child.ContainsInHierarchy(this)) {
                throw new InvalidOperationException("Adding this child would create a cycle in the shape hierarchy.");
            }

            if (child.Parent != null && !ReferenceEquals(child.Parent, this)) {
                throw new InvalidOperationException("The shape already belongs to another parent. Remove it from the current parent before reusing it.");
            }

            OwnerPage?.PrepareNestedShapeForPage(child, ignoredChild);

            child.Parent = this;
            child.NormalizeDescendantParentLinks();
        }

        private void AttachChild(VisioShape child) {
            if (OwnerPage != null) {
                OwnerPage.AttachNestedShapeTree(child);
            }
        }

        private void DetachChild(VisioShape child) {
            OwnerPage?.DetachNestedShapeTree(child);
            if (ReferenceEquals(child.Parent, this)) {
                child.Parent = null;
            }
        }

        private bool MatchesSide(VisioConnectionPoint point, VisioSide side) {
            const double tolerance = 1e-9;
            return side switch {
                VisioSide.Left =>
                    Math.Abs(point.XInches) <= tolerance &&
                    Math.Abs(point.YInches - HeightInches / 2) <= tolerance &&
                    Math.Abs(point.DirX - 1) <= tolerance &&
                    Math.Abs(point.DirY) <= tolerance,
                VisioSide.Right =>
                    Math.Abs(point.XInches - WidthInches) <= tolerance &&
                    Math.Abs(point.YInches - HeightInches / 2) <= tolerance &&
                    Math.Abs(point.DirX + 1) <= tolerance &&
                    Math.Abs(point.DirY) <= tolerance,
                VisioSide.Bottom =>
                    Math.Abs(point.XInches - WidthInches / 2) <= tolerance &&
                    Math.Abs(point.YInches) <= tolerance &&
                    Math.Abs(point.DirX) <= tolerance &&
                    Math.Abs(point.DirY - 1) <= tolerance,
                VisioSide.Top =>
                    Math.Abs(point.XInches - WidthInches / 2) <= tolerance &&
                    Math.Abs(point.YInches - HeightInches) <= tolerance &&
                    Math.Abs(point.DirX) <= tolerance &&
                    Math.Abs(point.DirY + 1) <= tolerance,
                _ => false
            };
        }

        /// <summary>
        /// Transforms a point from the shape's local coordinate system to the page coordinate system.
        /// </summary>
        /// <param name="x">X coordinate of the point relative to the shape's local coordinate system.</param>
        /// <param name="y">Y coordinate of the point relative to the shape's local coordinate system.</param>
        /// <returns>The point's page position, measured from the page's left and bottom edges, including reflections and every containing group.</returns>
        /// <exception cref="System.IO.InvalidDataException">A native reflection has neither a finite cache nor a constant numeric formula.</exception>
        public (OfficeLength X, OfficeLength Y) GetAbsolutePoint(OfficeLength x, OfficeLength y) {
            (double pageX, double pageY) = GetAbsolutePointInches(x.ToInches(), y.ToInches());
            return (OfficeLength.Inches(pageX), OfficeLength.Inches(pageY));
        }

        internal (double X, double Y) GetAbsolutePointInches(double x, double y) {
            OfficeIMO.Drawing.OfficePoint point = VisioNativeShapeTransform.Create(this).PagePoint(x, y);
            return (point.X, point.Y);
        }

        /// <summary>
        /// Computes the absolute bounds of the shape on the page.
        /// </summary>
        internal (double Left, double Bottom, double Right, double Top) GetBoundsInches() {
            var bounds = VisioNativeShapeTransform.Create(this).Matrix.TransformRectangleBounds(0, 0, WidthInches, HeightInches);
            return (bounds.Left, bounds.Top, bounds.Right, bounds.Bottom);
        }

        private static bool IsBackgroundSurfaceKind(string? kind) {
            return string.Equals(kind, VisioSemanticUserCells.BackgroundSurfaceKind, StringComparison.OrdinalIgnoreCase)
                || string.Equals(kind, VisioSemanticUserCells.SwimlaneLaneHeaderKind, StringComparison.OrdinalIgnoreCase)
                || string.Equals(kind, VisioSemanticUserCells.SwimlaneLaneKind, StringComparison.OrdinalIgnoreCase)
                || string.Equals(kind, VisioSemanticUserCells.SwimlanePhaseKind, StringComparison.OrdinalIgnoreCase);
        }

        private sealed class ChildShapeCollection : IList<VisioShape> {
            private readonly VisioShape _owner;

            public ChildShapeCollection(VisioShape owner) {
                _owner = owner;
            }

            public VisioShape this[int index] {
                get => _owner._children[index];
                set {
                    VisioShape existing = _owner._children[index];
                    if (ReferenceEquals(existing, value)) {
                        return;
                    }

                    _owner.PrepareChildForParent(value, existing);
                    try {
                        _owner._children[index] = value;
                    } catch {
                        _owner.DetachChild(value);
                        throw;
                    }

                    _owner.DetachChild(existing);
                    _owner.AttachChild(value);
                }
            }

            public int Count => _owner._children.Count;

            public bool IsReadOnly => false;

            public void Add(VisioShape item) {
                _owner.PrepareChildForParent(item);
                _owner._children.Add(item);
                _owner.AttachChild(item);
            }

            public void Clear() {
                foreach (VisioShape child in _owner._children) {
                    _owner.DetachChild(child);
                }

                _owner._children.Clear();
            }

            public bool Contains(VisioShape item) => _owner._children.Contains(item);

            public void CopyTo(VisioShape[] array, int arrayIndex) => _owner._children.CopyTo(array, arrayIndex);

            public IEnumerator<VisioShape> GetEnumerator() => _owner._children.GetEnumerator();

            public int IndexOf(VisioShape item) => _owner._children.IndexOf(item);

            public void Insert(int index, VisioShape item) {
                _owner.PrepareChildForParent(item);
                _owner._children.Insert(index, item);
                _owner.AttachChild(item);
            }

            public bool Remove(VisioShape item) {
                bool removed = _owner._children.Remove(item);
                if (removed) {
                    _owner.DetachChild(item);
                }

                return removed;
            }

            public void RemoveAt(int index) {
                VisioShape child = _owner._children[index];
                _owner._children.RemoveAt(index);
                _owner.DetachChild(child);
            }

            System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
        }
    }
}
