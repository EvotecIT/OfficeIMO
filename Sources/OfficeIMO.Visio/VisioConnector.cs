using System.Globalization;
using System.Xml.Linq;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    /// <summary>
    /// Connects attached shapes or free page points.
    /// </summary>
    public sealed partial class VisioConnector {
        internal List<VisioForeignResource> ForeignResources { get; } = new();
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

        internal VisioConnector(VisioShape from, VisioShape to) : this(GetNextId(from, to), from, to) {
            HasAutomaticId = true;
        }

        internal VisioConnector(string id, VisioShape from, VisioShape to) {
            Data = new VisioShapeDataDictionary(_shapeData);
            Id = id;
            From = from ?? throw new ArgumentNullException(nameof(from));
            To = to ?? throw new ArgumentNullException(nameof(to));
            LineColor = Color.Black;
            LineWeight = 0.0138889;
            LinePattern = 1; // Solid line
        }

        /// <summary>
        /// Identifier of the connector.
        /// </summary>
        public string Id { get; internal set; }

        internal string? PersistedId { get; set; }
        internal VisioNativeCellMetadata? NativeCellMetadata { get; set; }
        internal VisioNativeStyleReferences? NativeStyleReferences { get; set; }
        /// <summary>Render-only text background inherited from the text style sheet chain; never serialized.</summary>
        internal OfficeIMO.OfficeColor? StyleSheetTextBackground { get; set; }

        /// <summary>
        /// True for connectors created in the model. Their labels take the opaque white text background of Visio's
        /// Connector style unless the text style sets one. Loaded connectors follow their file.
        /// </summary>
        internal bool DefaultsLabelBackground { get; set; } = true;

        /// <summary>The label background this connector states in the file when its text style sets none.</summary>
        internal OfficeIMO.OfficeColor? DefaultLabelBackground =>
            DefaultsLabelBackground && !string.IsNullOrEmpty(Label) && TextStyle?.BackgroundColor == null && StyleSheetTextBackground == null
                ? Color.White
                : null;

        internal bool PreserveDynamicConnectorMaster { get; set; }

        /// <summary>
        /// Attached source shape, or null when the start is a free page point.
        /// </summary>
        internal VisioShape? From { get; set; }

        /// <summary>
        /// Attached target shape, or null when the end is a free page point.
        /// </summary>
        internal VisioShape? To { get; set; }

        private VisioConnectionPoint? _fromConnectionPoint;
        /// <summary>Connection point on the starting shape. Setting null selects automatic attachment.</summary>
        internal VisioConnectionPoint? FromConnectionPoint {
            get => _fromConnectionPoint;
            set { ClearEndpointPreservation(true); _fromConnectionPoint = value; }
        }

        private VisioConnectionPoint? _toConnectionPoint;
        /// <summary>Connection point on the ending shape. Setting null selects automatic attachment.</summary>
        internal VisioConnectionPoint? ToConnectionPoint {
            get => _toConnectionPoint;
            set { ClearEndpointPreservation(false); _toConnectionPoint = value; }
        }

        /// <summary>
        /// Gets or sets the kind of connector.
        /// </summary>
        internal ConnectorKind RoutingKind { get; set; } = ConnectorKind.Dynamic;

        /// <summary>
        /// Gets or sets the arrow style at the beginning of the connector.
        /// </summary>
        internal int? BeginArrowCode { get; set; }

        /// <summary>
        /// Gets or sets the arrow style at the end of the connector.
        /// </summary>
        internal int? EndArrowCode { get; set; }

        /// <summary>
        /// Optional label displayed alongside the connector.
        /// </summary>
        public string? Label { get; set; }

        /// <summary>Transforms the stored connector label while preserving connector and text formatting.</summary>
        public VisioConnector TransformTextCase(OfficeIMO.Drawing.OfficeTextCase textCase, System.Globalization.CultureInfo? culture = null) {
            if (Label != null) Label = OfficeIMO.Drawing.OfficeTextCaseTransformer.Apply(Label, textCase, culture);
            return this;
        }

        /// <summary>
        /// Optional placement information for connector text.
        /// </summary>
        public VisioConnectorLabelPlacement? LabelPlacement { get; set; }

        /// <summary>
        /// Gets or sets whole-label text formatting for this connector.
        /// </summary>
        public VisioTextStyle? TextStyle { get; set; }

        /// <summary>
        /// Explicit page-coordinate waypoints between the start and end of the connector.
        /// </summary>
        public IReadOnlyList<VisioConnectorWaypoint> Waypoints => _waypoints;

        private readonly List<VisioConnectorWaypoint> _waypoints = new List<VisioConnectorWaypoint>();

        internal List<VisioConnectorWaypoint> WaypointList => _waypoints;

        /// <summary>Adds a waypoint at the end, or at <paramref name="index"/>.</summary>
        /// <param name="waypoint">The waypoint to add.</param>
        /// <param name="index">Zero-based position, or null to append.</param>
        /// <returns>The added waypoint.</returns>
        [PowerForge.Fluent.FluentMutator("Waypoint")]
        public VisioConnectorWaypoint AddWaypoint(VisioConnectorWaypoint waypoint, int? index = null) => VisioChildList.Add(_waypoints, waypoint, index, nameof(waypoint));

        /// <summary>Removes a waypoint.</summary>
        /// <returns>True when the waypoint was found and removed.</returns>
        public bool RemoveWaypoint(VisioConnectorWaypoint waypoint) => VisioChildList.Remove(_waypoints, waypoint, nameof(waypoint));

        /// <summary>
        /// Page layer names this connector belongs to.
        /// </summary>
        public VisioLayerNameCollection LayerNames { get; } = new VisioLayerNameCollection();

        /// <summary>
        /// Hyperlinks attached to this connector.
        /// </summary>
        public IReadOnlyList<VisioHyperlink> Hyperlinks => HyperlinkList.AsReadOnly();

        internal List<VisioHyperlink> HyperlinkList { get; } = new List<VisioHyperlink>();

        private readonly List<VisioShapeDataRow> _shapeData = new List<VisioShapeDataRow>();

        /// <summary>
        /// Visio Shape Data rows attached to this connector. Use <see cref="SetShapeData"/> to set a value by row name.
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
            if (!_shapeData.Any(other => string.Equals(other.Name, row.Name, StringComparison.Ordinal))) Data.Remove(row.Name);
            return true;
        }

        // Value mirror of the Shape Data section, including rows read without a typed row.
        internal IDictionary<string, string> Data { get; }

        /// <summary>
        /// Visio ShapeSheet protection cells controlling interactive connector editing in Visio.
        /// </summary>
        public VisioProtection Protection { get; } = new VisioProtection();

        /// <summary>
        /// Gets or sets the connector-level Visio routing style. When null, Visio uses the page default.
        /// </summary>
        public VisioPageRouteStyle? RouteStyle { get; set; }

        /// <summary>
        /// Gets or sets the connector-level appearance for routed connectors.
        /// </summary>
        public VisioLineRouteExtension? RouteAppearance { get; set; }

        /// <summary>
        /// Gets or sets the connector-level line jump style.
        /// </summary>
        public VisioLineJumpStyle? LineJumpStyle { get; set; }

        /// <summary>
        /// Gets or sets when this connector receives line jumps.
        /// </summary>
        public VisioConnectorLineJumpCode? LineJumpCode { get; set; }

        /// <summary>
        /// Gets or sets the jump direction for horizontal segments of this connector.
        /// </summary>
        public VisioHorizontalLineJumpDirection? HorizontalJumpDirection { get; set; }

        /// <summary>
        /// Gets or sets the jump direction for vertical segments of this connector.
        /// </summary>
        public VisioVerticalLineJumpDirection? VerticalJumpDirection { get; set; }

        /// <summary>
        /// Gets or sets when Visio may reroute this connector.
        /// </summary>
        public VisioConnectorRerouteBehavior? RerouteBehavior { get; set; }

        internal IList<int> LayerIndexes { get; } = new List<int>();

        internal VisioLayerMembership? NativeLayerMembership { get; set; }
        
        /// <summary>
        /// Line color of the connector.
        /// </summary>
        internal Color LineColor { get => _lineColor; set { _lineColor = value.Resolve(OfficeTheme.Default); HasExplicitLineColor = true; HasExplicitLineColorTrans = true; } }
        private Color _lineColor;
        
        /// <summary>
        /// Line weight (thickness) of the connector.
        /// </summary>
        internal double LineWeight { get => _lineWeight; set { _lineWeight = value; HasExplicitLineWeight = true; IsHairline = false; } }
        private double _lineWeight;
        
        /// <summary>
        /// Line pattern (0=None, 1=Solid, 2=Dashed, etc.).
        /// </summary>
        internal int LinePattern { get => _linePattern; set { _linePattern = value; HasExplicitLinePattern = true; } }
        private int _linePattern;

        // Whether the line cells are local to the connector. Setting a value marks it (the color
        // carries the transparency); loading clears the marks for inherited cells.
        internal bool HasExplicitLineWeight { get; set; }

        internal bool HasExplicitLinePattern { get; set; }

        internal bool HasExplicitLineColor { get; set; }

        internal bool HasExplicitLineColorTrans { get; set; }

        // Set on a loaded connector whose missing line and fill cells come from a master root,
        // or from its styles when the master is null. Saving keeps them inherited, instead of
        // writing the resolved values, while the connector is written with that same master.
        internal bool InheritsLoadedPaint { get; set; }

        internal VisioMaster? LoadedPaintMaster { get; set; }

        /// <summary>
        /// Geometry sections captured from a loaded package so custom connector paths can be preserved on save.
        /// </summary>
        internal IList<XElement> PreservedGeometrySections { get; } = new List<XElement>();

        internal IList<XElement> PreservedCellElements { get; } = new List<XElement>();

        internal IDictionary<string, XElement> PreservedEndpointCellElements { get; } =
            new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);

        internal IList<XElement> PreservedNonGeometrySections { get; } = new List<XElement>();

        internal IList<PreservedShapeChildEntry> PreservedShapeChildren { get; } = new List<PreservedShapeChildEntry>();

        internal string? PreservedFromConnectionCell { get; set; }

        internal string? PreservedToConnectionCell { get; set; }

        internal IList<XAttribute> PreservedBeginConnectAttributes { get; } = new List<XAttribute>();

        internal IList<XAttribute> PreservedEndConnectAttributes { get; } = new List<XAttribute>();

        internal IList<XName> PreservedBeginConnectAttributeOrder { get; } = new List<XName>();

        internal IList<XName> PreservedEndConnectAttributeOrder { get; } = new List<XName>();

        internal XElement? PreservedTextElement { get; set; }

        internal string? PreservedTextValue { get; set; }

        internal IList<XElement> PreservedDataRows { get; } = new List<XElement>();

        internal string ShapeDataSectionName { get; set; } = "Prop";

        internal bool HasModeledCharSection { get; set; }

        internal bool HasModeledParaSection { get; set; }

        internal VisioTextSectionSource? CharacterSectionSource { get; set; }

        internal VisioTextSectionSource? ParagraphSectionSource { get; set; }

        // Loaded text-block cells with a formula, unit or other native attribute, by cell name.
        internal Dictionary<string, XElement>? NativeFrameCells { get; set; }

        internal bool HasAutomaticId { get; }

        /// <summary>
        /// Adds a hyperlink to this connector.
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
        /// Adds a hyperlink to this connector.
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
        /// Configures ShapeSheet protection cells for this connector.
        /// </summary>
        /// <param name="configure">Protection configuration delegate.</param>
        public VisioConnector Protect(Action<VisioProtection> configure) {
            ArgumentNullException.ThrowIfNull(configure);

            configure(Protection);
            return this;
        }

        /// <summary>
        /// Locks or unlocks connector endpoints.
        /// </summary>
        public VisioConnector LockEndpoints(bool locked = true) {
            Protection.Endpoints(locked);
            return this;
        }

        /// <summary>
        /// Clears explicit ShapeSheet protection cells from this connector.
        /// </summary>
        public VisioConnector ClearProtection() {
            Protection.Clear();
            return this;
        }

        /// <summary>
        /// Clears explicit Shape Layout routing override cells from this connector.
        /// </summary>
        public VisioConnector ClearRoutingPolicy() {
            RouteStyle = null;
            RouteAppearance = null;
            LineJumpStyle = null;
            LineJumpCode = null;
            HorizontalJumpDirection = null;
            VerticalJumpDirection = null;
            RerouteBehavior = null;
            return this;
        }

        private static string GetNextId(VisioShape from, VisioShape to) {
            ArgumentNullException.ThrowIfNull(from);
            ArgumentNullException.ThrowIfNull(to);
            int fromId = int.TryParse(from.Id, out int fi) ? fi : 0;
            int toId = int.TryParse(to.Id, out int ti) ? ti : 0;
            int newId = Math.Max(fromId, toId) + 1;
            return newId.ToString(CultureInfo.InvariantCulture);
        }
    }
}
