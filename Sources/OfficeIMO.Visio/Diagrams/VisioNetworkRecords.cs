namespace OfficeIMO.Visio.Diagrams {
    /// <summary>
    /// Simple data record used to import network zones into <see cref="VisioNetworkDiagramBuilder"/>.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioNetworkZoneRecord {
        /// <summary>Initializes a network zone import record.</summary>
        public VisioNetworkZoneRecord(string id, string text, int column, int row, int columnSpan, int rowSpan) {
            Id = string.IsNullOrWhiteSpace(id) ? throw new ArgumentException("Zone id cannot be null or whitespace.", nameof(id)) : id;
            Text = text ?? string.Empty;
            Column = column;
            Row = row;
            ColumnSpan = columnSpan;
            RowSpan = rowSpan;
        }

        /// <summary>Stable zone id.</summary>
        public string Id { get; }

        /// <summary>Visible zone label.</summary>
        public string Text { get; }

        /// <summary>Zero-based grid column.</summary>
        public int Column { get; }

        /// <summary>Zero-based grid row.</summary>
        public int Row { get; }

        /// <summary>Number of grid columns spanned by this zone.</summary>
        public int ColumnSpan { get; }

        /// <summary>Number of grid rows spanned by this zone.</summary>
        public int RowSpan { get; }

        /// <summary>Shape Data rows to apply to the generated zone background.</summary>
        public IReadOnlyDictionary<string, string?> ShapeData => _shapeData;

        internal IDictionary<string, string?> ShapeDataMap => _shapeData;

        private readonly Dictionary<string, string?> _shapeData = new Dictionary<string, string?>(StringComparer.Ordinal);

        /// <summary>Sets or replaces a Shape Data value.</summary>
        /// <param name="name">Shape Data row name.</param>
        /// <param name="value">Shape Data value, or null for an empty row.</param>
        [PowerForge.Fluent.FluentMutator("ShapeData")]
        public void SetShapeData(string name, string? value) {
            ArgumentException.ThrowIfNullOrWhiteSpace(name);
            _shapeData[name] = value;
        }

        /// <summary>Removes a Shape Data value.</summary>
        /// <returns>True when the value was found and removed.</returns>
        public bool RemoveShapeData(string name) {
            ArgumentNullException.ThrowIfNull(name);
            return _shapeData.Remove(name);
        }

        /// <summary>Optional hyperlink address attached to the generated zone background.</summary>
        public string? HyperlinkAddress { get; set; }

        /// <summary>Optional hyperlink description attached to the generated zone background.</summary>
        public string? HyperlinkDescription { get; set; }
    }

    /// <summary>
    /// Simple data record used to import network nodes into <see cref="VisioNetworkDiagramBuilder"/>.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioNetworkNodeRecord {
        /// <summary>Initializes a network node import record.</summary>
        public VisioNetworkNodeRecord(string id, string text, int column, int row, VisioNetworkNodeKind kind = VisioNetworkNodeKind.Server) {
            Id = string.IsNullOrWhiteSpace(id) ? throw new ArgumentException("Node id cannot be null or whitespace.", nameof(id)) : id;
            Text = text ?? string.Empty;
            Column = column;
            Row = row;
            Kind = kind;
        }

        /// <summary>Stable node id.</summary>
        public string Id { get; }

        /// <summary>Visible node label.</summary>
        public string Text { get; }

        /// <summary>Zero-based grid column.</summary>
        public int Column { get; }

        /// <summary>Zero-based grid row.</summary>
        public int Row { get; }

        /// <summary>Semantic node kind.</summary>
        public VisioNetworkNodeKind Kind { get; }

        /// <summary>Shape Data rows to apply to the generated node.</summary>
        public IReadOnlyDictionary<string, string?> ShapeData => _shapeData;

        internal IDictionary<string, string?> ShapeDataMap => _shapeData;

        private readonly Dictionary<string, string?> _shapeData = new Dictionary<string, string?>(StringComparer.Ordinal);

        /// <summary>Sets or replaces a Shape Data value.</summary>
        /// <param name="name">Shape Data row name.</param>
        /// <param name="value">Shape Data value, or null for an empty row.</param>
        [PowerForge.Fluent.FluentMutator("ShapeData")]
        public void SetShapeData(string name, string? value) {
            ArgumentException.ThrowIfNullOrWhiteSpace(name);
            _shapeData[name] = value;
        }

        /// <summary>Removes a Shape Data value.</summary>
        /// <returns>True when the value was found and removed.</returns>
        public bool RemoveShapeData(string name) {
            ArgumentNullException.ThrowIfNull(name);
            return _shapeData.Remove(name);
        }

        /// <summary>Optional hyperlink address attached to the generated node.</summary>
        public string? HyperlinkAddress { get; set; }

        /// <summary>Optional hyperlink description attached to the generated node.</summary>
        public string? HyperlinkDescription { get; set; }
    }

    /// <summary>
    /// Simple data record used to import network links into <see cref="VisioNetworkDiagramBuilder"/>.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioNetworkLinkRecord {
        /// <summary>Initializes a network link import record.</summary>
        public VisioNetworkLinkRecord(string id, string fromId, string toId, VisioNetworkLinkKind kind = VisioNetworkLinkKind.Ethernet, string? label = null) {
            Id = string.IsNullOrWhiteSpace(id) ? throw new ArgumentException("Link id cannot be null or whitespace.", nameof(id)) : id;
            FromId = string.IsNullOrWhiteSpace(fromId) ? throw new ArgumentException("Source node id cannot be null or whitespace.", nameof(fromId)) : fromId;
            ToId = string.IsNullOrWhiteSpace(toId) ? throw new ArgumentException("Target node id cannot be null or whitespace.", nameof(toId)) : toId;
            Kind = kind;
            Label = label;
        }

        /// <summary>Stable link id.</summary>
        public string Id { get; }

        /// <summary>Source node id.</summary>
        public string FromId { get; }

        /// <summary>Target node id.</summary>
        public string ToId { get; }

        /// <summary>Semantic link kind.</summary>
        public VisioNetworkLinkKind Kind { get; }

        /// <summary>Visible link label.</summary>
        public string? Label { get; }

        /// <summary>Shape Data rows to apply to the generated connector.</summary>
        public IReadOnlyDictionary<string, string?> ShapeData => _shapeData;

        internal IDictionary<string, string?> ShapeDataMap => _shapeData;

        private readonly Dictionary<string, string?> _shapeData = new Dictionary<string, string?>(StringComparer.Ordinal);

        /// <summary>Sets or replaces a Shape Data value.</summary>
        /// <param name="name">Shape Data row name.</param>
        /// <param name="value">Shape Data value, or null for an empty row.</param>
        [PowerForge.Fluent.FluentMutator("ShapeData")]
        public void SetShapeData(string name, string? value) {
            ArgumentException.ThrowIfNullOrWhiteSpace(name);
            _shapeData[name] = value;
        }

        /// <summary>Removes a Shape Data value.</summary>
        /// <returns>True when the value was found and removed.</returns>
        public bool RemoveShapeData(string name) {
            ArgumentNullException.ThrowIfNull(name);
            return _shapeData.Remove(name);
        }

        /// <summary>Optional hyperlink address attached to the generated connector.</summary>
        public string? HyperlinkAddress { get; set; }

        /// <summary>Optional hyperlink description attached to the generated connector.</summary>
        public string? HyperlinkDescription { get; set; }
    }

    /// <summary>
    /// Simple data record used to import network callouts into <see cref="VisioNetworkDiagramBuilder"/>.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioNetworkCalloutRecord {
        /// <summary>Initializes a placement-based network callout import record.</summary>
        public VisioNetworkCalloutRecord(string id, string targetId, string text, VisioSide placement, OfficeLength? gap = null) {
            Id = string.IsNullOrWhiteSpace(id) ? throw new ArgumentException("Callout id cannot be null or whitespace.", nameof(id)) : id;
            TargetId = string.IsNullOrWhiteSpace(targetId) ? throw new ArgumentException("Target node id cannot be null or whitespace.", nameof(targetId)) : targetId;
            Text = text ?? string.Empty;
            Placement = placement;
            GapInches = (gap ?? OfficeLength.Inches(0.35D)).ToInches();
            UsePlacement = true;
        }

        /// <summary>Initializes an absolute-position network callout import record.</summary>
        public VisioNetworkCalloutRecord(string id, string targetId, string text, OfficeLength pinX, OfficeLength pinY) {
            Id = string.IsNullOrWhiteSpace(id) ? throw new ArgumentException("Callout id cannot be null or whitespace.", nameof(id)) : id;
            TargetId = string.IsNullOrWhiteSpace(targetId) ? throw new ArgumentException("Target node id cannot be null or whitespace.", nameof(targetId)) : targetId;
            Text = text ?? string.Empty;
            PinXInches = pinX.ToInches();
            PinYInches = pinY.ToInches();
        }

        /// <summary>Stable callout id.</summary>
        public string Id { get; }

        /// <summary>Target node id.</summary>
        public string TargetId { get; }

        /// <summary>Visible callout text.</summary>
        public string Text { get; }

        /// <summary>Absolute callout pin X, when <see cref="UsePlacement"/> is false.</summary>
        public OfficeLength PinX => OfficeLength.Inches(PinXInches);

        internal double PinXInches { get; }

        /// <summary>Absolute callout pin Y, when <see cref="UsePlacement"/> is false.</summary>
        public OfficeLength PinY => OfficeLength.Inches(PinYInches);

        internal double PinYInches { get; }

        /// <summary>Requested callout placement side, when <see cref="UsePlacement"/> is true.</summary>
        public VisioSide Placement { get; }

        /// <summary>Requested callout gap from the target node, when <see cref="UsePlacement"/> is true.</summary>
        public OfficeLength Gap => OfficeLength.Inches(GapInches);

        internal double GapInches { get; }

        /// <summary>Whether the callout should be placed relative to the target node.</summary>
        public bool UsePlacement { get; }

        /// <summary>Optional explicit callout width.</summary>
        public OfficeLength? Width { get => WidthInches.HasValue ? OfficeLength.Inches(WidthInches.Value) : null; set => WidthInches = value?.ToInches(); }

        internal double? WidthInches { get; set; }

        /// <summary>Optional explicit callout height.</summary>
        public OfficeLength? Height { get => HeightInches.HasValue ? OfficeLength.Inches(HeightInches.Value) : null; set => HeightInches = value?.ToInches(); }

        internal double? HeightInches { get; set; }

        internal Action<VisioCalloutOptions>? CreateOptionsConfigurator() {
            if (!Width.HasValue && !Height.HasValue) {
                return null;
            }

            return options => {
                if (Width.HasValue) {
                    options.Width = Width.Value;
                }

                if (Height.HasValue) {
                    options.Height = Height.Value;
                }
            };
        }
    }
}
