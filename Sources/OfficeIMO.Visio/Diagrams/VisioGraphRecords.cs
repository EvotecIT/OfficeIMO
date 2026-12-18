using OfficeIMO.Drawing;
using OfficeIMO.Visio.Stencils;

namespace OfficeIMO.Visio.Diagrams {
    /// <summary>
    /// Simple data record used to import graph nodes into <see cref="VisioGraphDiagramBuilder"/>.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioGraphNodeRecord {
        /// <summary>
        /// Initializes a graph node import record.
        /// </summary>
        public VisioGraphNodeRecord(string id, string text) {
            ArgumentException.ThrowIfNullOrWhiteSpace(id);
            Id = id;
            Text = text ?? string.Empty;
        }

        /// <summary>Stable node id used in the generated Visio page.</summary>
        public string Id { get; }

        /// <summary>Node text.</summary>
        public string Text { get; }

        /// <summary>Optional fixed bounds used by PreserveLayout, in the builder page unit.</summary>
        public VisioGraphPlacement? Placement { get; set; }

        /// <summary>Fallback graph node kind when no stencil is supplied.</summary>
        public VisioGraphNodeKind Kind { get; set; } = VisioGraphNodeKind.Process;

        /// <summary>Whether this node should be treated as a graph root.</summary>
        public bool IsRoot { get; set; }

        /// <summary>Optional concrete stencil shape for this node.</summary>
        public VisioStencilShape? Stencil { get; set; }

        /// <summary>Optional native fill color. Null keeps the theme-derived fill.</summary>
        public OfficeColor? FillColor { get; set; }

        /// <summary>Optional outline color. Null keeps the theme-derived color.</summary>
        public OfficeColor? StrokeColor { get; set; }

        /// <summary>Optional stencil catalog used with <see cref="StencilQueries"/>.</summary>
        public VisioStencilCatalog? StencilCatalog { get; set; }

        /// <summary>Ordered stencil lookup/search queries used when <see cref="StencilCatalog"/> is set.</summary>
        public IReadOnlyList<string> StencilQueries {
            get => _stencilQueries;
            set => _stencilQueries = (value ?? throw new ArgumentNullException(nameof(value))).ToArray();
        }

        private IReadOnlyList<string> _stencilQueries = Array.Empty<string>();

        /// <summary>Shape Data rows to apply to the generated node.</summary>
        public IReadOnlyDictionary<string, string?> ShapeData => _shapeData;

        internal IDictionary<string, string?> ShapeDataMap => _shapeData;

        private readonly Dictionary<string, string?> _shapeData = new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase);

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

        /// <summary>Optional hyperlink address to attach to the generated node.</summary>
        public string? HyperlinkAddress { get; set; }

        /// <summary>Optional hyperlink description.</summary>
        public string? HyperlinkDescription { get; set; }

        /// <summary>Optional hyperlink sub-address.</summary>
        public string? HyperlinkSubAddress { get; set; }
    }

    /// <summary>
    /// Simple data record used to import graph edges into <see cref="VisioGraphDiagramBuilder"/>.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioGraphEdgeRecord {
        /// <summary>
        /// Initializes a graph edge import record.
        /// </summary>
        public VisioGraphEdgeRecord(string fromId, string toId) : this(null, fromId, toId) {
        }

        /// <summary>
        /// Initializes a named graph edge import record.
        /// </summary>
        public VisioGraphEdgeRecord(string? id, string fromId, string toId) {
            ArgumentException.ThrowIfNullOrWhiteSpace(fromId);
            ArgumentException.ThrowIfNullOrWhiteSpace(toId);
            Id = string.IsNullOrWhiteSpace(id) ? null : id;
            FromId = fromId;
            ToId = toId;
        }

        /// <summary>Stable edge id. When null, the builder derives a diff-friendly id from endpoints and kind.</summary>
        public string? Id { get; }

        /// <summary>Source node id.</summary>
        public string FromId { get; }

        /// <summary>Target node id.</summary>
        public string ToId { get; }

        /// <summary>Optional complete route, including glued endpoints, in the builder page unit.</summary>
        public VisioGraphRoute? Route { get; set; }

        /// <summary>Visual edge kind.</summary>
        public VisioGraphConnectorKind Kind { get; set; } = VisioGraphConnectorKind.Standard;

        /// <summary>Optional connector label.</summary>
        public string? Label { get; set; }

        /// <summary>Whether the generated edge should be directed.</summary>
        public bool Directed { get; set; } = true;

        /// <summary>Optional arrowhead at the start. Null keeps the theme-derived arrowhead.</summary>
        public OfficeLineMarkerKind? StartArrow { get; set; }

        /// <summary>Optional arrowhead at the end. Null keeps the theme-derived arrowhead.</summary>
        public OfficeLineMarkerKind? EndArrow { get; set; }

        /// <summary>Optional dash style. Null keeps the theme-derived pattern.</summary>
        public OfficeStrokeDashStyle? StrokeDashStyle { get; set; }

        /// <summary>Optional line color. Null keeps the theme-derived color.</summary>
        public OfficeColor? StrokeColor { get; set; }

        /// <summary>Shape Data rows to apply to the generated connector.</summary>
        public IReadOnlyDictionary<string, string?> ShapeData => _shapeData;

        internal IDictionary<string, string?> ShapeDataMap => _shapeData;

        private readonly Dictionary<string, string?> _shapeData = new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase);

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

        /// <summary>Optional hyperlink address to attach to the generated connector.</summary>
        public string? HyperlinkAddress { get; set; }

        /// <summary>Optional hyperlink description.</summary>
        public string? HyperlinkDescription { get; set; }

        /// <summary>Optional hyperlink sub-address.</summary>
        public string? HyperlinkSubAddress { get; set; }
    }

    /// <summary>
    /// Simple data record used to import graph clusters into <see cref="VisioGraphDiagramBuilder"/>.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioGraphClusterRecord {
        /// <summary>
        /// Initializes a graph cluster import record.
        /// </summary>
        public VisioGraphClusterRecord(string id, string text, IEnumerable<string> nodeIds) {
            ArgumentException.ThrowIfNullOrWhiteSpace(id);
            ArgumentNullException.ThrowIfNull(nodeIds);

            Id = id;
            Text = text ?? string.Empty;
            var ids = new List<string>();
            foreach (string nodeId in nodeIds) {
                if (string.IsNullOrWhiteSpace(nodeId)) {
                    throw new ArgumentException("Cluster node ids cannot contain null or whitespace values.", nameof(nodeIds));
                }

                ids.Add(nodeId);
            }

            NodeIds = ids.ToArray();
            if (NodeIds.Count == 0) {
                throw new ArgumentException("A graph cluster requires at least one node id.", nameof(nodeIds));
            }
        }

        /// <summary>Stable cluster id used for the generated background shape.</summary>
        public string Id { get; }

        /// <summary>Optional fixed container bounds used by PreserveLayout.</summary>
        public VisioGraphPlacement? Placement { get; set; }

        /// <summary>Cluster caption text.</summary>
        public string Text { get; }

        /// <summary>Node ids contained by the cluster.</summary>
        public IReadOnlyList<string> NodeIds { get; }

        /// <summary>Optional native background fill color. Null keeps the theme-derived fill.</summary>
        public OfficeColor? FillColor { get; set; }

        /// <summary>Optional background outline color. Null keeps the theme-derived color.</summary>
        public OfficeColor? StrokeColor { get; set; }

        /// <summary>Shape Data rows to apply to the generated cluster background.</summary>
        public IReadOnlyDictionary<string, string?> ShapeData => _shapeData;

        internal IDictionary<string, string?> ShapeDataMap => _shapeData;

        private readonly Dictionary<string, string?> _shapeData = new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase);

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

        /// <summary>Optional hyperlink address to attach to the generated cluster background.</summary>
        public string? HyperlinkAddress { get; set; }

        /// <summary>Optional hyperlink description.</summary>
        public string? HyperlinkDescription { get; set; }

        /// <summary>Optional hyperlink sub-address.</summary>
        public string? HyperlinkSubAddress { get; set; }
    }
}
