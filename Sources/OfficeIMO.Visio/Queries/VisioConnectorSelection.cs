using System.Collections;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    /// <summary>
    /// Editable set of Visio connectors returned by query helpers.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioConnectorSelection : IReadOnlyList<VisioConnector> {
        private readonly IReadOnlyList<VisioConnector> _connectors;

        /// <summary>
        /// Initializes a new connector selection.
        /// </summary>
        /// <param name="connectors">Connectors included in the selection.</param>
        internal VisioConnectorSelection(IEnumerable<VisioConnector> connectors) {
            ArgumentNullException.ThrowIfNull(connectors);

            _connectors = connectors.ToList();
        }

        /// <inheritdoc />
        public int Count => _connectors.Count;

        /// <inheritdoc />
        public VisioConnector this[int index] => _connectors[index];

        /// <inheritdoc />
        public IEnumerator<VisioConnector> GetEnumerator() {
            return _connectors.GetEnumerator();
        }

        /// <inheritdoc />
        IEnumerator IEnumerable.GetEnumerator() {
            return GetEnumerator();
        }

        /// <summary>Sets the line geometry of every selected connector and turns off dynamic routing.</summary>
        /// <param name="kind">Line geometry.</param>
        public VisioConnectorSelection Kind(OfficeIMO.Drawing.OfficeConnectorKind kind) {
            foreach (VisioConnector connector in _connectors) {
                connector.Kind = kind;
            }

            return this;
        }

        /// <summary>Turns Visio's dynamic routing on or off for every selected connector.</summary>
        /// <param name="enabled">Whether the connectors route dynamically.</param>
        public VisioConnectorSelection DynamicRouting(bool enabled = true) {
            foreach (VisioConnector connector in _connectors) {
                connector.DynamicRouting = enabled;
            }

            return this;
        }

        /// <summary>Sets the arrowheads of every selected connector.</summary>
        /// <param name="startArrow">Arrowhead at the start, or null to leave it unchanged.</param>
        /// <param name="endArrow">Arrowhead at the end, or null to leave it unchanged.</param>
        public VisioConnectorSelection Arrows(OfficeIMO.Drawing.OfficeLineMarkerKind? startArrow, OfficeIMO.Drawing.OfficeLineMarkerKind? endArrow) {
            foreach (VisioConnector connector in _connectors) {
                if (startArrow.HasValue) connector.StartArrow = startArrow;
                if (endArrow.HasValue) connector.EndArrow = endArrow;
            }

            return this;
        }

        /// <summary>
        /// Sets connector label on every selected connector.
        /// </summary>
        /// <param name="label">Connector label.</param>
        public VisioConnectorSelection Label(string? label) {
            foreach (VisioConnector connector in _connectors) {
                connector.Label = label;
            }

            return this;
        }

        /// <summary>
        /// Places connector labels along every selected connector.
        /// </summary>
        /// <param name="position">Position along each connector path, from 0.0 to 1.0.</param>
        /// <param name="offsetX">Horizontal page-coordinate offset. Defaults to zero.</param>
        /// <param name="offsetY">Vertical page-coordinate offset. Defaults to zero.</param>
        /// <param name="width">Label text box width. Defaults to 1.25 inches.</param>
        /// <param name="height">Label text box height. Defaults to 0.3 inch.</param>
        public VisioConnectorSelection LabelPosition(double position = 0.5D, OfficeLength? offsetX = null, OfficeLength? offsetY = null, OfficeLength? width = null, OfficeLength? height = null) {
            foreach (VisioConnector connector in _connectors) {
                connector.PlaceLabel(position, offsetX, offsetY, width, height);
            }

            return this;
        }

        /// <summary>Sets the line of every selected connector.</summary>
        /// <param name="color">Line color.</param>
        /// <param name="width">Line width, or null to keep each connector's width.</param>
        /// <param name="dashStyle">Dash style, or null for no line.</param>
        public VisioConnectorSelection Stroke(Color color, OfficeLength? width = null, OfficeIMO.Drawing.OfficeStrokeDashStyle? dashStyle = OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid) {
            foreach (var connector in _connectors) {
                connector.StrokeColor = color;
                if (width.HasValue) connector.StrokeWidth = width.Value;
                connector.StrokeDashStyle = dashStyle;
            }

            return this;
        }

        /// <summary>
        /// Applies a reusable connector style on every selected connector.
        /// </summary>
        /// <param name="style">Connector style to apply.</param>
        public VisioConnectorSelection Style(VisioConnectorStyle style) {
            return this.ApplyStyle(style);
        }






        /// <summary>
        /// Adds a hyperlink to every selected connector.
        /// </summary>
        /// <param name="address">External hyperlink address.</param>
        /// <param name="description">Optional display description.</param>
        /// <param name="subAddress">Optional internal sub-address.</param>
        public VisioConnectorSelection Hyperlink(string address, string? description = null, string? subAddress = null) {
            foreach (VisioConnector connector in _connectors) {
                connector.AddHyperlink(address, description, subAddress);
            }

            return this;
        }

        /// <summary>Sets a Shape Data row on every selected connector.</summary>
        public VisioConnectorSelection ShapeData(string name, string? value, string? label = null, VisioShapeDataType? type = null, string? prompt = null, string? format = null) {
            foreach (VisioConnector connector in _connectors) {
                connector.SetShapeData(name, value, label, type, prompt, format);
            }

            return this;
        }

        /// <summary>
        /// Applies a reusable Shape Data schema on every selected connector.
        /// </summary>
        /// <param name="schema">Shape Data schema to apply.</param>
        /// <param name="overwriteValues">Whether schema defaults should replace existing values.</param>
        public VisioConnectorSelection ShapeData(VisioShapeDataSchema schema, bool overwriteValues = false) {
            ArgumentNullException.ThrowIfNull(schema);

            foreach (VisioConnector connector in _connectors) {
                schema.ApplyTo(connector, overwriteValues);
            }

            return this;
        }

        /// <summary>
        /// Configures protection for every selected connector.
        /// </summary>
        /// <param name="configure">Protection configuration delegate.</param>
        public VisioConnectorSelection Protect(Action<VisioProtection> configure) {
            ArgumentNullException.ThrowIfNull(configure);

            foreach (VisioConnector connector in _connectors) {
                configure(connector.Protection);
            }

            return this;
        }

        /// <summary>
        /// Locks or unlocks endpoints for every selected connector.
        /// </summary>
        public VisioConnectorSelection LockEndpoints(bool locked = true) {
            foreach (VisioConnector connector in _connectors) {
                connector.Protection.Endpoints(locked);
            }

            return this;
        }

        /// <summary>
        /// Clears explicit protection settings for every selected connector.
        /// </summary>
        public VisioConnectorSelection ClearProtection() {
            foreach (VisioConnector connector in _connectors) {
                connector.Protection.Clear();
            }

            return this;
        }
    }
}
