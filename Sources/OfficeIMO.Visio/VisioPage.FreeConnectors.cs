using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

public partial class VisioPage {
    /// <summary>Adds a connector between two free page points.</summary>
    /// <param name="startX">Horizontal start position from the page's left edge.</param>
    /// <param name="startY">Vertical start position up from the page's bottom edge, as Visio measures it.</param>
    /// <param name="endX">Horizontal end position from the page's left edge.</param>
    /// <param name="endY">Vertical end position up from the page's bottom edge.</param>
    /// <param name="options">Optional connector settings; by default the connector is a straight line.</param>
    /// <returns>The created connector.</returns>
    public VisioConnector AddConnector(OfficeLength startX, OfficeLength startY, OfficeLength endX, OfficeLength endY, VisioConnectorOptions? options = null) {
        options ??= new VisioConnectorOptions();
        var connector = new VisioConnector(options.Id ?? NextId(), new OfficePoint(startX.ToInches(), startY.ToInches()), new OfficePoint(endX.ToInches(), endY.ToInches()));
        options.ApplyTo(connector, attached: false);
        ConnectorList.Add(connector);
        return connector;
    }

    // Native-kind form used by the diagram builders and tests.
    internal VisioConnector AddConnector(string id, OfficePoint start, OfficePoint end, ConnectorKind kind = ConnectorKind.Straight, VisioMeasurementUnit? unit = null) {
        VisioMeasurementUnit measurement = unit ?? DefaultUnit;
        var connector = new VisioConnector(id, new OfficePoint(start.X.ToInches(measurement), start.Y.ToInches(measurement)),
            new OfficePoint(end.X.ToInches(measurement), end.Y.ToInches(measurement))) { RoutingKind = kind };
        ConnectorList.Add(connector);
        return connector;
    }
}
