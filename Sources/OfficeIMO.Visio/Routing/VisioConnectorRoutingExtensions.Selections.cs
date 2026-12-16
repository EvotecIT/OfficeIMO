namespace OfficeIMO.Visio {
    public static partial class VisioConnectorRoutingExtensions {

        /// <summary>
        /// Applies explicit waypoints to every selected connector.
        /// </summary>
        /// <param name="selection">Connector selection.</param>
        /// <param name="waypoints">Absolute page coordinates between start and end.</param>
        public static VisioConnectorSelection RouteThrough(this VisioConnectorSelection selection, params VisioConnectorWaypoint[] waypoints) {
            ArgumentNullException.ThrowIfNull(selection);

            foreach (VisioConnector connector in selection) {
                connector.RouteThrough(waypoints);
            }

            return selection;
        }

        /// <summary>
        /// Applies a generated orthogonal route to every selected connector.
        /// </summary>
        /// <param name="selection">Connector selection.</param>
        /// <param name="style">Orthogonal route orientation.</param>
        /// <param name="offset">Optional offset applied to the center routing lane. Defaults to zero.</param>
        public static VisioConnectorSelection RouteOrthogonal(this VisioConnectorSelection selection, VisioConnectorRouteStyle style = VisioConnectorRouteStyle.Auto, OfficeLength? offset = null) {
            ArgumentNullException.ThrowIfNull(selection);

            foreach (VisioConnector connector in selection) {
                connector.RouteOrthogonal(style, offset);
            }

            return selection;
        }

        /// <summary>
        /// Applies obstacle-aware orthogonal routing to every selected connector.
        /// </summary>
        /// <param name="selection">Connector selection.</param>
        /// <param name="obstacles">Shapes that selected connectors should avoid.</param>
        /// <param name="padding">Padding added around each obstacle while testing route intersections. Defaults to 0.15 inch.</param>
        /// <param name="maxLanes">Number of positive and negative routing lanes to try on each axis.</param>
        public static VisioConnectorSelection RouteOrthogonalAroundShapes(this VisioConnectorSelection selection, IEnumerable<VisioShape> obstacles, OfficeLength? padding = null, int maxLanes = 12) {
            return selection.RouteOrthogonalAroundShapes(obstacles, new VisioConnectorRoutingOptions {
                PaddingInches = padding?.ToInches() ?? 0.15D,
                MaxLanes = maxLanes
            });
        }

        /// <summary>
        /// Applies obstacle-aware orthogonal routing to every selected connector.
        /// </summary>
        /// <param name="selection">Connector selection.</param>
        /// <param name="obstacles">Shapes that selected connectors should avoid.</param>
        /// <param name="options">Routing options controlling padding, lane search, and whether zones/containers count as obstacles.</param>
        public static VisioConnectorSelection RouteOrthogonalAroundShapes(this VisioConnectorSelection selection, IEnumerable<VisioShape> obstacles, VisioConnectorRoutingOptions options) {
            ArgumentNullException.ThrowIfNull(selection);

            ArgumentNullException.ThrowIfNull(options);

            VisioConnectorRoutingOptions routingOptions = options;
            if (options.AvoidConnectorCrossings && options.ConnectorCrossingReferences == null) {
                routingOptions = options.Clone();
                routingOptions.ConnectorCrossingReferences = selection;
            }

            foreach (VisioConnector connector in selection) {
                connector.RouteOrthogonalAroundShapes(obstacles, routingOptions);
            }

            return selection;
        }

        /// <summary>
        /// Removes explicit connector routes from every selected connector.
        /// </summary>
        /// <param name="selection">Connector selection.</param>
        public static VisioConnectorSelection ClearRoutes(this VisioConnectorSelection selection) {
            ArgumentNullException.ThrowIfNull(selection);

            foreach (VisioConnector connector in selection) {
                connector.ClearRoute();
            }

            return selection;
        }

        /// <summary>
        /// Places connector text along every selected connector path.
        /// </summary>
        /// <param name="selection">Connector selection.</param>
        /// <param name="position">Position along each connector path, from 0.0 to 1.0.</param>
        /// <param name="offsetX">Horizontal page-coordinate offset. Defaults to zero.</param>
        /// <param name="offsetY">Vertical page-coordinate offset. Defaults to zero.</param>
        /// <param name="width">Label text box width. Defaults to 1.25 inches.</param>
        /// <param name="height">Label text box height. Defaults to 0.3 inch.</param>
        public static VisioConnectorSelection PlaceLabels(this VisioConnectorSelection selection, double position = 0.5D, OfficeLength? offsetX = null, OfficeLength? offsetY = null, OfficeLength? width = null, OfficeLength? height = null) {
            ArgumentNullException.ThrowIfNull(selection);

            foreach (VisioConnector connector in selection) {
                connector.PlaceLabel(position, offsetX, offsetY, width, height);
            }

            return selection;
        }
    }
}
