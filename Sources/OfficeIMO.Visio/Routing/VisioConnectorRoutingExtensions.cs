using OfficeIMO.Drawing;

namespace OfficeIMO.Visio {
    /// <summary>
    /// Helpers for deterministic connector routing.
    /// </summary>
    public static partial class VisioConnectorRoutingExtensions {
        /// <summary>
        /// Replaces connector geometry with finite page-coordinate waypoints after validating the entire input.
        /// </summary>
        /// <param name="connector">Connector to route.</param>
        /// <param name="waypoints">Absolute page coordinates between start and end.</param>
        public static VisioConnector RouteThrough(this VisioConnector connector, params VisioConnectorWaypoint[] waypoints) {
            ArgumentNullException.ThrowIfNull(connector);

            return connector.RouteThrough((IEnumerable<VisioConnectorWaypoint>)waypoints);
        }

        /// <summary>
        /// Replaces connector geometry with finite page-coordinate waypoints after validating the entire input.
        /// Invalid entries or a failed enumeration leave the previous route intact.
        /// </summary>
        /// <param name="connector">Connector to route.</param>
        /// <param name="waypoints">Absolute page coordinates between start and end.</param>
        public static VisioConnector RouteThrough(this VisioConnector connector, IEnumerable<VisioConnectorWaypoint> waypoints) {
            ArgumentNullException.ThrowIfNull(connector);

            ArgumentNullException.ThrowIfNull(waypoints);

            var replacement = new List<VisioConnectorWaypoint>();
            foreach (VisioConnectorWaypoint waypoint in waypoints) {
                if (waypoint == null) {
                    throw new ArgumentException("Route waypoints cannot contain null entries.", nameof(waypoints));
                }

                double x = waypoint.XInches, y = waypoint.YInches;
                if (double.IsNaN(x) || double.IsInfinity(x) || double.IsNaN(y) || double.IsInfinity(y)) {
                    throw new ArgumentException("Route waypoint coordinates must be finite.", nameof(waypoints));
                }
                replacement.Add(new VisioConnectorWaypoint(x, y));
            }

            connector.WaypointList.Clear();
            foreach (VisioConnectorWaypoint waypoint in replacement) connector.WaypointList.Add(waypoint);
            connector.RoutingKind = ConnectorKind.RightAngle;
            connector.PreservedGeometrySections.Clear();
            return connector;
        }

        /// <summary>
        /// Generates a clean three-segment orthogonal route between connector endpoints.
        /// </summary>
        /// <param name="connector">Connector to route.</param>
        /// <param name="style">Orthogonal route orientation.</param>
        /// <param name="offset">Optional offset applied to the center routing lane. Defaults to zero.</param>
        public static VisioConnector RouteOrthogonal(this VisioConnector connector, VisioConnectorRouteStyle style = VisioConnectorRouteStyle.Auto, OfficeLength? offset = null) {
            return connector.RouteOrthogonalInches(style, offset?.ToInches() ?? 0D);
        }

        internal static VisioConnector RouteOrthogonalInches(this VisioConnector connector, VisioConnectorRouteStyle style = VisioConnectorRouteStyle.Auto, double offset = 0D) {
            ArgumentNullException.ThrowIfNull(connector);

            VisioConnectorEndpoints.Resolve(connector, out double startX, out double startY, out double endX, out double endY);

            VisioConnectorRouteStyle resolvedStyle = style == VisioConnectorRouteStyle.Auto
                ? Math.Abs(endX - startX) >= Math.Abs(endY - startY)
                    ? VisioConnectorRouteStyle.HorizontalThenVertical
                    : VisioConnectorRouteStyle.VerticalThenHorizontal
                : style;

            OfficePoint[] points = OfficeGeometry.CreateOrthogonalConnectorRoute(new OfficePoint(startX, startY), new OfficePoint(endX, endY),
                resolvedStyle == VisioConnectorRouteStyle.HorizontalThenVertical, offset);
            return connector.RouteThrough(points.Skip(1).Take(2).Select(point => new VisioConnectorWaypoint(point.X, point.Y)));
        }

        /// <summary>Routes a connector from a shape back to itself as an external orthogonal loop.</summary>
        /// <param name="connector">Self-connector to route.</param>
        /// <param name="clearance">Clearance outside the shape bounds. Defaults to 0.35 inch.</param>
        public static VisioConnector RouteSelfLoop(this VisioConnector connector, OfficeLength? clearance = null) {
            return connector.RouteSelfLoopInches(clearance?.ToInches() ?? 0.35D);
        }

        internal static VisioConnector RouteSelfLoopInches(this VisioConnector connector, double clearance = 0.35D) {
            ArgumentNullException.ThrowIfNull(connector);
            if (connector.From == null || !ReferenceEquals(connector.From, connector.To)) {
                throw new ArgumentException("Self-loop routing requires the same source and target shape.", nameof(connector));
            }
            if (clearance <= 0D || double.IsNaN(clearance) || double.IsInfinity(clearance)) {
                throw new ArgumentOutOfRangeException(nameof(clearance), "Self-loop clearance must be a positive finite value.");
            }

            VisioShape shape = connector.From;
            double right = shape.PinXInches + (shape.WidthInches / 2D);
            double top = shape.PinYInches + (shape.HeightInches / 2D);
            return connector.RouteThrough(
                new VisioConnectorWaypoint(right + clearance, shape.PinYInches),
                new VisioConnectorWaypoint(right + clearance, top + clearance),
                new VisioConnectorWaypoint(shape.PinXInches, top + clearance));
        }

        /// <summary>
        /// Generates an orthogonal route that avoids unrelated obstacle shapes when a clear lane is available.
        /// </summary>
        /// <param name="connector">Connector to route.</param>
        /// <param name="obstacles">Shapes that the route should avoid. Source, target, containers, background surfaces, and generated adornments are ignored.</param>
        /// <param name="padding">Padding added around each obstacle while testing route intersections. Defaults to 0.15 inch.</param>
        /// <param name="maxLanes">Number of positive and negative routing lanes to try on each axis.</param>
        public static VisioConnector RouteOrthogonalAroundShapes(this VisioConnector connector, IEnumerable<VisioShape> obstacles, OfficeLength? padding = null, int maxLanes = 12) {
            return connector.RouteOrthogonalAroundShapes(obstacles, new VisioConnectorRoutingOptions {
                PaddingInches = padding?.ToInches() ?? 0.15D,
                MaxLanes = maxLanes
            });
        }

        /// <summary>
        /// Generates an orthogonal route that avoids unrelated obstacle shapes when a clear lane is available.
        /// </summary>
        /// <param name="connector">Connector to route.</param>
        /// <param name="obstacles">Shapes that the route should avoid. Source and target shapes are ignored.</param>
        /// <param name="options">Routing options controlling padding, lane search, and whether zones/containers count as obstacles.</param>
        public static VisioConnector RouteOrthogonalAroundShapes(this VisioConnector connector, IEnumerable<VisioShape> obstacles, VisioConnectorRoutingOptions options) {
            ArgumentNullException.ThrowIfNull(connector);

            ArgumentNullException.ThrowIfNull(obstacles);

            ArgumentNullException.ThrowIfNull(options);

            double padding = options.PaddingInches;
            int maxLanes = options.MaxLanes;
            if (padding < 0D || double.IsNaN(padding) || double.IsInfinity(padding)) {
                throw new ArgumentOutOfRangeException(nameof(options), "Padding must be a non-negative finite value.");
            }

            if (maxLanes < 0) {
                throw new ArgumentOutOfRangeException(nameof(options), "Lane count cannot be negative.");
            }

            if (options.PageOptimizationPasses < 1) {
                throw new ArgumentOutOfRangeException(nameof(options), "Page optimization pass count must be at least one.");
            }

            VisioConnectorEndpoints.Resolve(connector, out double startX, out double startY, out double endX, out double endY);
            IEnumerable<VisioShape> routingObstacles = options.IncludeGroupChildren
                ? ExpandRoutingObstacles(obstacles)
                : obstacles;
            List<VisioShapeBounds> obstacleBounds = GetRoutingObstacleBounds(connector, routingObstacles, padding, options);
            List<IReadOnlyList<RoutePoint>> connectorReferencePaths = options.AvoidConnectorCrossings
                ? GetConnectorReferencePaths(connector, options.ConnectorCrossingReferences)
                : new List<IReadOnlyList<RoutePoint>>();
            if (obstacleBounds.Count == 0 && connectorReferencePaths.Count == 0) {
                return connector;
            }

            RouteScore currentScore = ScoreCurrentRoute(connector, startX, startY, endX, endY, obstacleBounds, connectorReferencePaths);
            if (!currentScore.HasConflicts) {
                return connector;
            }

            RouteCandidate? best = null;
            foreach (RouteCandidate candidate in EnumerateOrthogonalRouteCandidates(startX, startY, endX, endY, padding, maxLanes)) {
                RouteScore score = ScoreRoute(candidate, obstacleBounds, connectorReferencePaths);
                if (best == null || score.IsBetterThan(best.Value.Score)) {
                    best = candidate.WithScore(score);
                }

                if (!score.HasConflicts) {
                    break;
                }
            }

            RouteCandidate resolved = best ?? CreateOrthogonalRouteCandidate(startX, startY, endX, endY, VisioConnectorRouteStyle.Auto, 0D);
            if (!resolved.Score.IsBetterThan(currentScore)) {
                return connector;
            }

            return connector.RouteThrough(resolved.Waypoints.Select(point => new VisioConnectorWaypoint(point.X, point.Y)));
        }

        /// <summary>
        /// Routes every connector on the page around unrelated top-level shapes using deterministic orthogonal lanes.
        /// </summary>
        /// <param name="page">Page whose connectors should be rerouted.</param>
        /// <param name="padding">Padding added around each obstacle while testing route intersections. Defaults to 0.15 inch.</param>
        /// <param name="maxLanes">Number of positive and negative routing lanes to try on each axis.</param>
        public static VisioPage RouteConnectorsOrthogonalAroundShapes(this VisioPage page, OfficeLength? padding = null, int maxLanes = 12) {
            return page.RouteConnectorsOrthogonalAroundShapes(new VisioConnectorRoutingOptions {
                PaddingInches = padding?.ToInches() ?? 0.15D,
                MaxLanes = maxLanes
            });
        }

        /// <summary>
        /// Routes every connector on the page around unrelated top-level shapes using deterministic orthogonal lanes.
        /// </summary>
        /// <param name="page">Page whose connectors should be rerouted.</param>
        /// <param name="options">Routing options controlling padding, lane search, and whether zones/containers count as obstacles.</param>
        public static VisioPage RouteConnectorsOrthogonalAroundShapes(this VisioPage page, VisioConnectorRoutingOptions options) {
            ArgumentNullException.ThrowIfNull(page);

            ArgumentNullException.ThrowIfNull(options);

            if (options.PageOptimizationPasses < 1) {
                throw new ArgumentOutOfRangeException(nameof(options), "Page optimization pass count must be at least one.");
            }

            List<VisioConnector> connectors = page.Connectors.ToList();
            VisioConnectorRoutingOptions routingOptions = options;
            if (options.AvoidConnectorCrossings && options.ConnectorCrossingReferences == null) {
                routingOptions = options.Clone();
                routingOptions.ConnectorCrossingReferences = connectors;
            }

            int passCount = routingOptions.AvoidConnectorCrossings
                ? routingOptions.PageOptimizationPasses
                : 1;
            for (int pass = 0; pass < passCount; pass++) {
                RouteScore before = ScorePageRoutes(connectors, page.Shapes, routingOptions);
                IReadOnlyList<VisioConnector> orderedConnectors = routingOptions.AvoidConnectorCrossings
                    ? OrderConnectorsForPageRouting(connectors, page.Shapes, routingOptions)
                    : connectors;
                foreach (VisioConnector connector in orderedConnectors) {
                    connector.RouteOrthogonalAroundShapes(page.Shapes, routingOptions);
                }

                if (!routingOptions.AvoidConnectorCrossings) {
                    break;
                }

                RouteScore after = ScorePageRoutes(connectors, page.Shapes, routingOptions);
                if (!after.HasConflicts || !after.IsBetterThan(before)) {
                    break;
                }
            }

            return page;
        }

        /// <summary>
        /// Removes explicit connector waypoints and returns the connector to dynamic routing.
        /// </summary>
        /// <param name="connector">Connector to reset.</param>
        public static VisioConnector ClearRoute(this VisioConnector connector) {
            ArgumentNullException.ThrowIfNull(connector);

            connector.WaypointList.Clear();
            connector.RoutingKind = ConnectorKind.Dynamic;
            connector.PreservedGeometrySections.Clear();
            return connector;
        }

        /// <summary>
        /// Places connector text along the connector path.
        /// </summary>
        /// <param name="connector">Connector whose label should be placed.</param>
        /// <param name="position">Position along the connector path, from 0.0 to 1.0.</param>
        /// <param name="offsetX">Horizontal page-coordinate offset. Defaults to zero.</param>
        /// <param name="offsetY">Vertical page-coordinate offset. Defaults to zero.</param>
        /// <param name="width">Label text box width. Defaults to 1.25 inches.</param>
        /// <param name="height">Label text box height. Defaults to 0.3 inch.</param>
        public static VisioConnector PlaceLabel(this VisioConnector connector, double position = 0.5D, OfficeLength? offsetX = null, OfficeLength? offsetY = null, OfficeLength? width = null, OfficeLength? height = null) {
            ArgumentNullException.ThrowIfNull(connector);

            connector.LabelPlacement = VisioConnectorLabelPlacement.Along(position, offsetX, offsetY, width, height);
            return connector;
        }

        internal static VisioConnector PlaceLabelInches(this VisioConnector connector, double position = 0.5D, double offsetX = 0D, double offsetY = 0D, double width = 1.25D, double height = 0.3D) {
            ArgumentNullException.ThrowIfNull(connector);

            connector.LabelPlacement = VisioConnectorLabelPlacement.AlongInches(position, offsetX, offsetY, width, height);
            return connector;
        }

        /// <summary>
        /// Places connector text at an absolute page coordinate.
        /// </summary>
        /// <param name="connector">Connector whose label should be placed.</param>
        /// <param name="pinX">Text pin X coordinate.</param>
        /// <param name="pinY">Text pin Y coordinate.</param>
        /// <param name="width">Label text box width. Defaults to 1.25 inches.</param>
        /// <param name="height">Label text box height. Defaults to 0.3 inch.</param>
        public static VisioConnector PlaceLabelAt(this VisioConnector connector, OfficeLength pinX, OfficeLength pinY, OfficeLength? width = null, OfficeLength? height = null) {
            ArgumentNullException.ThrowIfNull(connector);

            connector.LabelPlacement = VisioConnectorLabelPlacement.At(pinX, pinY, width, height);
            return connector;
        }

        internal static VisioConnector PlaceLabelAtInches(this VisioConnector connector, double pinX, double pinY, double width = 1.25D, double height = 0.3D) {
            ArgumentNullException.ThrowIfNull(connector);

            connector.LabelPlacement = VisioConnectorLabelPlacement.AtInches(pinX, pinY, width, height);
            return connector;
        }
    }
}
