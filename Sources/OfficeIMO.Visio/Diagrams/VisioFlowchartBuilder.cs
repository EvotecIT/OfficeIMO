using OfficeIMO.Visio.Stencils;

namespace OfficeIMO.Visio.Diagrams {
    /// <summary>
    /// High-level flowchart authoring helper that creates normal Visio pages,
    /// shapes, and connectors from semantic nodes.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioFlowchartBuilder {
        private sealed class Node {
            public Node(string id, string text, VisioFlowchartNodeKind kind) {
                Id = id;
                Text = text;
                Kind = kind;
            }

            public string Id { get; }

            public string Text { get; }

            public VisioFlowchartNodeKind Kind { get; }

            public VisioShape? Shape { get; set; }
        }

        private sealed class Edge {
            public Edge(string fromId, string toId, string? label, bool automatic) {
                FromId = fromId;
                ToId = toId;
                Label = label;
                Automatic = automatic;
            }

            public string FromId { get; }

            public string ToId { get; }

            public string? Label { get; }

            public bool Automatic { get; }
        }

        private sealed class CalloutItem {
            public CalloutItem(string targetId, string id, string text, double pinX, double pinY, VisioCalloutOptions options) {
                TargetId = targetId;
                Id = id;
                Text = text;
                PinX = pinX;
                PinY = pinY;
                Options = options;
            }

            public CalloutItem(string targetId, string id, string text, VisioSide placement, double gap, VisioCalloutOptions options) {
                TargetId = targetId;
                Id = id;
                Text = text;
                Placement = placement;
                Gap = gap;
                Options = options;
                UsePlacement = true;
            }

            public string TargetId { get; }

            public string Id { get; }

            public string Text { get; }

            public double PinX { get; }

            public double PinY { get; }

            public VisioSide Placement { get; }

            public double Gap { get; }

            public bool UsePlacement { get; }

            public VisioCalloutOptions Options { get; }
        }

        private readonly List<Node> _nodes = new List<Node>();
        private readonly Dictionary<string, Node> _nodesById = new Dictionary<string, Node>(StringComparer.Ordinal);
        private readonly List<Edge> _edges = new List<Edge>();
        private readonly List<CalloutItem> _callouts = new List<CalloutItem>();
        private readonly VisioDocument _document;
        private readonly string _pageName;
        private VisioStyleTheme _theme = VisioStyleTheme.Modern();
        private VisioFlowchartLayoutOptions _layoutOptions = new VisioFlowchartLayoutOptions();
        private VisioFlowchartLayout _layout = VisioFlowchartLayout.Vertical;
        private readonly VisioMeasurementUnit _unit = VisioMeasurementUnit.Inches;
        private double _pageWidth = 8.5;
        private double _pageHeight = 11;
        private double _topMargin = 0.75;
        private double _bottomMargin = 0.75;
        private double _verticalGap = 0.55;
        private bool _routeBranches = true;
        private double _branchLaneSpacing = 0.45;
        private string? _titleText;
        private string _titleId = "title";
        private double _titleHeight = 0.45;
        private double _titleGap = 0.35;
        private bool _built;

        internal VisioFlowchartBuilder(VisioDocument document, string pageName) {
            _document = document ?? throw new ArgumentNullException(nameof(document));
            _pageName = string.IsNullOrWhiteSpace(pageName) ? "Flowchart" : pageName;
        }

        /// <summary>Sets the size of the generated page.</summary>
        /// <param name="width">Page width.</param>
        /// <param name="height">Page height.</param>
        public VisioFlowchartBuilder PageSize(OfficeLength width, OfficeLength height) {
            ValidatePositive(width.ToInches(), nameof(width));
            ValidatePositive(height.ToInches(), nameof(height));
            _pageWidth = width.ToInches();
            _pageHeight = height.ToInches();
            return this;
        }

        /// <summary>Sets the reusable visual theme used for generated shapes and connectors.</summary>
        public VisioFlowchartBuilder Theme(VisioStyleTheme theme) {
            _theme = (theme ?? throw new ArgumentNullException(nameof(theme))).Clone();
            return this;
        }

        /// <summary>Sets flowchart-specific node dimensions without introducing a second visual theme.</summary>
        public VisioFlowchartBuilder LayoutOptions(VisioFlowchartLayoutOptions options) {
            ArgumentNullException.ThrowIfNull(options);
            ValidatePositive(options.ProcessWidthInches, nameof(options));
            ValidatePositive(options.ProcessHeightInches, nameof(options));
            ValidatePositive(options.DecisionWidthInches, nameof(options));
            ValidatePositive(options.DecisionHeightInches, nameof(options));
            ValidatePositive(options.TerminatorWidthInches, nameof(options));
            ValidatePositive(options.TerminatorHeightInches, nameof(options));
            ValidatePositive(options.MarkerDiameterInches, nameof(options));
            _layoutOptions = options.Clone();
            return this;
        }

        /// <summary>Sets the deterministic layout strategy.</summary>
        public VisioFlowchartBuilder Layout(VisioFlowchartLayout layout) {
            if (!Enum.IsDefined(typeof(VisioFlowchartLayout), layout)) {
                throw new ArgumentOutOfRangeException(nameof(layout));
            }

            _layout = layout;
            return this;
        }

        /// <summary>Sets vertical spacing between generated nodes.</summary>
        public VisioFlowchartBuilder Spacing(OfficeLength verticalGap) {
            double verticalGapInches = verticalGap.ToInches();
            ValidateNonNegative(verticalGapInches, nameof(verticalGap));
            _verticalGap = verticalGapInches;
            return this;
        }

        /// <summary>Adds a centered editable title above the generated flowchart.</summary>
        public VisioFlowchartBuilder Title(string? text = null, string id = "title", OfficeLength? height = null, OfficeLength? gap = null) {
            double heightInches = (height ?? OfficeLength.Inches(0.45D)).ToInches();
            double gapInches = (gap ?? OfficeLength.Inches(0.35D)).ToInches();
            string normalizedId = RequireId(id, nameof(id), "Title id");
            if (IsIdInUse(normalizedId)) {
                throw new ArgumentException($"A flowchart item with id '{normalizedId}' already exists.", nameof(id));
            }

            ValidatePositive(heightInches, nameof(height));
            ValidateNonNegative(gapInches, nameof(gap));
            _titleText = string.IsNullOrWhiteSpace(text) ? _pageName : text;
            _titleId = normalizedId;
            _titleHeight = heightInches;
            _titleGap = gapInches;
            return this;
        }

        /// <summary>
        /// Controls deterministic side-lane routing for explicit branch and loop connectors.
        /// </summary>
        /// <param name="enabled">Whether explicit non-linear connectors should be routed around the main flow.</param>
        /// <param name="laneSpacing">Distance from the connected shapes to the generated side lane.</param>
        public VisioFlowchartBuilder RouteBranches(bool enabled = true, OfficeLength? laneSpacing = null) {
            double laneSpacingInches = (laneSpacing ?? OfficeLength.Inches(0.45D)).ToInches();
            ValidatePositive(laneSpacingInches, nameof(laneSpacing));
            _routeBranches = enabled;
            _branchLaneSpacing = laneSpacingInches;
            return this;
        }

        /// <summary>Adds a start node.</summary>
        public VisioFlowchartBuilder Start(string id, string text) => AddNode(id, text, VisioFlowchartNodeKind.Start, connectFromPrevious: true);

        /// <summary>Adds a process step.</summary>
        public VisioFlowchartBuilder Step(string id, string text) => AddNode(id, text, VisioFlowchartNodeKind.Process, connectFromPrevious: true);

        /// <summary>Adds a decision node.</summary>
        public VisioFlowchartBuilder Decision(string id, string text) => AddNode(id, text, VisioFlowchartNodeKind.Decision, connectFromPrevious: true);

        /// <summary>Adds an input/output data node.</summary>
        public VisioFlowchartBuilder Data(string id, string text) => AddNode(id, text, VisioFlowchartNodeKind.Data, connectFromPrevious: true);

        /// <summary>Adds an off-page reference marker.</summary>
        public VisioFlowchartBuilder OffPage(string id, string text) => AddNode(id, text, VisioFlowchartNodeKind.OffPageReference, connectFromPrevious: true);

        /// <summary>Adds a continuation marker, usually for a second column or page region.</summary>
        public VisioFlowchartBuilder Continue(string id, string text) => AddNode(id, text, VisioFlowchartNodeKind.Continuation, connectFromPrevious: false);

        /// <summary>Adds an end node.</summary>
        public VisioFlowchartBuilder End(string id, string text) => AddNode(id, text, VisioFlowchartNodeKind.End, connectFromPrevious: true);

        /// <summary>Adds an explicit connector between two nodes.</summary>
        public VisioFlowchartBuilder Connect(string fromId, string toId, string? label = null) {
            string normalizedFromId = RequireId(fromId, nameof(fromId), "From node id");
            string normalizedToId = RequireId(toId, nameof(toId), "To node id");
            EnsureKnownNode(normalizedFromId, nameof(fromId));
            EnsureKnownNode(normalizedToId, nameof(toId));
            _edges.Add(new Edge(normalizedFromId, normalizedToId, label, automatic: false));
            return this;
        }

        /// <summary>Adds a labeled branch connector between two nodes.</summary>
        public VisioFlowchartBuilder Branch(string fromId, string label, string toId) => Connect(fromId, toId, label);

        /// <summary>Adds a semantic callout connected to a known flowchart node using a generated callout id.</summary>
        public VisioFlowchartBuilder Callout(string targetId, string text, OfficeLength pinX, OfficeLength pinY, Action<VisioCalloutOptions>? configure = null) {
            string normalizedTargetId = RequireId(targetId, nameof(targetId), "Callout target id");
            EnsureKnownNode(normalizedTargetId, nameof(targetId));
            return Callout(normalizedTargetId, CreateCalloutId(normalizedTargetId), text, pinX, pinY, configure);
        }

        /// <summary>Adds a semantic callout connected to a known flowchart node.</summary>
        public VisioFlowchartBuilder Callout(string targetId, string id, string text, OfficeLength pinX, OfficeLength pinY, Action<VisioCalloutOptions>? configure = null) {
            double pinXInches = pinX.ToInches();
            double pinYInches = pinY.ToInches();
            string normalizedTargetId = RequireId(targetId, nameof(targetId), "Callout target id");
            string normalizedId = RequireId(id, nameof(id), "Callout id");
            EnsureKnownNode(normalizedTargetId, nameof(targetId));
            if (IsIdInUse(normalizedId)) {
                throw new ArgumentException($"A flowchart item with id '{normalizedId}' already exists.", nameof(id));
            }

            ValidateFinite(pinXInches, nameof(pinX));
            ValidateFinite(pinYInches, nameof(pinY));
            VisioCalloutOptions options = CreateCalloutOptions();
            configure?.Invoke(options);
            ValidatePositive(options.WidthInches, nameof(options.Width));
            ValidatePositive(options.HeightInches, nameof(options.Height));
            _callouts.Add(new CalloutItem(normalizedTargetId, normalizedId, text ?? string.Empty, pinXInches, pinYInches, options));
            return this;
        }

        /// <summary>Adds a semantic callout placed beside a known flowchart node using a generated callout id.</summary>
        public VisioFlowchartBuilder Callout(string targetId, string text, VisioSide placement, OfficeLength? gap = null, Action<VisioCalloutOptions>? configure = null) {
            string normalizedTargetId = RequireId(targetId, nameof(targetId), "Callout target id");
            EnsureKnownNode(normalizedTargetId, nameof(targetId));
            return Callout(normalizedTargetId, CreateCalloutId(normalizedTargetId), text, placement, gap, configure);
        }

        /// <summary>Adds a semantic callout placed beside a known flowchart node.</summary>
        public VisioFlowchartBuilder Callout(string targetId, string id, string text, VisioSide placement, OfficeLength? gap = null, Action<VisioCalloutOptions>? configure = null) {
            double gapInches = (gap ?? OfficeLength.Inches(0.35D)).ToInches();
            string normalizedTargetId = RequireId(targetId, nameof(targetId), "Callout target id");
            string normalizedId = RequireId(id, nameof(id), "Callout id");
            EnsureKnownNode(normalizedTargetId, nameof(targetId));
            if (IsIdInUse(normalizedId)) {
                throw new ArgumentException($"A flowchart item with id '{normalizedId}' already exists.", nameof(id));
            }

            ValidatePlacement(placement, nameof(placement));
            ValidateNonNegative(gapInches, nameof(gap));
            VisioCalloutOptions options = CreateCalloutOptions();
            configure?.Invoke(options);
            ValidatePositive(options.WidthInches, nameof(options.Width));
            ValidatePositive(options.HeightInches, nameof(options.Height));
            _callouts.Add(new CalloutItem(normalizedTargetId, normalizedId, text ?? string.Empty, placement, gapInches, options));
            return this;
        }

        internal VisioPage Build() {
            if (_built) {
                throw new InvalidOperationException("This flowchart builder has already produced a page.");
            }

            _built = true;
            if (_nodes.Count == 0) {
                throw new InvalidOperationException("A flowchart requires at least one node.");
            }

            bool previousMastersByDefault = _document.UseMastersByDefault;
            _document.UseMastersByDefault = false;
            try {
                VisioPage page = _document.AddPageInches(_pageName, _pageWidth, _pageHeight, _unit);
                page.Grid(visible: false, snap: true);
                PlaceNodes(page);
                ConnectNodes(page);
                AddCallouts(page);
                AddTitle(page);
                _document.RequestRecalcOnOpen();
                return page;
            } finally {
                _document.UseMastersByDefault = previousMastersByDefault;
            }
        }

        private VisioFlowchartBuilder AddNode(string id, string text, VisioFlowchartNodeKind kind, bool connectFromPrevious) {
            string normalizedId = RequireId(id, nameof(id), "Flowchart node id");
            if (IsIdInUse(normalizedId)) {
                throw new ArgumentException($"A flowchart item with id '{normalizedId}' already exists.", nameof(id));
            }

            Node node = new Node(normalizedId, text ?? string.Empty, kind);
            if (connectFromPrevious && _nodes.Count > 0) {
                _edges.Add(new Edge(_nodes[_nodes.Count - 1].Id, normalizedId, null, automatic: true));
            }

            _nodes.Add(node);
            _nodesById.Add(normalizedId, node);
            return this;
        }

        private void PlaceNodes(VisioPage page) {
            if (_layout == VisioFlowchartLayout.TwoColumnContinuation && TryGetContinuationSplit(out int splitIndex)) {
                PlaceColumn(page, 0, splitIndex, _pageWidth * 0.28);
                PlaceColumn(page, splitIndex, _nodes.Count, _pageWidth * 0.72);
                return;
            }

            PlaceColumn(page, 0, _nodes.Count, _pageWidth / 2D);
        }

        private bool TryGetContinuationSplit(out int splitIndex) {
            for (int i = 0; i < _nodes.Count; i++) {
                if (_nodes[i].Kind == VisioFlowchartNodeKind.Continuation) {
                    splitIndex = i;
                    return i > 0;
                }
            }

            splitIndex = -1;
            return false;
        }

        private void PlaceColumn(VisioPage page, int startIndex, int endIndex, double x) {
            double y = _pageHeight - _topMargin - HeaderHeight;
            for (int i = startIndex; i < endIndex; i++) {
                Node node = _nodes[i];
                GetNodeSize(node.Kind, out double width, out double height);
                y -= height / 2D;
                node.Shape = CreateShape(page, node, x, y, width, height);
                y -= height / 2D + _verticalGap;
            }

            if (y < _bottomMargin) {
                page.HeightInches = (_pageHeight + (_bottomMargin - y)).ToInches(_unit);
            }
        }

        private double HeaderHeight => string.IsNullOrWhiteSpace(_titleText) ? 0D : _titleHeight + _titleGap;

        private void AddTitle(VisioPage page) {
            if (string.IsNullOrWhiteSpace(_titleText)) {
                return;
            }

            double y = _pageHeight - _topMargin - (_titleHeight / 2D);
            double width = Math.Max(1D, _pageWidth - 1.2D);
            VisioShape title = page.AddTextBoxInches(_titleId, _pageWidth / 2D, y, width, _titleHeight, _titleText, _unit);
            title.TextStyle = _theme.TitleText.Clone();
            VisioSemanticUserCells.MarkGeneratedAdornment(title);
        }

        private VisioShape CreateShape(VisioPage page, Node node, double x, double y, double width, double height) {
            string nameU;
            VisioShapeStyle style;
            switch (node.Kind) {
                case VisioFlowchartNodeKind.Start:
                case VisioFlowchartNodeKind.End:
                    nameU = "Ellipse";
                    style = _theme.Success;
                    break;
                case VisioFlowchartNodeKind.Decision:
                    nameU = "Decision";
                    style = _theme.Decision;
                    break;
                case VisioFlowchartNodeKind.Data:
                    nameU = "Data";
                    style = _theme.Primary;
                    break;
                case VisioFlowchartNodeKind.OffPageReference:
                    nameU = "Off-page reference";
                    style = _theme.Marker;
                    break;
                case VisioFlowchartNodeKind.Continuation:
                    nameU = "Circle";
                    style = _theme.Marker;
                    break;
                default:
                    nameU = "Process";
                    style = _theme.Primary;
                    break;
            }

            VisioShape shape = page.AddStencilShapeInches(VisioStencils.Flowchart, GetNodeStencilId(node.Kind), node.Id, x, y, width, height, node.Text);
            shape.NameU = nameU;
            style.ApplyTo(shape);

            return shape;
        }

        private void ConnectNodes(VisioPage page) {
            int branchRouteIndex = 0;
            for (int i = 0; i < _edges.Count; i++) {
                Edge edge = _edges[i];
                Node from = _nodesById[edge.FromId];
                Node to = _nodesById[edge.ToId];
                if (from.Shape == null || to.Shape == null) {
                    throw new InvalidOperationException("Flowchart nodes must be placed before connectors are created.");
                }

                bool routeBranch = ShouldRouteBranch(edge, from, to);
                if (routeBranch) {
                    ResolveBranchSides(from.Shape, to.Shape, out VisioSide branchFromSide, out VisioSide branchToSide);
                    AddConnector(page, edge, from.Shape, to.Shape, branchFromSide, branchToSide, routeBranch, branchRouteIndex++);
                    continue;
                }

                ResolveSides(from.Shape, to.Shape, out VisioSide fromSide, out VisioSide toSide);
                AddConnector(page, edge, from.Shape, to.Shape, fromSide, toSide, routeBranch: false, branchRouteIndex: 0);
            }
        }

        private VisioConnector AddConnector(
            VisioPage page,
            Edge edge,
            VisioShape from,
            VisioShape to,
            VisioSide fromSide,
            VisioSide toSide,
            bool routeBranch,
            int branchRouteIndex) {
            VisioConnector connector = page.AddConnector(from, to, ConnectorKind.RightAngle, fromSide, toSide);
            connector.Label = edge.Label;
            _theme.Connector.ApplyTo(connector);
            connector.EndArrow = OfficeLineMarkerKind.Triangle;

            if (routeBranch) {
                RouteBranchConnector(page, connector, branchRouteIndex);
            }

            if (!string.IsNullOrWhiteSpace(edge.Label)) {
                connector.PlaceLabelInches(0.5D, offsetY: 0.18D);
            }

            return connector;
        }

        private void AddCallouts(VisioPage page) {
            foreach (CalloutItem callout in _callouts) {
                Node target = _nodesById[callout.TargetId];
                if (target.Shape == null) {
                    throw new InvalidOperationException("Flowchart nodes must be placed before callouts are created.");
                }

                if (callout.UsePlacement) {
                    page.AddCalloutInches(target.Shape, callout.Id, callout.Text, callout.Placement, callout.Gap, callout.Options);
                } else {
                    page.AddCalloutInches(target.Shape, callout.Id, callout.Text, callout.PinX, callout.PinY, callout.Options);
                }
            }
        }

        private VisioCalloutOptions CreateCalloutOptions() {
            VisioConnectorStyle leaderStyle = _theme.Connector.Clone();
            leaderStyle.RoutingKind = ConnectorKind.RightAngle;
            leaderStyle.EndArrow = OfficeLineMarkerKind.None;
            leaderStyle.LineWeight = Math.Max(0.012D, leaderStyle.LineWeight);
            VisioShapeStyle shapeStyle = _theme.Marker.Clone();
            shapeStyle.LineWeight = Math.Max(0.012D, shapeStyle.LineWeight);
            return new VisioCalloutOptions {
                ShapeStyle = shapeStyle,
                LeaderStyle = leaderStyle,
                RouteOffset = OfficeLength.Inches(0.08D)
            };
        }

        private bool ShouldRouteBranch(Edge edge, Node from, Node to) {
            if (!_routeBranches || edge.Automatic) {
                return false;
            }

            int fromIndex = _nodes.IndexOf(from);
            int toIndex = _nodes.IndexOf(to);
            if (fromIndex < 0 || toIndex < 0) {
                return false;
            }

            if (Math.Abs(fromIndex - toIndex) > 1 || toIndex < fromIndex) {
                return true;
            }

            if (from.Shape != null && to.Shape != null) {
                double horizontalDistance = Math.Abs(to.Shape.PinXInches - from.Shape.PinXInches);
                return horizontalDistance > Math.Max(_layoutOptions.ProcessWidthInches, _layoutOptions.DecisionWidthInches) * 0.9D;
            }

            return false;
        }

        private void RouteBranchConnector(VisioPage page, VisioConnector connector, int branchRouteIndex) {
            VisioShapeBounds fromBounds = VisioConnectorEndpoints.Bounds(connector, true);
            VisioShapeBounds toBounds = VisioConnectorEndpoints.Bounds(connector, false);
            double branchLaneSpacing = _branchLaneSpacing.ToInches(_unit);
            double routeOffset = (branchRouteIndex % 3) * (branchLaneSpacing * 0.5D);

            if (fromBounds.RightInches < toBounds.LeftInches || toBounds.RightInches < fromBounds.LeftInches) {
                double laneX = fromBounds.RightInches < toBounds.LeftInches
                    ? (fromBounds.RightInches + toBounds.LeftInches) / 2D
                    : (toBounds.RightInches + fromBounds.LeftInches) / 2D;
                connector.RouteThrough(
                    new VisioConnectorWaypoint(laneX, fromBounds.CenterYInches),
                    new VisioConnectorWaypoint(laneX, toBounds.CenterYInches));
                return;
            }

            bool routeLeft = toBounds.CenterYInches >= fromBounds.CenterYInches;
            double laneXCandidate = routeLeft
                ? Math.Min(fromBounds.LeftInches, toBounds.LeftInches) - branchLaneSpacing - routeOffset
                : Math.Max(fromBounds.RightInches, toBounds.RightInches) + branchLaneSpacing + routeOffset;

            if (laneXCandidate < branchLaneSpacing) {
                laneXCandidate = Math.Max(fromBounds.RightInches, toBounds.RightInches) + branchLaneSpacing + routeOffset;
            } else if (laneXCandidate > page.WidthInches - branchLaneSpacing) {
                laneXCandidate = Math.Min(fromBounds.LeftInches, toBounds.LeftInches) - branchLaneSpacing - routeOffset;
            }

            connector.RouteThrough(
                new VisioConnectorWaypoint(laneXCandidate, fromBounds.CenterYInches),
                new VisioConnectorWaypoint(laneXCandidate, toBounds.CenterYInches));
        }

        private static void ResolveBranchSides(VisioShape from, VisioShape to, out VisioSide fromSide, out VisioSide toSide) {
            VisioShapeBounds fromBounds = from.GetShapeBounds();
            VisioShapeBounds toBounds = to.GetShapeBounds();
            if (fromBounds.RightInches < toBounds.LeftInches) {
                fromSide = VisioSide.Right;
                toSide = VisioSide.Left;
                return;
            }

            if (toBounds.RightInches < fromBounds.LeftInches) {
                fromSide = VisioSide.Left;
                toSide = VisioSide.Right;
                return;
            }

            bool routeLeft = toBounds.CenterYInches >= fromBounds.CenterYInches;
            fromSide = routeLeft ? VisioSide.Left : VisioSide.Right;
            toSide = routeLeft ? VisioSide.Left : VisioSide.Right;
        }

        private void GetNodeSize(VisioFlowchartNodeKind kind, out double width, out double height) {
            switch (kind) {
                case VisioFlowchartNodeKind.Decision:
                    width = _layoutOptions.DecisionWidthInches;
                    height = _layoutOptions.DecisionHeightInches;
                    break;
                case VisioFlowchartNodeKind.Start:
                case VisioFlowchartNodeKind.End:
                    width = _layoutOptions.TerminatorWidthInches;
                    height = _layoutOptions.TerminatorHeightInches;
                    break;
                case VisioFlowchartNodeKind.Continuation:
                    width = _layoutOptions.MarkerDiameterInches;
                    height = _layoutOptions.MarkerDiameterInches;
                    break;
                case VisioFlowchartNodeKind.OffPageReference:
                    width = _layoutOptions.MarkerDiameterInches * 1.35;
                    height = _layoutOptions.MarkerDiameterInches * 1.35;
                    break;
                default:
                    width = _layoutOptions.ProcessWidthInches;
                    height = _layoutOptions.ProcessHeightInches;
                    break;
            }
        }

        private static string GetNodeStencilId(VisioFlowchartNodeKind kind) {
            switch (kind) {
                case VisioFlowchartNodeKind.Decision:
                    return "flow.decision";
                case VisioFlowchartNodeKind.Data:
                    return "flow.data";
                case VisioFlowchartNodeKind.OffPageReference:
                    return "flow.off-page-reference";
                case VisioFlowchartNodeKind.Continuation:
                    return "flow.continuation";
                case VisioFlowchartNodeKind.Start:
                case VisioFlowchartNodeKind.End:
                    return "flow.start-end";
                default:
                    return "flow.process";
            }
        }

        private static void ResolveSides(VisioShape from, VisioShape to, out VisioSide fromSide, out VisioSide toSide) {
            double dx = to.PinXInches - from.PinXInches;
            double dy = to.PinYInches - from.PinYInches;
            if (Math.Abs(dx) > Math.Abs(dy)) {
                if (dx >= 0) {
                    fromSide = VisioSide.Right;
                    toSide = VisioSide.Left;
                } else {
                    fromSide = VisioSide.Left;
                    toSide = VisioSide.Right;
                }
            } else if (dy >= 0) {
                fromSide = VisioSide.Top;
                toSide = VisioSide.Bottom;
            } else {
                fromSide = VisioSide.Bottom;
                toSide = VisioSide.Top;
            }
        }

        private void EnsureKnownNode(string id, string parameterName) {
            string normalizedId = RequireId(id, parameterName, "Flowchart node id");
            if (!_nodesById.ContainsKey(normalizedId)) {
                throw new ArgumentException($"Unknown flowchart node id '{normalizedId}'.", parameterName);
            }
        }

        private bool IsIdInUse(string id) {
            if (!string.IsNullOrWhiteSpace(_titleText) && string.Equals(id, _titleId, StringComparison.Ordinal)) {
                return true;
            }

            if (_nodesById.ContainsKey(id)) {
                return true;
            }

            foreach (CalloutItem callout in _callouts) {
                if (string.Equals(callout.Id, id, StringComparison.Ordinal)) {
                    return true;
                }
            }

            return false;
        }

        private string CreateCalloutId(string targetId) {
            string id = targetId + "-callout";
            if (!IsIdInUse(id)) {
                return id;
            }

            int index = 2;
            while (IsIdInUse(id + "-" + index)) {
                index++;
            }

            return id + "-" + index;
        }

        private static string RequireId(string id, string parameterName, string label) {
            if (string.IsNullOrWhiteSpace(id)) {
                throw new ArgumentException(label + " cannot be null or whitespace.", parameterName);
            }

            return id.Trim();
        }

        private static void ValidateFinite(double value, string parameterName) {
            if (double.IsNaN(value) || double.IsInfinity(value)) {
                throw new ArgumentOutOfRangeException(parameterName, "Value must be a finite number.");
            }
        }

        private static void ValidatePlacement(VisioSide placement, string parameterName) {
            if (placement == VisioSide.Auto || !Enum.IsDefined(typeof(VisioSide), placement)) {
                throw new ArgumentOutOfRangeException(parameterName, "Placement must be Left, Right, Bottom, or Top.");
            }
        }

        private static void ValidatePositive(double value, string parameterName) {
            if (double.IsNaN(value) || double.IsInfinity(value) || value <= 0) {
                throw new ArgumentOutOfRangeException(parameterName, "Value must be a finite positive number.");
            }
        }

        private static void ValidateNonNegative(double value, string parameterName) {
            if (double.IsNaN(value) || double.IsInfinity(value) || value < 0) {
                throw new ArgumentOutOfRangeException(parameterName, "Value must be a finite non-negative number.");
            }
        }
    }
}
