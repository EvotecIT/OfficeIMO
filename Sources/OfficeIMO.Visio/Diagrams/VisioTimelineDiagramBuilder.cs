using System.Globalization;

using OfficeIMO.Visio.Stencils;

using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio.Diagrams {
    /// <summary>
    /// High-level builder for dependency-free timelines with date-scaled
    /// milestones, spans, lanes, and clean label stacking.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioTimelineDiagramBuilder {
        private sealed class MilestoneItem {
            public MilestoneItem(string id, string text, DateTime date, VisioTimelineMilestoneKind kind, VisioTimelinePlacement placement) {
                Id = id;
                Text = text;
                Date = date;
                Kind = kind;
                Placement = placement;
            }

            public string Id { get; }

            public string Text { get; }

            public DateTime Date { get; }

            public VisioTimelineMilestoneKind Kind { get; }

            public VisioTimelinePlacement Placement { get; }

            public VisioShape? MarkerShape { get; set; }
        }

        private sealed class SpanItem {
            public SpanItem(string id, string text, DateTime start, DateTime end, int lane, VisioTimelinePlacement placement) {
                Id = id;
                Text = text;
                Start = start;
                End = end;
                Lane = lane;
                Placement = placement;
            }

            public string Id { get; }

            public string Text { get; }

            public DateTime Start { get; }

            public DateTime End { get; }

            public int Lane { get; }

            public VisioTimelinePlacement Placement { get; }

            public VisioShape? Shape { get; set; }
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

        private readonly VisioDocument _document;
        private readonly string _pageName;
        private readonly List<MilestoneItem> _milestones = new();
        private readonly Dictionary<string, MilestoneItem> _milestonesById = new(StringComparer.Ordinal);
        private readonly List<SpanItem> _spans = new();
        private readonly Dictionary<string, SpanItem> _spansById = new(StringComparer.Ordinal);
        private readonly List<CalloutItem> _callouts = new();
        private readonly HashSet<string> _shapeIds = new(StringComparer.Ordinal);
        private readonly Dictionary<string, int> _nextCalloutIndexByTarget = new(StringComparer.Ordinal);
        private VisioStyleTheme _theme = VisioStyleTheme.Modern();
        private readonly VisioMeasurementUnit _unit = VisioMeasurementUnit.Inches;
        private DateTime? _startDate;
        private DateTime? _endDate;
        private double _pageWidth = 14;
        private double _pageHeight = 8.5;
        private double _leftMargin = 0.8;
        private double _rightMargin = 0.8;
        private double _topMargin = 0.7;
        private double _bottomMargin = 0.7;
        private double _axisY = 4.1;
        private double _axisHeight = 0.06;
        private double _milestoneSize = 0.24;
        private double _labelWidth = 1.45;
        private double _labelHeight = 0.48;
        private double _labelGap = 0.18;
        private double _spanHeight = 0.28;
        private double _spanLaneGap = 0.16;
        private string? _titleText;
        private string _titleId = "title";
        private double _titleHeight = 0.45;
        private double _titleGap = 0.35;
        private bool _built;

        internal VisioTimelineDiagramBuilder(VisioDocument document, string pageName) {
            _document = document ?? throw new ArgumentNullException(nameof(document));
            _pageName = string.IsNullOrWhiteSpace(pageName) ? "Timeline" : pageName;
            _shapeIds.Add("timeline-axis");
            _shapeIds.Add("timeline-start-label");
            _shapeIds.Add("timeline-end-label");
        }

        /// <summary>Sets the size of the generated page.</summary>
        /// <param name="width">Page width.</param>
        /// <param name="height">Page height.</param>
        public VisioTimelineDiagramBuilder PageSize(OfficeLength width, OfficeLength height) {
            ValidatePositive(width.ToInches(), nameof(width));
            ValidatePositive(height.ToInches(), nameof(height));
            _pageWidth = width.ToInches();
            _pageHeight = height.ToInches();
            return this;
        }

        /// <summary>Sets the visual theme.</summary>
        public VisioTimelineDiagramBuilder Theme(VisioStyleTheme theme) {
            _theme = (theme ?? throw new ArgumentNullException(nameof(theme))).Clone();
            return this;
        }

        /// <summary>Sets the timeline date range. If omitted, the range is inferred from milestones and spans.</summary>
        public VisioTimelineDiagramBuilder Range(DateTime start, DateTime end) {
            if (end <= start) {
                throw new ArgumentException("Timeline end date must be after the start date.", nameof(end));
            }

            _startDate = start.Date;
            _endDate = end.Date;
            return this;
        }

        /// <summary>Sets outer page margins.</summary>
        public VisioTimelineDiagramBuilder Margins(OfficeLength left, OfficeLength top, OfficeLength? right = null, OfficeLength? bottom = null) {
            double leftInches = left.ToInches();
            double topInches = top.ToInches();
            double rightInches = (right ?? OfficeLength.Inches(0.8D)).ToInches();
            double bottomInches = (bottom ?? OfficeLength.Inches(0.7D)).ToInches();
            ValidateNonNegative(leftInches, nameof(left));
            ValidateNonNegative(topInches, nameof(top));
            ValidateNonNegative(rightInches, nameof(right));
            ValidateNonNegative(bottomInches, nameof(bottom));
            _leftMargin = leftInches;
            _topMargin = topInches;
            _rightMargin = rightInches;
            _bottomMargin = bottomInches;
            return this;
        }

        /// <summary>Sets the vertical axis position from the bottom of the page.</summary>
        public VisioTimelineDiagramBuilder AxisY(OfficeLength y) {
            double yInches = y.ToInches();
            ValidatePositive(yInches, nameof(y));
            _axisY = yInches;
            return this;
        }

        /// <summary>Sets default milestone marker and label sizes.</summary>
        public VisioTimelineDiagramBuilder MilestoneSize(OfficeLength markerSize, OfficeLength labelWidth, OfficeLength? labelHeight = null) {
            double markerSizeInches = markerSize.ToInches();
            double labelWidthInches = labelWidth.ToInches();
            double labelHeightInches = (labelHeight ?? OfficeLength.Inches(0.48D)).ToInches();
            ValidatePositive(markerSizeInches, nameof(markerSize));
            ValidatePositive(labelWidthInches, nameof(labelWidth));
            ValidatePositive(labelHeightInches, nameof(labelHeight));
            _milestoneSize = markerSizeInches;
            _labelWidth = labelWidthInches;
            _labelHeight = labelHeightInches;
            return this;
        }

        /// <summary>Sets span bar sizing.</summary>
        public VisioTimelineDiagramBuilder SpanSize(OfficeLength height, OfficeLength? laneGap = null) {
            double heightInches = height.ToInches();
            double laneGapInches = (laneGap ?? OfficeLength.Inches(0.16D)).ToInches();
            ValidatePositive(heightInches, nameof(height));
            ValidateNonNegative(laneGapInches, nameof(laneGap));
            _spanHeight = heightInches;
            _spanLaneGap = laneGapInches;
            return this;
        }

        /// <summary>Adds a centered editable title above the generated timeline.</summary>
        public VisioTimelineDiagramBuilder Title(string? text = null, string id = "title", OfficeLength? height = null, OfficeLength? gap = null) {
            double heightInches = (height ?? OfficeLength.Inches(0.45D)).ToInches();
            double gapInches = (gap ?? OfficeLength.Inches(0.35D)).ToInches();
            string normalizedId = RequireId(id, nameof(id), "Title id");
            bool replacesExistingTitle = _titleText != null;
            if (IsShapeIdInUse(normalizedId) &&
                (!replacesExistingTitle || !string.Equals(_titleId, normalizedId, StringComparison.Ordinal))) {
                throw new ArgumentException($"A timeline item with shape id '{normalizedId}' already exists.", nameof(id));
            }

            ValidatePositive(heightInches, nameof(height));
            ValidateNonNegative(gapInches, nameof(gap));
            if (replacesExistingTitle && !string.Equals(_titleId, normalizedId, StringComparison.Ordinal)) {
                _shapeIds.Remove(_titleId);
            }

            _titleText = string.IsNullOrWhiteSpace(text) ? _pageName : text;
            _titleId = normalizedId;
            _titleHeight = heightInches;
            _titleGap = gapInches;
            _shapeIds.Add(normalizedId);
            return this;
        }

        /// <summary>Adds a milestone, a standard one unless <paramref name="kind"/> names another semantic kind.</summary>
        public VisioTimelineDiagramBuilder Milestone(string id, DateTime date, string text, VisioTimelinePlacement placement = VisioTimelinePlacement.Auto,
            VisioTimelineMilestoneKind kind = VisioTimelineMilestoneKind.Milestone) =>
            AddMilestone(id, date, text, kind, placement);

        /// <summary>Adds a release/delivery milestone.</summary>
        public VisioTimelineDiagramBuilder Release(string id, DateTime date, string text, VisioTimelinePlacement placement = VisioTimelinePlacement.Auto) =>
            AddMilestone(id, date, text, VisioTimelineMilestoneKind.Release, placement);

        /// <summary>Adds a decision/approval milestone.</summary>
        public VisioTimelineDiagramBuilder Decision(string id, DateTime date, string text, VisioTimelinePlacement placement = VisioTimelinePlacement.Auto) =>
            AddMilestone(id, date, text, VisioTimelineMilestoneKind.Decision, placement);

        /// <summary>Adds a risk/issue milestone.</summary>
        public VisioTimelineDiagramBuilder Risk(string id, DateTime date, string text, VisioTimelinePlacement placement = VisioTimelinePlacement.Auto) =>
            AddMilestone(id, date, text, VisioTimelineMilestoneKind.Risk, placement);

        private VisioTimelineDiagramBuilder AddMilestone(string id, DateTime date, string text, VisioTimelineMilestoneKind kind, VisioTimelinePlacement placement = VisioTimelinePlacement.Auto) {
            string normalizedId = RequireId(id, nameof(id), "Milestone id");
            if (IsTimelineItemIdInUse(normalizedId) || IsShapeIdInUse(normalizedId) || IsShapeIdInUse(GetMilestoneLabelId(normalizedId))) {
                throw new ArgumentException($"A timeline item with shape id '{normalizedId}' already exists.", nameof(id));
            }

            if (!Enum.IsDefined(typeof(VisioTimelineMilestoneKind), kind)) {
                throw new ArgumentOutOfRangeException(nameof(kind));
            }

            if (!Enum.IsDefined(typeof(VisioTimelinePlacement), placement)) {
                throw new ArgumentOutOfRangeException(nameof(placement));
            }

            MilestoneItem item = new(normalizedId, text ?? string.Empty, date.Date, kind, placement);
            _milestones.Add(item);
            _milestonesById.Add(normalizedId, item);
            _shapeIds.Add(normalizedId);
            _shapeIds.Add(GetMilestoneLabelId(normalizedId));
            return this;
        }

        /// <summary>Adds a span bar between two dates.</summary>
        public VisioTimelineDiagramBuilder Span(string id, DateTime start, DateTime end, string text, int lane = 0, VisioTimelinePlacement placement = VisioTimelinePlacement.Above) {
            string normalizedId = RequireId(id, nameof(id), "Span id");
            if (IsTimelineItemIdInUse(normalizedId) || IsShapeIdInUse(normalizedId)) {
                throw new ArgumentException($"A timeline item with shape id '{normalizedId}' already exists.", nameof(id));
            }

            if (end <= start) {
                throw new ArgumentException("Timeline span end date must be after the start date.", nameof(end));
            }

            if (lane < 0) {
                throw new ArgumentOutOfRangeException(nameof(lane), "Lane must be zero or greater.");
            }

            if (!Enum.IsDefined(typeof(VisioTimelinePlacement), placement) || placement == VisioTimelinePlacement.Auto) {
                throw new ArgumentOutOfRangeException(nameof(placement), "Timeline span placement must be Above or Below.");
            }

            SpanItem item = new(normalizedId, text ?? string.Empty, start.Date, end.Date, lane, placement);
            _spans.Add(item);
            _spansById.Add(normalizedId, item);
            _shapeIds.Add(normalizedId);
            return this;
        }

        /// <summary>Adds a semantic callout connected to a known timeline milestone or span using a generated callout id.</summary>
        public VisioTimelineDiagramBuilder Callout(string targetId, string text, OfficeLength pinX, OfficeLength pinY, Action<VisioCalloutOptions>? configure = null) {
            string normalizedTargetId = RequireId(targetId, nameof(targetId), "Callout target id");
            EnsureKnownTimelineItem(normalizedTargetId, nameof(targetId));
            return Callout(normalizedTargetId, CreateCalloutId(normalizedTargetId), text, pinX, pinY, configure);
        }

        /// <summary>Adds a semantic callout connected to a known timeline milestone or span.</summary>
        public VisioTimelineDiagramBuilder Callout(string targetId, string id, string text, OfficeLength pinX, OfficeLength pinY, Action<VisioCalloutOptions>? configure = null) {
            double pinXInches = pinX.ToInches();
            double pinYInches = pinY.ToInches();
            string normalizedTargetId = RequireId(targetId, nameof(targetId), "Callout target id");
            string normalizedId = RequireId(id, nameof(id), "Callout id");
            EnsureKnownTimelineItem(normalizedTargetId, nameof(targetId));
            if (IsShapeIdInUse(normalizedId)) {
                throw new ArgumentException($"A timeline item with shape id '{normalizedId}' already exists.", nameof(id));
            }

            ValidateFinite(pinXInches, nameof(pinX));
            ValidateFinite(pinYInches, nameof(pinY));
            VisioCalloutOptions options = CreateCalloutOptions();
            configure?.Invoke(options);
            ValidatePositive(options.WidthInches, nameof(options.Width));
            ValidatePositive(options.HeightInches, nameof(options.Height));
            _callouts.Add(new CalloutItem(normalizedTargetId, normalizedId, text ?? string.Empty, pinXInches, pinYInches, options));
            _shapeIds.Add(normalizedId);
            return this;
        }

        /// <summary>Adds a semantic callout placed beside a known timeline milestone or span using a generated callout id.</summary>
        public VisioTimelineDiagramBuilder Callout(string targetId, string text, VisioSide placement, OfficeLength? gap = null, Action<VisioCalloutOptions>? configure = null) {
            string normalizedTargetId = RequireId(targetId, nameof(targetId), "Callout target id");
            EnsureKnownTimelineItem(normalizedTargetId, nameof(targetId));
            return Callout(normalizedTargetId, CreateCalloutId(normalizedTargetId), text, placement, gap, configure);
        }

        /// <summary>Adds a semantic callout placed beside a known timeline milestone or span.</summary>
        public VisioTimelineDiagramBuilder Callout(string targetId, string id, string text, VisioSide placement, OfficeLength? gap = null, Action<VisioCalloutOptions>? configure = null) {
            double gapInches = (gap ?? OfficeLength.Inches(0.35D)).ToInches();
            string normalizedTargetId = RequireId(targetId, nameof(targetId), "Callout target id");
            string normalizedId = RequireId(id, nameof(id), "Callout id");
            EnsureKnownTimelineItem(normalizedTargetId, nameof(targetId));
            if (IsShapeIdInUse(normalizedId)) {
                throw new ArgumentException($"A timeline item with shape id '{normalizedId}' already exists.", nameof(id));
            }

            ValidatePlacement(placement, nameof(placement));
            ValidateNonNegative(gapInches, nameof(gap));
            VisioCalloutOptions options = CreateCalloutOptions();
            configure?.Invoke(options);
            ValidatePositive(options.WidthInches, nameof(options.Width));
            ValidatePositive(options.HeightInches, nameof(options.Height));
            _callouts.Add(new CalloutItem(normalizedTargetId, normalizedId, text ?? string.Empty, placement, gapInches, options));
            _shapeIds.Add(normalizedId);
            return this;
        }

        internal VisioPage Build() {
            if (_built) {
                throw new InvalidOperationException("This timeline builder has already produced a page.");
            }

            _built = true;
            if (_milestones.Count == 0 && _spans.Count == 0) {
                throw new InvalidOperationException("A timeline requires at least one milestone or span.");
            }

            ResolveRange(out DateTime start, out DateTime end);
            EnsurePageCanFit();

            VisioPage page = _document.AddPageInches(_pageName, _pageWidth, _pageHeight, _unit);
            page.Grid(visible: false, snap: true);
            AddAxis(page, start, end);
            AddSpans(page, start, end);
            AddMilestones(page, start, end);
            AddCallouts(page);
            AddTitle(page);
            EnsureSideCalloutsFitPage(page);
            _document.RequestRecalcOnOpen();
            return page;
        }

        private void ResolveRange(out DateTime start, out DateTime end) {
            if (_startDate.HasValue && _endDate.HasValue) {
                start = _startDate.Value;
                end = _endDate.Value;
            } else {
                start = DateTime.MaxValue;
                end = DateTime.MinValue;
                foreach (MilestoneItem milestone in _milestones) {
                    start = Min(start, milestone.Date);
                    end = Max(end, milestone.Date);
                }

                foreach (SpanItem span in _spans) {
                    start = Min(start, span.Start);
                    end = Max(end, span.End);
                }

                if (start == DateTime.MaxValue || end == DateTime.MinValue) {
                    throw new InvalidOperationException("A timeline requires at least one dated item.");
                }

                if (start == end) {
                    end = start.AddDays(1);
                }
            }

            foreach (MilestoneItem milestone in _milestones) {
                EnsureDateInRange(milestone.Date, start, end, milestone.Id);
            }

            foreach (SpanItem span in _spans) {
                EnsureDateInRange(span.Start, start, end, span.Id);
                EnsureDateInRange(span.End, start, end, span.Id);
            }
        }

        private void EnsurePageCanFit() {
            double minimumAxisY = _bottomMargin + 1.2D;
            double maximumAxisY = Math.Max(minimumAxisY, _pageHeight - _topMargin - HeaderHeight - 1.2D);
            _axisY = Math.Min(Math.Max(_axisY, minimumAxisY), maximumAxisY);
            int aboveSpanLanes = GetMaxSpanLane(VisioTimelinePlacement.Above) + 1;
            int belowSpanLanes = GetMaxSpanLane(VisioTimelinePlacement.Below) + 1;
            double aboveNeeded = _topMargin + HeaderHeight + RequiredDistanceFromAxis(Math.Max(0, aboveSpanLanes)) + 0.25D;
            double belowNeeded = _bottomMargin + RequiredDistanceFromAxis(Math.Max(0, belowSpanLanes)) + 0.25D;
            if (_pageHeight - _axisY < aboveNeeded) {
                _pageHeight = _axisY + aboveNeeded;
            }

            if (_axisY < belowNeeded) {
                double delta = belowNeeded - _axisY;
                _pageHeight += delta;
                _axisY += delta;
            }
        }

        private void AddTitle(VisioPage page) {
            if (string.IsNullOrWhiteSpace(_titleText)) {
                return;
            }

            double y = _pageHeight - _topMargin - (_titleHeight / 2D);
            VisioShape title = page.AddTextBoxInches(_titleId, _pageWidth / 2D, y, Math.Max(1D, _pageWidth - _leftMargin - _rightMargin), _titleHeight, _titleText, _unit);
            title.TextStyle = CreateTitleTextStyle();
            VisioSemanticUserCells.MarkGeneratedAdornment(title);
        }

        private VisioTextStyle CreateTitleTextStyle() => VisioDiagramTitleStyles.Create(_theme);

        private void AddAxis(VisioPage page, DateTime start, DateTime end) {
            double width = TimelineWidth();
            VisioShape axis = page.AddStencilShapeInches(VisioStencils.Timeline, "time.axis", "timeline-axis", _leftMargin + (width / 2D), _axisY, width, _axisHeight, string.Empty);
            _theme.Emphasis.ApplyTo(axis);

            AddTick(page, "timeline-start", start, start);
            AddTick(page, "timeline-end", end, start);
        }

        private void AddTick(VisioPage page, string id, DateTime date, DateTime rangeStart) {
            double x = DateX(date, rangeStart, date == rangeStart ? date.AddDays(1) : date);
            if (id == "timeline-end") {
                x = _pageWidth - _rightMargin;
            }

            VisioShape label = page.AddStencilShapeInches(VisioStencils.Timeline, "time.label", id + "-label", x, _axisY - 0.42D, 1.05, 0.28, FormatShortDate(date));
            _theme.Container.ApplyTo(label);
        }

        private void AddSpans(VisioPage page, DateTime start, DateTime end) {
            foreach (SpanItem span in _spans) {
                double startX = DateX(span.Start, start, end);
                double endX = DateX(span.End, start, end);
                double width = Math.Max(0.28D, endX - startX);
                double y = SpanY(span);
                VisioShape shape = page.AddStencilShapeInches(VisioStencils.Timeline, "time.span", span.Id, startX + (width / 2D), y, width, _spanHeight, span.Text);
                _theme.Primary.ApplyTo(shape);
                span.Shape = shape;
            }
        }

        private void AddMilestones(VisioPage page, DateTime start, DateTime end) {
            Dictionary<VisioTimelinePlacement, List<double>> levelRights = new();
            levelRights[VisioTimelinePlacement.Above] = new List<double>();
            levelRights[VisioTimelinePlacement.Below] = new List<double>();

            List<MilestoneItem> ordered = new(_milestones);
            ordered.Sort((first, second) => first.Date.CompareTo(second.Date));
            for (int i = 0; i < ordered.Count; i++) {
                MilestoneItem milestone = ordered[i];
                double x = DateX(milestone.Date, start, end);
                VisioTimelinePlacement placement = ResolvePlacement(milestone, i);
                int level = ResolveLabelLevel(levelRights[placement], x);
                double markerY = placement == VisioTimelinePlacement.Above
                    ? _axisY + 0.28D
                    : _axisY - 0.28D;
                double labelY = placement == VisioTimelinePlacement.Above
                    ? markerY + (_milestoneSize / 2D) + _labelGap + (_labelHeight / 2D) + (level * (_labelHeight + _labelGap))
                    : markerY - (_milestoneSize / 2D) - _labelGap - (_labelHeight / 2D) - (level * (_labelHeight + _labelGap));

                VisioShape marker = page.AddStencilShapeInches(VisioStencils.Timeline, GetMarkerStencilId(milestone.Kind), milestone.Id, x, markerY, _milestoneSize, _milestoneSize, string.Empty);
                GetMilestoneStyle(milestone.Kind).ApplyTo(marker);
                milestone.MarkerShape = marker;

                VisioShape label = page.AddStencilShapeInches(VisioStencils.Timeline, "time.label", GetMilestoneLabelId(milestone.Id), x, labelY, _labelWidth, _labelHeight, GetMilestoneText(milestone));
                GetMilestoneLabelStyle(milestone.Kind).ApplyTo(label);
            }
        }

        private void AddCallouts(VisioPage page) {
            foreach (CalloutItem callout in _callouts) {
                VisioShape? target = GetTimelineItemShape(callout.TargetId);
                if (target == null) {
                    throw new InvalidOperationException("Timeline items must be placed before callouts are created.");
                }

                if (callout.UsePlacement) {
                    page.AddCalloutInches(target, callout.Id, callout.Text, callout.Placement, callout.Gap, callout.Options);
                } else {
                    page.AddCalloutInches(target, callout.Id, callout.Text, callout.PinX, callout.PinY, callout.Options);
                }
            }
        }

        private void EnsureSideCalloutsFitPage(VisioPage page) {
            if (!_callouts.Any(callout => callout.UsePlacement)) {
                return;
            }

            VisioShapeBounds bounds = page.GetContentBounds();
            if (bounds.IsEmpty) {
                return;
            }

            double horizontalMargin = Math.Min(_leftMargin, _rightMargin).ToInches(_unit);
            double verticalMargin = Math.Min(_topMargin, _bottomMargin).ToInches(_unit);
            bool overflows = bounds.LeftInches < horizontalMargin ||
                             bounds.BottomInches < verticalMargin ||
                             bounds.RightInches > page.WidthInches - horizontalMargin ||
                             bounds.TopInches > page.HeightInches - verticalMargin;
            if (overflows) {
                page.FitToContentInches(horizontalMargin, verticalMargin);
            }
        }

        private VisioCalloutOptions CreateCalloutOptions() {
            return new VisioCalloutOptions {
                ShapeStyle = _theme.Container.Clone(),
                LeaderStyle = new VisioConnectorStyle(_theme.Connector.LineColor, Math.Max(0.012D, _theme.Connector.LineWeight), 2, OfficeLineMarkerKind.None) {
                    RoutingKind = ConnectorKind.RightAngle,
                    TextStyle = _theme.Connector.TextStyle?.Clone()
                },
                RouteOffset = OfficeLength.Inches(0.08D)
            };
        }

        private VisioShape? GetTimelineItemShape(string id) {
            if (_milestonesById.TryGetValue(id, out MilestoneItem? milestone)) {
                return milestone.MarkerShape;
            }

            if (_spansById.TryGetValue(id, out SpanItem? span)) {
                return span.Shape;
            }

            return null;
        }

        private int ResolveLabelLevel(List<double> levelRights, double x) {
            double left = x - (_labelWidth / 2D);
            for (int i = 0; i < levelRights.Count; i++) {
                if (levelRights[i] + 0.08D <= left) {
                    levelRights[i] = x + (_labelWidth / 2D);
                    return i;
                }
            }

            levelRights.Add(x + (_labelWidth / 2D));
            return levelRights.Count - 1;
        }

        private VisioTimelinePlacement ResolvePlacement(MilestoneItem milestone, int index) {
            if (milestone.Placement == VisioTimelinePlacement.Above || milestone.Placement == VisioTimelinePlacement.Below) {
                return milestone.Placement;
            }

            return index % 2 == 0 ? VisioTimelinePlacement.Above : VisioTimelinePlacement.Below;
        }

        private double SpanY(SpanItem span) {
            double offset = SpanBaseOffset() + (span.Lane * (_spanHeight + _spanLaneGap));
            return span.Placement == VisioTimelinePlacement.Above
                ? _axisY + offset
                : _axisY - offset;
        }

        private double RequiredDistanceFromAxis(int spanLaneCount) {
            double labelDistance = 0.28D + (_milestoneSize / 2D) + _labelGap + _labelHeight;
            double spanDistance = spanLaneCount == 0
                ? 0D
                : SpanBaseOffset() + ((spanLaneCount - 1) * (_spanHeight + _spanLaneGap)) + (_spanHeight / 2D);
            return Math.Max(labelDistance, spanDistance);
        }

        private double SpanBaseOffset() {
            return _milestoneSize + (_labelGap * 2D) + _labelHeight + (_spanHeight / 2D) + 0.1D;
        }

        private double HeaderHeight => string.IsNullOrWhiteSpace(_titleText) ? 0D : _titleHeight + _titleGap;

        private double DateX(DateTime date, DateTime start, DateTime end) {
            double totalDays = Math.Max(1D, (end - start).TotalDays);
            double position = (date - start).TotalDays / totalDays;
            return _leftMargin + (TimelineWidth() * Math.Max(0D, Math.Min(1D, position)));
        }

        private double TimelineWidth() {
            return Math.Max(1D, _pageWidth - _leftMargin - _rightMargin);
        }

        private int GetMaxSpanLane(VisioTimelinePlacement placement) {
            int max = -1;
            foreach (SpanItem span in _spans) {
                if (span.Placement == placement) {
                    max = Math.Max(max, span.Lane);
                }
            }

            return max;
        }

        private static string GetMarkerStencilId(VisioTimelineMilestoneKind kind) {
            switch (kind) {
                case VisioTimelineMilestoneKind.Release:
                    return "time.release";
                case VisioTimelineMilestoneKind.Decision:
                    return "time.decision";
                case VisioTimelineMilestoneKind.Risk:
                    return "time.risk";
                default:
                    return "time.milestone";
            }
        }

        private VisioShapeStyle GetMilestoneStyle(VisioTimelineMilestoneKind kind) {
            switch (kind) {
                case VisioTimelineMilestoneKind.Release:
                    return _theme.Success;
                case VisioTimelineMilestoneKind.Decision:
                    return _theme.Decision;
                case VisioTimelineMilestoneKind.Risk:
                    return _theme.Emphasis;
                default:
                    return _theme.Marker;
            }
        }

        private VisioShapeStyle GetMilestoneLabelStyle(VisioTimelineMilestoneKind kind) {
            return kind == VisioTimelineMilestoneKind.Risk ? _theme.Emphasis : _theme.Container;
        }

        private static string GetMilestoneText(MilestoneItem milestone) {
            return milestone.Text + Environment.NewLine + FormatShortDate(milestone.Date);
        }

        private bool IsTimelineItemIdInUse(string id) {
            return _milestonesById.ContainsKey(id) || _spansById.ContainsKey(id);
        }

        private bool IsShapeIdInUse(string id) => _shapeIds.Contains(id);

        private void EnsureKnownTimelineItem(string id, string parameterName) {
            if (!_milestonesById.ContainsKey(id) && !_spansById.ContainsKey(id)) {
                throw new ArgumentException($"Unknown timeline item id '{id}'.", parameterName);
            }
        }

        private string CreateCalloutId(string targetId) {
            string id = targetId + "-callout";
            if (!IsShapeIdInUse(id)) {
                _nextCalloutIndexByTarget[targetId] = 2;
                return id;
            }

            int index = _nextCalloutIndexByTarget.TryGetValue(targetId, out int nextIndex) ? nextIndex : 2;
            while (IsShapeIdInUse(id + "-" + index)) {
                index++;
            }

            _nextCalloutIndexByTarget[targetId] = index + 1;
            return id + "-" + index;
        }

        private static string GetMilestoneLabelId(string milestoneId) {
            return milestoneId + "-label";
        }

        private static string FormatShortDate(DateTime date) {
            return date.ToString("MMM d", CultureInfo.InvariantCulture);
        }

        private static void EnsureDateInRange(DateTime date, DateTime start, DateTime end, string id) {
            if (date < start || date > end) {
                throw new ArgumentOutOfRangeException(nameof(date), $"Timeline item '{id}' is outside the configured date range.");
            }
        }

        private static DateTime Min(DateTime first, DateTime second) {
            return first <= second ? first : second;
        }

        private static DateTime Max(DateTime first, DateTime second) {
            return first >= second ? first : second;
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

        private static void ValidatePlacement(VisioSide placement, string parameterName) {
            if (placement == VisioSide.Auto || !Enum.IsDefined(typeof(VisioSide), placement)) {
                throw new ArgumentOutOfRangeException(parameterName, "Placement must be Left, Right, Bottom, or Top.");
            }
        }
    }
}
