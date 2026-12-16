using System.Globalization;
using System.Text;

namespace OfficeIMO.Visio {
/// <summary>
    /// Snapshot of a Visio connector.
    /// </summary>
    public sealed class VisioInspectionConnectorSnapshot {
        internal VisioInspectionConnectorSnapshot(
            string id,
            string? fromId,
            string? toId,
            OfficeIMO.Drawing.OfficePoint startPoint,
            OfficeIMO.Drawing.OfficePoint endPoint,
            string kind,
            string? label,
            bool hasLabelPlacement,
            double? labelPosition,
            double? labelOffsetX,
            double? labelOffsetY,
            double? labelPinX,
            double? labelPinY,
            double? labelResolvedPinX,
            double? labelResolvedPinY,
            double? labelLocPinX,
            double? labelLocPinY,
            double? labelWidth,
            double? labelHeight,
            IReadOnlyList<VisioInspectionWaypointSnapshot> waypoints,
            string lineColor,
            int linePattern,
            double lineWeight,
            string? beginArrow,
            string? endArrow,
            IReadOnlyList<string> layers,
            IReadOnlyList<VisioInspectionShapeDataSnapshot> shapeData,
            IReadOnlyDictionary<string, string> data) {
            Id = id;
            FromId = fromId;
            ToId = toId;
            StartPoint = startPoint;
            EndPoint = endPoint;
            Kind = kind;
            Label = label;
            HasLabelPlacement = hasLabelPlacement;
            LabelPosition = labelPosition;
            LabelOffsetXInches = labelOffsetX;
            LabelOffsetYInches = labelOffsetY;
            LabelPinXInches = labelPinX;
            LabelPinYInches = labelPinY;
            LabelResolvedPinXInches = labelResolvedPinX;
            LabelResolvedPinYInches = labelResolvedPinY;
            LabelLocPinXInches = labelLocPinX;
            LabelLocPinYInches = labelLocPinY;
            LabelWidthInches = labelWidth;
            LabelHeightInches = labelHeight;
            Waypoints = waypoints;
            LineColor = lineColor;
            LinePattern = linePattern;
            LineWeightInches = lineWeight;
            StartArrow = beginArrow;
            EndArrow = endArrow;
            Layers = layers;
            ShapeData = shapeData;
            Data = data;
        }

        /// <summary>Resolved start endpoint in page inches.</summary>
        public OfficeIMO.Drawing.OfficePoint StartPoint { get; }

        /// <summary>Resolved end endpoint in page inches.</summary>
        public OfficeIMO.Drawing.OfficePoint EndPoint { get; }

        /// <summary>Connector identifier.</summary>
        public string Id { get; }

        /// <summary>Source shape identifier, or null for a free endpoint.</summary>
        public string? FromId { get; }

        /// <summary>Target shape identifier, or null for a free endpoint.</summary>
        public string? ToId { get; }

        /// <summary>Connector kind.</summary>
        public string Kind { get; }

        /// <summary>Connector label.</summary>
        public string? Label { get; }

        /// <summary>Whether explicit label placement exists.</summary>
        public bool HasLabelPlacement { get; }

        /// <summary>Relative label position along the connector path, when explicit placement exists.</summary>
        public double? LabelPosition { get; }

        /// <summary>Relative label X offset, when explicit placement exists.</summary>
        public OfficeLength? LabelOffsetX => LabelOffsetXInches.HasValue ? OfficeLength.Inches(LabelOffsetXInches.Value) : (OfficeLength?)null;

        internal double? LabelOffsetXInches { get; }

        /// <summary>Relative label Y offset, when explicit placement exists.</summary>
        public OfficeLength? LabelOffsetY => LabelOffsetYInches.HasValue ? OfficeLength.Inches(LabelOffsetYInches.Value) : (OfficeLength?)null;

        internal double? LabelOffsetYInches { get; }

        /// <summary>Absolute label X coordinate, when the label is pinned to the page.</summary>
        public OfficeLength? LabelPinX => LabelPinXInches.HasValue ? OfficeLength.Inches(LabelPinXInches.Value) : (OfficeLength?)null;

        internal double? LabelPinXInches { get; }

        /// <summary>Absolute label Y coordinate, when the label is pinned to the page.</summary>
        public OfficeLength? LabelPinY => LabelPinYInches.HasValue ? OfficeLength.Inches(LabelPinYInches.Value) : (OfficeLength?)null;

        internal double? LabelPinYInches { get; }

        /// <summary>Resolved page X coordinate for the label pin.</summary>
        public OfficeLength? LabelResolvedPinX => LabelResolvedPinXInches.HasValue ? OfficeLength.Inches(LabelResolvedPinXInches.Value) : (OfficeLength?)null;

        internal double? LabelResolvedPinXInches { get; }

        /// <summary>Resolved page Y coordinate for the label pin.</summary>
        public OfficeLength? LabelResolvedPinY => LabelResolvedPinYInches.HasValue ? OfficeLength.Inches(LabelResolvedPinYInches.Value) : (OfficeLength?)null;

        internal double? LabelResolvedPinYInches { get; }

        /// <summary>Resolved local X pin inside the label text box.</summary>
        public OfficeLength? LabelLocPinX => LabelLocPinXInches.HasValue ? OfficeLength.Inches(LabelLocPinXInches.Value) : (OfficeLength?)null;

        internal double? LabelLocPinXInches { get; }

        /// <summary>Resolved local Y pin inside the label text box.</summary>
        public OfficeLength? LabelLocPinY => LabelLocPinYInches.HasValue ? OfficeLength.Inches(LabelLocPinYInches.Value) : (OfficeLength?)null;

        internal double? LabelLocPinYInches { get; }

        /// <summary>Explicit label width, when explicit placement exists.</summary>
        public OfficeLength? LabelWidth => LabelWidthInches.HasValue ? OfficeLength.Inches(LabelWidthInches.Value) : (OfficeLength?)null;

        internal double? LabelWidthInches { get; }

        /// <summary>Explicit label height, when explicit placement exists.</summary>
        public OfficeLength? LabelHeight => LabelHeightInches.HasValue ? OfficeLength.Inches(LabelHeightInches.Value) : (OfficeLength?)null;

        internal double? LabelHeightInches { get; }

        /// <summary>Explicit connector waypoints.</summary>
        public IReadOnlyList<VisioInspectionWaypointSnapshot> Waypoints { get; }

        /// <summary>Line color as a stable OfficeIMO color string.</summary>
        public string LineColor { get; }

        /// <summary>Visio line pattern value.</summary>
        public int LinePattern { get; }

        /// <summary>Connector line weight.</summary>
        public OfficeLength LineWeight => OfficeLength.Inches(LineWeightInches);

        internal double LineWeightInches { get; }

        /// <summary>Start arrowhead.</summary>
        public string? StartArrow { get; }

        /// <summary>End arrow value.</summary>
        public string? EndArrow { get; }

        /// <summary>Layer names assigned to the connector.</summary>
        public IReadOnlyList<string> Layers { get; }

        /// <summary>Shape Data rows attached to the connector.</summary>
        public IReadOnlyList<VisioInspectionShapeDataSnapshot> ShapeData { get; }

        /// <summary>Arbitrary data attached to the connector.</summary>
        public IReadOnlyDictionary<string, string> Data { get; }

        internal void AppendText(StringBuilder builder, string pagePrefix) {
            string prefix = pagePrefix + ".connector[" + VisioInspectionSnapshot.EscapeKey(Id) + "]";
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".from", FromId);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".to", ToId);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".startX", StartPoint.X);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".startY", StartPoint.Y);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".endX", EndPoint.X);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".endY", EndPoint.Y);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".kind", Kind);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".label", Label);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".hasLabelPlacement", HasLabelPlacement);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".labelPosition", LabelPosition);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".labelOffsetX", LabelOffsetXInches);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".labelOffsetY", LabelOffsetYInches);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".labelPinX", LabelPinXInches);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".labelPinY", LabelPinYInches);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".labelResolvedPinX", LabelResolvedPinXInches);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".labelResolvedPinY", LabelResolvedPinYInches);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".labelLocPinX", LabelLocPinXInches);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".labelLocPinY", LabelLocPinYInches);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".labelWidth", LabelWidthInches);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".labelHeight", LabelHeightInches);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".lineColor", LineColor);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".linePattern", LinePattern);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".lineWeight", LineWeightInches);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".startArrow", StartArrow);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".endArrow", EndArrow);
            VisioInspectionSnapshot.AppendLine(builder, prefix + ".layers", string.Join(",", Layers));

            for (int i = 0; i < Waypoints.Count; i++) {
                string waypointPrefix = prefix + ".waypoint[" + i.ToString(CultureInfo.InvariantCulture) + "]";
                VisioInspectionSnapshot.AppendLine(builder, waypointPrefix + ".x", Waypoints[i].XInches);
                VisioInspectionSnapshot.AppendLine(builder, waypointPrefix + ".y", Waypoints[i].YInches);
            }

            VisioInspectionShapeSnapshot.AppendShapeData(builder, prefix, ShapeData);
            VisioInspectionShapeSnapshot.AppendData(builder, prefix, Data);
        }
    }
}
