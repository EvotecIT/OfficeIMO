using System.Collections.ObjectModel;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    /// <summary>
    /// Snapshot of typed Visio-native container metadata and current membership.
    /// </summary>
    public sealed class VisioContainerInfo {
        internal VisioContainerInfo(
            string id,
            string? text,
            IReadOnlyList<string> memberIds,
            IReadOnlyList<string> parentContainerIds,
            IReadOnlyList<string> nestedContainerIds,
            int nestingDepth,
            double margin,
            double headingHeight,
            bool autoResize,
            bool locked,
            bool noHighlight,
            bool noRibbon,
            int containerStyle,
            int headingStyle,
            Color fillColor,
            Color lineColor,
            double lineWeight,
            int fillPattern,
            int linePattern,
            VisioTextStyle? textStyle) {
            Id = id;
            Text = text;
            MemberIds = new ReadOnlyCollection<string>(new List<string>(memberIds));
            ParentContainerIds = new ReadOnlyCollection<string>(new List<string>(parentContainerIds));
            NestedContainerIds = new ReadOnlyCollection<string>(new List<string>(nestedContainerIds));
            NestingDepth = nestingDepth;
            MarginInches = margin;
            HeadingHeightInches = headingHeight;
            AutoResize = autoResize;
            Locked = locked;
            NoHighlight = noHighlight;
            NoRibbon = noRibbon;
            ContainerStyle = containerStyle;
            HeadingStyle = headingStyle;
            FillColor = fillColor;
            LineColor = lineColor;
            LineWeight = lineWeight;
            FillPattern = fillPattern;
            LinePattern = linePattern;
            TextStyle = textStyle?.Clone();
        }

        /// <summary>Container shape identifier.</summary>
        public string Id { get; }

        /// <summary>Container heading text.</summary>
        public string? Text { get; }

        /// <summary>Shape identifiers currently referenced by the container.</summary>
        public IReadOnlyList<string> MemberIds { get; }

        /// <summary>Number of current member shape identifiers.</summary>
        public int MemberCount => MemberIds.Count;

        /// <summary>Identifiers of containers that directly own this container.</summary>
        public IReadOnlyList<string> ParentContainerIds { get; }

        /// <summary>Identifiers of member shapes that are themselves containers.</summary>
        public IReadOnlyList<string> NestedContainerIds { get; }

        /// <summary>Maximum parent-container depth, where a top-level container has depth zero.</summary>
        public int NestingDepth { get; }

        /// <summary>Outer member margin.</summary>
        public OfficeLength Margin => OfficeLength.Inches(MarginInches);

        internal double MarginInches { get; }

        /// <summary>Heading height.</summary>
        public OfficeLength HeadingHeight => OfficeLength.Inches(HeadingHeightInches);

        internal double HeadingHeightInches { get; }

        /// <summary>Whether Visio may resize the container around members.</summary>
        public bool AutoResize { get; }

        /// <summary>Whether the container is marked locked in native container metadata.</summary>
        public bool Locked { get; }

        /// <summary>Whether selection highlighting is suppressed for the container.</summary>
        public bool NoHighlight { get; }

        /// <summary>Whether container ribbon UI is suppressed for the container.</summary>
        public bool NoRibbon { get; }

        /// <summary>Native Visio container style identifier.</summary>
        public int ContainerStyle { get; }

        /// <summary>Native Visio heading style identifier.</summary>
        public int HeadingStyle { get; }

        /// <summary>Container fill color.</summary>
        public Color FillColor { get; }

        /// <summary>Container border color.</summary>
        public Color StrokeColor => LineColor;

        /// <summary>Container border width.</summary>
        public OfficeLength StrokeWidth => OfficeLength.Inches(LineWeight);

        internal Color LineColor { get; }

        internal double LineWeight { get; }

        /// <summary>Container fill pattern.</summary>
        public int FillPattern { get; }

        /// <summary>Container border dash style, or null when the container has no border.</summary>
        public OfficeIMO.Drawing.OfficeStrokeDashStyle? StrokeDashStyle => VisioStroke.ToDashStyle(LinePattern);

        internal int LinePattern { get; }

        /// <summary>Container heading text style, when modeled.</summary>
        public VisioTextStyle? TextStyle { get; }
    }
}
