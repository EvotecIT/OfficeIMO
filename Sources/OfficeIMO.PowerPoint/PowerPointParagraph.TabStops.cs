using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointParagraph {
        internal const int MaximumTabStops = 32;

        /// <summary>Gets the paragraph's explicit tab stops as physical lengths.</summary>
        public IReadOnlyList<PowerPointTabStop> TabStops {
            get {
                OfficeXmlNode list = Properties.Child(OfficeXmlNamespaces.DrawingML, "tabLst");
                if (list.IsNone) return Array.Empty<PowerPointTabStop>();
                var stops = new List<PowerPointTabStop>();
                foreach (OfficeXmlNode tab in list.Children(OfficeXmlNamespaces.DrawingML, "tab")) {
                    stops.Add(new PowerPointTabStop(global::OfficeIMO.OfficeLength.Emus(tab.Int32Attribute("pos") ?? 0), FromTabAlignment(tab.Attribute("algn") ?? "l")));
                }
                return stops.ToArray();
            }
        }

        /// <summary>Replaces up to 32 explicit tab stops. An empty sequence removes locally configured stops.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointParagraph SetTabStops(IEnumerable<PowerPointTabStop> tabStops) {
            ArgumentNullException.ThrowIfNull(tabStops);
            var stops = new List<PowerPointTabStop>();
            foreach (PowerPointTabStop tab in tabStops) {
                if (stops.Count == MaximumTabStops)
                    throw new ArgumentException("DrawingML paragraphs support at most 32 explicit tab stops.", nameof(tabStops));
                if (tab == null) throw new ArgumentException("Tab stops cannot contain null.", nameof(tabStops));
                stops.Add(tab);
            }
            // The replacement is built and checked before the existing stops go, so a failure leaves them as they were.
            var positions = new int[stops.Count];
            for (int index = 0; index < stops.Count; index++) positions[index] = checked((int)stops[index].Position.ToEmus());
            OfficeXmlNode paragraph = Element;
            OfficeXmlNode list = paragraph.CreateElement(OfficeXmlNamespaces.DrawingML, "tabLst");
            for (int index = 0; index < stops.Count; index++) {
                OfficeXmlNode stop = list.Append(list.CreateElement(OfficeXmlNamespaces.DrawingML, "tab"));
                stop.SetInt32Attribute("pos", positions[index]);
                stop.SetAttribute("algn", stops[index].Alignment switch {
                    PowerPointTabAlignment.Center => "ctr",
                    PowerPointTabAlignment.Right => "r",
                    PowerPointTabAlignment.Decimal => "dec",
                    _ => "l"
                });
            }
            OfficeXmlNode properties = EnsureProperties();
            properties.RemoveChildren(OfficeXmlNamespaces.DrawingML, "tabLst");
            if (stops.Count == 0) return this;
            properties.InsertOrdered(list, ATextParagraphPropertiesView.Order);
            return this;
        }

        private static PowerPointTabAlignment FromTabAlignment(string alignment) => alignment switch {
            "l" => PowerPointTabAlignment.Left,
            "ctr" => PowerPointTabAlignment.Center,
            "r" => PowerPointTabAlignment.Right,
            "dec" => PowerPointTabAlignment.Decimal,
            _ => throw new NotSupportedException("The paragraph contains an unsupported tab alignment.")
        };
    }

    /// <summary>Alignment of text at a custom paragraph tab stop.</summary>
    public enum PowerPointTabAlignment {
        /// <summary>Aligns the left edge.</summary>
        Left,
        /// <summary>Centers text.</summary>
        Center,
        /// <summary>Aligns the right edge.</summary>
        Right,
        /// <summary>Aligns the decimal separator.</summary>
        Decimal
    }

    /// <summary>An immutable explicit paragraph tab stop.</summary>
    public sealed class PowerPointTabStop {
        /// <summary>Creates a tab stop at a nonnegative position measured as physical lengths.</summary>
        public PowerPointTabStop(global::OfficeIMO.OfficeLength position, PowerPointTabAlignment alignment = PowerPointTabAlignment.Left) {
            if (position.ToEmus() < 0 || position.ToEmus() > int.MaxValue)
                throw new ArgumentOutOfRangeException(nameof(position));
            if (!Enum.IsDefined(typeof(PowerPointTabAlignment), alignment))
                throw new ArgumentOutOfRangeException(nameof(alignment));
            Position = position;
            Alignment = alignment;
        }
        /// <summary>Gets the position as physical lengths.</summary>
        public global::OfficeIMO.OfficeLength Position { get; }
        /// <summary>Gets the text alignment.</summary>
        public PowerPointTabAlignment Alignment { get; }
    }
}
