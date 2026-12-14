using OfficeIMO.Drawing;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    public partial class VisioShape {
        /// <summary>Sets a typed ShapeSheet section without disturbing other preserved sections.</summary>
        /// <remarks>Supported fields in a single Character or Paragraph row synchronize the text style.
        /// Complex text rows remain native-owned and are not replaced by global typed formatting.</remarks>
        /// <param name="section">Section to write.</param>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetShapeSheetSection(VisioShapeSheetSection section) => VisioShapeSheetExtensions.ApplyShapeSheetSection(this, section);

        /// <summary>Sets shape text.</summary>
        /// <param name="text">Text content.</param>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetText(string text) { Text = text; return this; }

        /// <summary>Sets fill color and optional pattern.</summary>
        /// <param name="color">Fill color.</param>
        /// <param name="pattern">Fill pattern index (default 1=Solid).</param>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetFill(Color color, int pattern = 1) { FillColor = color; FillPattern = pattern; return this; }

        /// <summary>Sets stroke color, weight (inches), and optional pattern.</summary>
        /// <param name="color">Line color.</param>
        /// <param name="weight">Line weight in inches.</param>
        /// <param name="pattern">Line pattern index (default 1=Solid).</param>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetStroke(Color color, double weight = 0.0138889, int pattern = 1) { LineColor = color; LineWeight = weight; LinePattern = pattern; return this; }

        /// <summary>Sets the whole-shape text color.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetTextColor(Color color) { EnsureTextStyle().Color = color; return this; }

        /// <summary>Sets the whole-shape text font family.</summary>
        [PowerForge.Fluent.FluentMutator("FontFamily")]
        internal VisioShape SetFont(string fontFamily) { EnsureTextStyle().FontFamily = fontFamily; return this; }

        /// <summary>Sets the whole-shape text size in points.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetFontSize(double size) {
            if (double.IsNaN(size) || double.IsInfinity(size) || size <= 0D) {
                throw new System.ArgumentOutOfRangeException(nameof(size), "Font size must be a finite positive number.");
            }

            EnsureTextStyle().FontSizePoints = size;
            return this;
        }

        /// <summary>Sets whether the whole-shape text is bold.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetBold(bool enabled = true) { EnsureTextStyle().Bold = enabled; return this; }

        /// <summary>Sets whether the whole-shape text is italic.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetItalic(bool enabled = true) { EnsureTextStyle().Italic = enabled; return this; }

        /// <summary>Sets the native underline variant for the whole-shape text.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetUnderline(OfficeTextDecorationStyle style = OfficeTextDecorationStyle.Single) { EnsureTextStyle().UnderlineStyle = style; return this; }

        /// <summary>Sets the native strikethrough variant for the whole-shape text.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetStrikethrough(OfficeTextDecorationStyle style = OfficeTextDecorationStyle.Single) { EnsureTextStyle().StrikethroughStyle = style; return this; }

        /// <summary>Sets the native baseline placement for the whole-shape text.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetBaseline(OfficeTextBaseline baseline) { EnsureTextStyle().Baseline = baseline; return this; }

        /// <summary>Sets Visio's native display-time capitalization for the whole-shape text.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetCapitalization(VisioTextCapitalization capitalization) { EnsureTextStyle().Capitalization = capitalization; return this; }

        /// <summary>Enables or disables Visio's native small-capital style.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetSmallCaps(bool enabled = true) { EnsureTextStyle().SmallCaps = enabled; return this; }

        /// <summary>Sets whole-shape text alignment.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetTextAlignment(OfficeAlignment horizontal, OfficeTextVerticalAlignment? vertical = null) {
            VisioTextStyle style = EnsureTextStyle();
            style.HorizontalAlignment = horizontal;
            if (vertical.HasValue) {
                style.VerticalAlignment = vertical.Value;
            }

            return this;
        }

        /// <summary>Adds the shape to a page layer.</summary>
        /// <param name="layerName">Layer name.</param>
        public VisioShape AddToLayer(string layerName) { LayerNames.Add(layerName); return this; }

        /// <summary>Sets the shape-level Visio placement style.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetPlacementStyle(VisioPlacementStyle style) { PlacementStyle = style; return this; }

        /// <summary>Sets the shape-level Visio placement flip behavior.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetPlacementFlip(VisioPlacementFlip flip) { PlacementFlip = flip; return this; }

        /// <summary>Sets the shape-level Visio plow behavior.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetPlow(VisioShapePlowCode code) { PlowCode = code; return this; }

        /// <summary>Allows or disallows placing other shapes on top of this shape during layout.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetPlacementOnTop(bool allowed = true) { AllowPlacementOnTop = allowed; return this; }

        /// <summary>Allows or disallows connector routing through this shape.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetConnectorPermeability(bool horizontal = true, bool vertical = true) { AllowHorizontalConnectorRoutingThrough = horizontal; AllowVerticalConnectorRoutingThrough = vertical; return this; }

        /// <summary>Allows or disallows this shape splitting other shapes.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetShapeSplitting(bool canSplit = true, bool canBeSplit = true) { CanSplitShapes = canSplit; CanBeSplit = canBeSplit; return this; }

        private VisioTextStyle EnsureTextStyle() {
            if (TextStyle == null) {
                TextStyle = new VisioTextStyle();
            }

            return TextStyle;
        }
    }
}
