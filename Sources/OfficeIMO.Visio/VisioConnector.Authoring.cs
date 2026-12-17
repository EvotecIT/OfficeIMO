using OfficeIMO.Drawing;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    [PowerForge.Fluent.Fluent]
    public partial class VisioConnector {
        /// <summary>Sets a typed ShapeSheet section without disturbing other preserved sections.</summary>
        /// <remarks>Supported fields in a single Character or Paragraph row synchronize the text style.
        /// Complex text rows remain native-owned and are not replaced by global typed formatting.</remarks>
        /// <param name="section">Section to write.</param>
        [PowerForge.Fluent.FluentMutator]
        internal VisioConnector SetShapeSheetSection(VisioShapeSheetSection section) => VisioShapeSheetExtensions.ApplyShapeSheetSection(this, section);

        /// <summary>Sets a connector label and places it along the connector path.</summary>
        /// <param name="text">Label text.</param>
        /// <param name="position">Position along the connector path, from 0.0 to 1.0.</param>
        /// <param name="offsetX">Horizontal page-coordinate offset. Defaults to zero.</param>
        /// <param name="offsetY">Vertical page-coordinate offset. Defaults to zero.</param>
        [PowerForge.Fluent.FluentMutator]
        internal VisioConnector SetLabel(string text, double position, OfficeLength? offsetX = null, OfficeLength? offsetY = null) { Label = text; this.PlaceLabel(position, offsetX, offsetY); return this; }

        /// <summary>Sets the connector-label font family.</summary>
        [PowerForge.Fluent.FluentMutator("FontFamily")]
        internal VisioConnector SetFont(string fontFamily) { EnsureTextStyle().FontFamily = fontFamily; return this; }

        /// <summary>Sets the connector-label font size in points.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioConnector SetFontSize(OfficeLength size) {
            double points = size.ToPoints();
            if (double.IsNaN(points) || double.IsInfinity(points) || points <= 0D) throw new ArgumentOutOfRangeException(nameof(size), "Font size must be a finite positive length.");
            EnsureTextStyle().FontSizePoints = points;
            return this;
        }

        /// <summary>Sets the connector-label text color.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioConnector SetTextColor(Color color) { EnsureTextStyle().Color = color; return this; }

        /// <summary>Sets whether the connector label is bold.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioConnector SetBold(bool enabled = true) { EnsureTextStyle().Bold = enabled; return this; }

        /// <summary>Sets whether the connector label is italic.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioConnector SetItalic(bool enabled = true) { EnsureTextStyle().Italic = enabled; return this; }

        /// <summary>Sets the native connector-label underline variant.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioConnector SetUnderlineStyle(OfficeTextDecorationStyle? value) { EnsureTextStyle().UnderlineStyle = value; return this; }

        /// <summary>Enables or disables the decoration without replacing a selected pattern.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioConnector SetUnderline(bool value = true) { EnsureTextStyle().Underline = value; return this; }

        /// <summary>Sets the native connector-label strikethrough variant.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioConnector SetStrikethroughStyle(OfficeTextDecorationStyle? value) { EnsureTextStyle().StrikethroughStyle = value; return this; }

        /// <summary>Enables or disables the decoration without replacing a selected pattern.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioConnector SetStrikethrough(bool value = true) { EnsureTextStyle().Strikethrough = value; return this; }

        /// <summary>Sets the native connector-label baseline placement.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioConnector SetBaseline(OfficeTextBaseline baseline) { EnsureTextStyle().Baseline = baseline; return this; }

        /// <summary>Sets the native connector-label capitalization mode.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioConnector SetCapitalization(VisioTextCapitalization capitalization) { EnsureTextStyle().Capitalization = capitalization; return this; }

        /// <summary>Adds the connector to a page layer.</summary>
        /// <param name="layerName">Layer name.</param>
        public VisioConnector AddToLayer(string layerName) { LayerNames.Add(layerName); return this; }

        /// <summary>Connects both ends to explicit shape sides.</summary>
        /// <param name="startSide">Preferred side on the start shape.</param>
        /// <param name="endSide">Preferred side on the end shape.</param>
        public VisioConnector Sides(VisioSide startSide, VisioSide endSide) {
            ValidateSide(From, startSide);
            ValidateSide(To, endSide);
            ClearEndpointPreservation(true);
            ClearEndpointPreservation(false);
            ApplySide(From, startSide, point => FromConnectionPoint = point);
            ApplySide(To, endSide, point => ToConnectionPoint = point);
            return this;
        }

        /// <summary>Connects the start of the connector to an explicit side.</summary>
        /// <param name="side">Preferred source side.</param>
        public VisioConnector StartSide(VisioSide side) {
            ValidateSide(From, side);
            ClearEndpointPreservation(true);
            ApplySide(From, side, point => FromConnectionPoint = point);
            return this;
        }

        /// <summary>Connects the end of the connector to an explicit side.</summary>
        /// <param name="side">Preferred target side.</param>
        public VisioConnector EndSide(VisioSide side) {
            ValidateSide(To, side);
            ClearEndpointPreservation(false);
            ApplySide(To, side, point => ToConnectionPoint = point);
            return this;
        }

        private static void ValidateSide(VisioShape? shape, VisioSide side) {
            if (side != VisioSide.Auto && shape == null)
                throw new InvalidOperationException("Attach the connector endpoint before choosing a shape side.");
        }

        private static void ApplySide(VisioShape? shape, VisioSide side, Action<VisioConnectionPoint?> assign) {
            if (side == VisioSide.Auto) {
                assign(null);
                return;
            }

            assign(shape!.EnsureSideConnectionPoint(side));
        }

        private VisioTextStyle EnsureTextStyle() {
            if (TextStyle == null) TextStyle = new VisioTextStyle();
            return TextStyle;
        }
    }
}
