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




        /// <summary>Sets the whole-shape text color.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetTextColor(Color color) { EnsureTextStyle().Color = color; return this; }

        /// <summary>Sets the whole-shape text font family.</summary>
        [PowerForge.Fluent.FluentMutator("FontFamily")]
        internal VisioShape SetFont(string fontFamily) { EnsureTextStyle().FontFamily = fontFamily; return this; }

        /// <summary>Sets the whole-shape text size.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetFontSize(OfficeLength size) {
            double points = size.ToPoints();
            if (double.IsNaN(points) || double.IsInfinity(points) || points <= 0D) {
                throw new System.ArgumentOutOfRangeException(nameof(size), "Font size must be a finite positive length.");
            }

            EnsureTextStyle().FontSizePoints = points;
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
        internal VisioShape SetUnderlineStyle(OfficeTextDecorationStyle? value) { EnsureTextStyle().UnderlineStyle = value; return this; }

        /// <summary>Enables or disables the decoration without replacing a selected pattern.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetUnderline(bool value = true) { EnsureTextStyle().Underline = value; return this; }

        /// <summary>Sets the native strikethrough variant for the whole-shape text.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetStrikethroughStyle(OfficeTextDecorationStyle? value) { EnsureTextStyle().StrikethroughStyle = value; return this; }

        /// <summary>Enables or disables the decoration without replacing a selected pattern.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal VisioShape SetStrikethrough(bool value = true) { EnsureTextStyle().Strikethrough = value; return this; }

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







        private VisioTextStyle EnsureTextStyle() {
            if (TextStyle == null) {
                TextStyle = new VisioTextStyle();
            }

            return TextStyle;
        }
    }
}
