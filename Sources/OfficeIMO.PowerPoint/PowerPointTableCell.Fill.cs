using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointTableCell {

        /// <summary>
        /// Gets or sets the local cell fill. Setting a color replaces other local fill choices.
        /// Null removes the local solid fill and allows the remaining local or table style fill to apply.
        /// </summary>
        public OfficeColor? FillColor {
            get => PowerPointDrawingColor.Read(PropertiesElement.Child(D, "solidFill"));
            set {
                if (value != null) {
                    Fill = new PowerPointSolidFill(value.Value);
                    return;
                }
                EnsureProperties().RemoveChildren(D, "solidFill");
                MarkEdited();
            }
        }

        /// <summary>
        /// Gets or sets the cell's local fill: solid, gradient, pattern, picture, no fill, or unsupported for one this model can't describe. Null when the table style
        /// fills the cell; setting null removes the local fill so the table style applies again.
        /// </summary>
        public PowerPointFill? Fill {
            get => PowerPointFillXml.Read(PropertiesElement, OwnerPartRef);
            set {
                if (value == null && PropertiesElement.IsNone) return;
                PowerPointFillXml.Write(EnsureProperties(), value, OwnerPartRef, color => ThemeFor(color), ATableCellPropertiesView.Order);
            }
        }

        /// <summary>
        /// Gets or sets an explicit transparent cell fill that suppresses the table style fill.
        /// Setting true replaces other local fill choices; setting false removes the no-fill override.
        /// </summary>
        public bool NoFill {
            get => !PropertiesElement.Child(D, "noFill").IsNone;
            set {
                if (value) {
                    Fill = PowerPointFill.NoFill;
                    return;
                }
                PropertiesElement.RemoveChildren(D, "noFill");
                MarkEdited();
            }
        }
    }
}
