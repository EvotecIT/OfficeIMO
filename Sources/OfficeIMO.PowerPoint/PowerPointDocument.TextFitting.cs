using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        // Text boxes whose text was told to fit since the presentation was opened.
        private Dictionary<OfficeXmlNode, PowerPointTextBox>? _fittedTextBoxes;

        /// <summary>Has saving write how the text of a box fits, or leaves the stored values alone.</summary>
        internal void FitTextOnSave(PowerPointTextBox textBox, bool fit) {
            if (fit) (_fittedTextBoxes ??= new Dictionary<OfficeXmlNode, PowerPointTextBox>())[textBox.XmlElement] = textBox;
            else _fittedTextBoxes?.Remove(textBox.XmlElement);
        }

        /// <summary>Whether saving works out how the text of a box fits. All other boxes show what they state.</summary>
        internal bool FitsTextOnSave(PowerPointTextBox textBox) => _fittedTextBoxes?.ContainsKey(textBox.XmlElement) == true;

        /// <summary>Has saving fit the text of copied shapes whose originals it fits.</summary>
        internal void CopyTextFitting(IReadOnlyList<PowerPointShape> originals, IReadOnlyList<PowerPointShape> copies) {
            if (_fittedTextBoxes == null) return;
            for (int index = 0; index < Math.Min(originals.Count, copies.Count); index++) {
                if (originals[index] is PowerPointGroupShape group && copies[index] is PowerPointGroupShape copy) CopyTextFitting(group.Shapes, copy.Shapes);
                else if (copies[index] is PowerPointTextBox textBox && _fittedTextBoxes.ContainsKey(originals[index].XmlElement)) FitTextOnSave(textBox, true);
            }
        }

        /// <summary>
        /// Stores the text scale and the height of the boxes that fit their text. PowerPoint shows what a file states and works
        /// it out only when someone edits the text.
        /// </summary>
        private void StoreTextFitting(bool storeScale) {
            if (_fittedTextBoxes == null) return;
            foreach (PowerPointTextBox textBox in _fittedTextBoxes.Values.ToList()) {
                // A box can be gone, alone or with its slide.
                if (!textBox.TryGetPackageElement(out _, out _) || !textBox.XmlElement.Parent.Exists) continue;
                if (textBox.TextAutoFit == PowerPointTextAutoFit.Normal) {
                    if (storeScale && !textBox.StacksLetters) textBox.StoreShrinkScale();
                } else if (textBox.TextAutoFit == PowerPointTextAutoFit.Shape && !textBox.FlowsInColumns && !textBox.IsTextTurned) textBox.StoreFittingHeight();
            }
        }
    }

    public sealed partial class PowerPointTextBox {
        private void FitTextOnSave(bool fit) => SlidePartRef.Document?.FitTextOnSave(this, fit);

        internal bool FitsTextOnSave => SlidePartRef.Document?.FitsTextOnSave(this) == true;

        internal bool FlowsInColumns => int.TryParse(PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(this, "numCol"),
            System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int columns) && columns > 1;

        internal bool IsTextTurned => PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(this, "vert") is not (null or "horz");

        internal bool StacksLetters => PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(this, "vert") is "wordArtVert" or "wordArtVertRtl";

        internal void StoreShrinkScale() {
            (double scale, double reduction) = PowerPointSlideImageRenderer.MeasureShrink(this);
            OfficeXmlNode normal = BodyPropertiesElement.Child(OfficeXmlNamespaces.DrawingML, "normAutofit");
            if (Store("fontScale", scale < 1D ? scale : null) | Store("lnSpcReduction", reduction > 0D ? reduction : null)) MarkEdited();

            bool Store(string name, double? share) {
                int? value = share is double part ? (int)Math.Round(part * 100000D) : null;
                if (normal.Int32Attribute(name) == value) return false;
                if (value is int stored) normal.SetInt32Attribute(name, stored);
                else normal.RemoveAttribute(name);
                return true;
            }
        }

        internal void StoreFittingHeight() {
            // The text area of other shapes is only a part of their height, and a group can stretch what it holds.
            if (!XmlElement.Parent.Is(OfficeXmlNamespaces.PresentationML, "spTree")
                || XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr").Child(OfficeXmlNamespaces.DrawingML, "prstGeom").Attribute("prst") is not (null or "rect")
                || PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(this, "wrap") == "none"
                || !TryGetExportBoundsPoints(out double left, out double top, out double width, out double current)
                || PowerPointSlideImageRenderer.MeasureTextBoxContentHeight(this, default) is not { } height
                || Math.Abs(height - current) < 0.5D) return;
            (double x, double y) = PlaceFittingHeight(height - current);
            if (x != 0D || Width.ToPoints() <= 0D) Left = OfficeLength.Points(left + x);
            Top = OfficeLength.Points(top + y);
            if (Width.ToPoints() <= 0D) Width = OfficeLength.Points(width);
            Height = OfficeLength.Points(height);
        }

        /// <summary>How far the frame moves when its height grows by some points, so that the side its text is anchored to stays in place.</summary>
        internal (double X, double Y) PlaceFittingHeight(double growth) {
            double anchor = PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(this, "anchor") switch {
                "ctr" => 0D,
                "b" => -0.5D,
                _ => 0.5D
            };
            // A shape turns around its middle, which moves along the turned height.
            double moved = growth * anchor, angle = (Rotation ?? 0D) * Math.PI / 180D;
            return (angle == 0D ? 0D : -Math.Sin(angle) * moved, Math.Cos(angle) * moved - growth / 2D);
        }
    }
}
