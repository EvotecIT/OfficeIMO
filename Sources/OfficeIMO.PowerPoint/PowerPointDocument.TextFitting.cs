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
                // A box can be gone, alone or with its slide. Only text in one column of level lines is measured.
                if (!textBox.TryGetPackageElement(out _, out _) || !textBox.XmlElement.Parent.Exists || textBox.FlowsInColumns || textBox.IsTextTurned) continue;
                if (textBox.TextAutoFit == PowerPointTextAutoFit.Normal && storeScale) textBox.StoreShrinkScale();
                else if (textBox.TextAutoFit == PowerPointTextAutoFit.Shape) textBox.StoreFittingHeight();
            }
        }
    }

    public sealed partial class PowerPointTextBox {
        private void FitTextOnSave(bool fit) => SlidePartRef.Document?.FitTextOnSave(this, fit);

        internal bool FlowsInColumns => int.TryParse(PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(this, "numCol"),
            System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int columns) && columns > 1;

        internal bool IsTextTurned => PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(this, "vert") is not (null or "horz");

        internal void StoreShrinkScale() {
            double scale = PowerPointSlideImageRenderer.MeasureShrinkScale(this, 0D, inSteps: true);
            OfficeXmlNode normal = BodyPropertiesElement.Child(OfficeXmlNamespaces.DrawingML, "normAutofit");
            int? stored = scale < 1D ? (int)Math.Round(scale * 100000D) : null;
            if (normal.Int32Attribute("fontScale") == stored) return;
            if (stored is int value) normal.SetInt32Attribute("fontScale", value);
            else normal.RemoveAttribute("fontScale");
            MarkEdited();
        }

        internal void StoreFittingHeight() {
            // The text area of other shapes is only a part of their height, and a group can stretch what it holds.
            if (!XmlElement.Parent.Is(OfficeXmlNamespaces.PresentationML, "spTree")
                || XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr").Child(OfficeXmlNamespaces.DrawingML, "prstGeom").Attribute("prst") is not (null or "rect")
                || PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(this, "wrap") == "none"
                || !TryGetExportBoundsPoints(out double left, out double top, out double width, out double current)
                || PowerPointSlideImageRenderer.MeasureTextBoxContentHeight(this, default) is not { } height
                || Math.Abs(height - current) < 0.5D) return;
            double anchor = PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(this, "anchor") switch {
                "ctr" => 0D,
                "b" => -0.5D,
                _ => 0.5D
            };
            // A shape turns around its middle, which moves along the turned height.
            double moved = (height - current) * anchor, angle = (Rotation ?? 0D) * Math.PI / 180D;
            if (angle != 0D || Width.ToPoints() <= 0D) Left = OfficeLength.Points(left - Math.Sin(angle) * moved);
            Top = OfficeLength.Points(top + (current - height) / 2D + Math.Cos(angle) * moved);
            if (Width.ToPoints() <= 0D) Width = OfficeLength.Points(width);
            Height = OfficeLength.Points(height);
        }
    }
}
