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

        /// <summary>
        /// Stores the text scale and the height of the boxes that fit their text. PowerPoint shows what a file states and works
        /// it out only when someone edits the text.
        /// </summary>
        private void StoreTextFitting(bool storeScale) {
            if (_fittedTextBoxes == null) return;
            foreach (PowerPointTextBox textBox in _fittedTextBoxes.Values.ToList()) {
                if (!textBox.XmlElement.Parent.Exists || textBox.TextColumnCount > 1) continue;
                if (textBox.TextAutoFit == PowerPointTextAutoFit.Normal && storeScale) textBox.StoreShrinkScale();
                else if (textBox.TextAutoFit == PowerPointTextAutoFit.Shape) textBox.StoreFittingHeight();
            }
        }
    }

    public sealed partial class PowerPointTextBox {
        private void FitTextOnSave(bool fit) => SlidePartRef.Document?.FitTextOnSave(this, fit);

        internal void StoreShrinkScale() {
            // PowerPoint scales text in steps as well.
            double scale = Math.Max(0.25D, Math.Floor(PowerPointSlideImageRenderer.MeasureShrinkScale(this, 0D) * 40D + 0.0001D) / 40D);
            OfficeXmlNode normal = BodyPropertiesElement.Child(OfficeXmlNamespaces.DrawingML, "normAutofit");
            int? stored = scale < 1D ? (int)Math.Round(scale * 100000D) : null;
            if (normal.Int32Attribute("fontScale") == stored) return;
            if (stored is int value) normal.SetInt32Attribute("fontScale", value);
            else normal.RemoveAttribute("fontScale");
            MarkEdited();
        }

        internal void StoreFittingHeight() {
            // The text area of other shapes is only a part of their height, and a group can stretch what it holds.
            if (!XmlElement.Parent.Is(OfficeXmlNamespaces.PresentationML, "spTree") || TextDirection is not (null or OfficeDrawingTextDirection.Horizontal)
                || XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr").Child(OfficeXmlNamespaces.DrawingML, "prstGeom").Attribute("prst") is not (null or "rect")
                || PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(this, "wrap") == "none"
                || PowerPointSlideImageRenderer.MeasureTextBoxContentHeight(this, default) is not { } height
                || Math.Abs(height - Height.ToPoints()) < 0.5D) return;
            double top = Top.ToPoints() + (Height.ToPoints() - height) * PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(this, "anchor") switch {
                "ctr" => 0.5D,
                "b" => 1D,
                _ => 0D
            };
            Top = OfficeLength.Points(top);
            Height = OfficeLength.Points(height);
        }
    }
}
