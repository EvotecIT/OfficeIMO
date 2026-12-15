using OfficeIMO.Core.Internal;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Globalization;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Word {
    /// <summary>Represents a simple line shape inside a paragraph.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class WordLine : WordElement {
        private readonly WordParagraph _paragraph;
        private readonly OfficeXmlNode _line;
        internal OfficeXmlNode LineNode => _paragraph._document.ReadRetainedNode(_line);

        internal WordLine(WordParagraph paragraph, OfficeLength startX, OfficeLength startY, OfficeLength endX, OfficeLength endY,
            string color, OfficeLength strokeWeight) {
            _paragraph = paragraph;
            OfficeXmlNode picture = paragraph.ParagraphNode.CreateElement(WordXml.W, "pict");
            OfficeXmlNode line = picture.Append(picture.CreateElement(WordXml.V, "line"));
            line.SetAttribute("id", "Line" + Guid.NewGuid().ToString("N"));
            line.SetAttribute("style", "mso-wrap-style:square");
            line.SetAttribute("from", $"{WordShape.FormatVmlLength(startX)},{WordShape.FormatVmlLength(startY)}");
            line.SetAttribute("to", $"{WordShape.FormatVmlLength(endX)},{WordShape.FormatVmlLength(endY)}");
            line.SetAttribute("strokecolor", EnsurePrefix(color));
            line.SetAttribute("strokeweight", WordShape.FormatVmlLength(strokeWeight));
            _line = paragraph._document.TrackRetainedNode(paragraph.AppendInlineDrawing(picture).Child(WordXml.V, "line"));
        }

        internal WordLine(WordParagraph paragraph, OfficeXmlNode line) {
            _paragraph = paragraph;
            _line = paragraph._document.TrackRetainedNode(line);
        }

        /// <summary>Gets or sets the stroke color using <see cref="OfficeIMO.OfficeColor"/>.</summary>
        public Color StrokeColor {
            get => Color.TryParse(LineNode.Attribute("strokecolor"), out Color parsed) ? parsed : Color.Black;
            set => SetAttribute("strokecolor", EnsurePrefix(WordRunColor.Resolve(value, _paragraph._document).ToRgbHex()));
        }

        internal double StrokeWidthPoints {
            get => OfficeRoundTripText.TryParse(LineNode.Attribute("strokeweight")?.Replace("pt", ""), NumberStyles.Float,
                CultureInfo.InvariantCulture, out double value) ? value : 0;
            set => SetAttribute("strokeweight", OfficeRoundTripText.FormatPositional(value) + "pt");
        }

        /// <summary>Gets or sets the physical stroke thickness.</summary>
        public OfficeLength StrokeWidth {
            get => OfficeLength.TryParse(LineNode.Attribute("strokeweight"), out OfficeLength value) ? value : OfficeLength.Zero;
            set => SetAttribute("strokeweight", WordShape.FormatVmlLength(value));
        }

        /// <summary>Removes the line from the paragraph.</summary>
        public void Remove() {
            OfficeXmlNode line = LineNode;
            if (line.IsNone) return;
            _paragraph.MarkInlineEdit(line);
            // Several VML pictures can share one run, so remove only this line's picture.
            OfficeXmlNode parent = line.Parent;
            if (parent.Is(WordXml.W, "pict") && parent.FirstChild == parent.LastChild) parent.Remove();
            else line.Remove();
        }

        private void SetAttribute(string name, string value) {
            LineNode.SetAttribute(name, value);
            _paragraph.MarkInlineEdit(LineNode);
        }

        private static string EnsurePrefix(string color) =>
            string.IsNullOrEmpty(color) || color.StartsWith("#", StringComparison.Ordinal) ? color : "#" + color;
    }
}
