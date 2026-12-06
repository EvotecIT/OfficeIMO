using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public partial class WordTableCell {
        /// <summary>Gets or sets whether text wraps within the cell.</summary>
        public bool WrapText {
            get => !GetTextLayout("noWrap");
            set => SetTextLayout("noWrap", !value, bareWhenNew: true);
        }

        /// <summary>Gets or sets whether text is compressed to fit within the cell width.</summary>
        public bool FitText {
            get => GetTextLayout("tcFitText");
            set => SetTextLayout("tcFitText", value);
        }

        /// <summary>Gets or sets whether the empty cell mark is hidden for this cell.</summary>
        public bool HideMark {
            get => GetTextLayout("hideMark");
            set => SetTextLayout("hideMark", value);
        }

        private bool GetTextLayout(string name) {
            OfficeXmlNode setting = this.Node().WChild("tcPr").WChild(name);
            if (setting.IsNone) return false;
            return setting.WVal() switch {
                null or "on" => true,
                "off" => false,
                string token => throw new ArgumentOutOfRangeException(nameof(token), token, "Unsupported Word cell text layout flag.")
            };
        }

        private void SetTextLayout(string name, bool enabled, bool bareWhenNew = false) {
            OfficeXmlNode properties = this.Node().GetOrPrependChild(W, "tcPr");
            OfficeXmlNode current = properties.WChild(name);
            if (!enabled) {
                if (current.Exists) current.Remove();
                return;
            }

            if (current.IsNone) {
                current = properties.AddOrdered(W, name, WTcPrView.Order);
                WordTableCellPropertiesNormalizer.Normalize(properties);
                if (bareWhenNew) return;
            }
            current.SetAttribute(W, "val", "on");
        }
    }
}
