using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    /// <summary>
    ///     Positions a floating table using physical lengths and anchor alignments.
    /// </summary>
    /// <remarks>
    /// Lengths round to whole twips, with midpoint ties away from zero. Text gaps retain
    /// signed 16-bit storage; X and Y offsets retain signed 32-bit storage. A rounded
    /// value outside its native range throws before XML changes. Null removes the
    /// attribute without creating positioning properties; zero remains explicit.
    /// </remarks>
    [PowerForge.Fluent.Fluent]
    public sealed class WordTablePosition {
        private readonly WordTable _table;

        private OfficeXmlNode Position => _table.PropertiesNode().WChild("tblpPr");

        private OfficeXmlNode EditProperties() =>
            _table.Node().GetOrPrependChild(W, "tblPr");

        private OfficeXmlNode EditPosition() =>
            EditProperties().GetOrAddChild(W, "tblpPr", WTblPrView.Order);

        private OfficeLength? ReadLength(string attribute, bool isTextGap) {
            string? value = Position.WAttr(attribute);
            if (value == null) return null;
            int twips = isTextGap ? short.Parse(value, CultureInfo.InvariantCulture) : int.Parse(value, CultureInfo.InvariantCulture);
            return OfficeLength.Emus((long)twips * 635);
        }

        private void SetLength(string attribute, int? twips) {
            OfficeXmlNode node = twips.HasValue ? EditPosition() : Position;
            if (node.Exists) node.SetAttribute(W, attribute, twips?.ToString(CultureInfo.InvariantCulture));
        }

        /// <summary>
        ///     Constructor for Table Positioning
        /// </summary>
        /// <param name="table"></param>
        internal WordTablePosition(WordTable table) {
            _table = table ?? throw new ArgumentNullException(nameof(table));
        }

        /// <summary>
        ///     Get or set Distance From Left of Table to Text
        /// </summary>
        public OfficeLength? LeftFromText {
            get => ReadLength("leftFromText", isTextGap: true);
            set => SetLength("leftFromText", checked((short?)value?.ToTwips()));
        }

        /// <summary>
        ///     Get or set Distance From Right of Table to Text
        /// </summary>
        public OfficeLength? RightFromText {
            get => ReadLength("rightFromText", isTextGap: true);
            set => SetLength("rightFromText", checked((short?)value?.ToTwips()));
        }

        /// <summary>
        ///     Get or set Distance From Bottom of Table to Text
        /// </summary>
        public OfficeLength? BottomFromText {
            get => ReadLength("bottomFromText", isTextGap: true);
            set => SetLength("bottomFromText", checked((short?)value?.ToTwips()));
        }

        /// <summary>
        ///     Get or set Distance From Top of Table to Text
        /// </summary>
        public OfficeLength? TopFromText {
            get => ReadLength("topFromText", isTextGap: true);
            set => SetLength("topFromText", checked((short?)value?.ToTwips()));
        }

        /// <summary>
        ///     Get or set Table Vertical Anchor
        /// </summary>
        public WordTableVerticalAnchor? VerticalAnchor {
            get {
                string? token = Position.WAttr("vertAnchor");
                return token == null ? null : WordXmlEdits.Token(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordTableVerticalAnchor value), value, token);
            }
            set => EditPosition().SetAttribute(W, "vertAnchor", value?.ToOpenXmlToken());
        }

        /// <summary>
        ///     Get or set Table Horizontal Anchor
        /// </summary>
        public WordTableHorizontalAnchor? HorizontalAnchor {
            get {
                string? token = Position.WAttr("horzAnchor");
                return token == null ? null : WordXmlEdits.Token(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordTableHorizontalAnchor value), value, token);
            }
            set => EditPosition().SetAttribute(W, "horzAnchor", value?.ToOpenXmlToken());
        }

        /// <summary>
        ///     Gets or sets the signed vertical distance from the anchor.
        /// </summary>
        public OfficeLength? TablePositionY {
            get => ReadLength("tblpY", isTextGap: false);
            set => SetLength("tblpY", checked((int?)value?.ToTwips()));
        }

        /// <summary>
        ///     Get or set Absolute Horizontal Distance From Anchor
        /// </summary>
        public OfficeLength? TablePositionX {
            get => ReadLength("tblpX", isTextGap: false);
            set => SetLength("tblpX", checked((int?)value?.ToTwips()));
        }

        /// <summary>
        ///     Get or set Relative Vertical Alignment from Anchor
        /// </summary>
        public WordTableVerticalPositionAlignment? TablePositionYAlignment {
            get {
                string? token = Position.WAttr("tblpYSpec");
                return token == null ? null : WordXmlEdits.Token(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordTableVerticalPositionAlignment value), value, token);
            }
            set => EditPosition().SetAttribute(W, "tblpYSpec", value?.ToOpenXmlToken());
        }

        /// <summary>
        ///     Get or set Relative Horizontal Alignment From Anchor
        /// </summary>
        public WordTableHorizontalAlignment? TablePositionXAlignment {
            get {
                string? token = Position.WAttr("tblpXSpec");
                return token == null ? null : WordXmlEdits.Token(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordTableHorizontalAlignment value), value, token);
            }
            set => EditPosition().SetAttribute(W, "tblpXSpec", value?.ToOpenXmlToken());
        }

        /// <summary>
        ///     Gets or sets Table Overlap
        /// </summary>
        public WordTableOverlap? TableOverlap {
            get {
                string? token = _table.PropertiesNode().WChild("tblOverlap").WVal();
                return token == null ? null : WordXmlEdits.Token(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordTableOverlap value), value, token);
            }
            set {
                OfficeXmlNode properties = EditProperties();
                if (value.HasValue) properties.GetOrAddChild(W, "tblOverlap", WTblPrView.Order).SetAttribute(W, "val", value.Value.ToOpenXmlToken());
                else WordXmlEdits.RemoveChild(properties, "tblOverlap");
            }
        }
    }
}
