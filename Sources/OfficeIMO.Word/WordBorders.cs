using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// Border presets that can be applied to a document section.
    /// </summary>
    public enum WordBorder {
        /// <summary>
        /// No preset border is applied.
        /// </summary>
        None,
        /// <summary>
        /// Custom border configured by the user.
        /// </summary>
        Custom,
        /// <summary>
        /// Box border around the page.
        /// </summary>
        Box,
        /// <summary>
        /// Border with a shadow effect.
        /// </summary>
        Shadow
    }

    /// <summary>
    /// Provides access to page border settings for a section.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class WordBorders {
        private static readonly string[] Sides = ["top", "left", "bottom", "right"];
        private static readonly OfficeXmlChildOrder EdgeOrder = new([W, W, W, W], Sides);
        private readonly WordSection _section;

        internal WordBorders(WordSection section) => _section = section;

        private OfficeXmlNode ReadBorders() => WordSection.FindSectionChild(_section.SectionNode, "pgBorders");

        private OfficeXmlNode ReadEdge(string side) => ReadBorders().WChild(side);

        private OfficeXmlNode EditBorders() => _section.EnsureSectionChild("pgBorders");

        private void SetEdgeAttribute(string side, string name, string? value) =>
            EditBorders().GetOrAddChild(W, side, EdgeOrder).SetAttribute(W, name, value);

        private void SetEdgeColor(string side, OfficeIMO.OfficeColor? value) {
            WordNativeColor native = WordNativeColor.From(value, _section._document);
            native.WriteTo(EditBorders().GetOrAddChild(W, side, EdgeOrder), "color");
        }

        private WordBorderStyle? ReadStyle(string side) {
            string? token = ReadEdge(side).WVal();
            if (token == null) return null;
            return WordXmlEdits.Token(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordBorderStyle style), style, token);
        }

        // The file format measures lines in eighths of a point and the picture styles, which follow them, in whole points.
        private bool IsMadeOfPictures(string side) => ReadStyle(side) > WordBorderStyle.Inset;

        private OfficeLength? ReadSize(string side) {
            uint? size = ReadEdge(side).WUInt32("sz");
            return IsMadeOfPictures(side) ? WordBorderLengths.FromSpace(size) : WordBorderLengths.FromSize(size);
        }

        private void SetSize(string side, OfficeLength? value) => SetEdgeAttribute(side, "sz",
            OfficeXmlViewValues.Format(IsMadeOfPictures(side) ? WordBorderLengths.ToSpace(value) : WordBorderLengths.ToSize(value)));

        private void SetStyle(string side, WordBorderStyle? value) {
            OfficeLength? size = ReadSize(side);
            bool pictures = IsMadeOfPictures(side);
            SetEdgeAttribute(side, "val", value?.ToOpenXmlToken());
            // The size stays the same when the unit it is stored in changes.
            if (size.HasValue && IsMadeOfPictures(side) != pictures) SetSize(side, size);
        }

        private static string? OnOffToken(bool? value) => value.HasValue ? value.Value ? "true" : "false" : null;

        /// <summary>
        /// Gets or sets the width of the left border.
        /// </summary>
        /// <remarks>Nonnegative lengths round to the nearest eighth of a point, or to a whole point for styles made of pictures; midpoint ties round away from zero. Null clears the attribute.</remarks>
        public OfficeLength? LeftSize {
            get => ReadSize("left");
            set => SetSize("left", value);
        }

        /// <summary>Native border colour value (hexadecimal or <c>auto</c>).</summary>
        internal string? LeftColorValue {
            get => Helpers.NormalizeOpenXmlColor(ReadEdge("left").WAttr("color"));
            set => SetEdgeAttribute("left", "color", Helpers.NormalizeOpenXmlColor(value));
        }

        /// <summary>
        /// Gets or sets the left border color using a <see cref="OfficeIMO.OfficeColor"/> value.
        /// </summary>
        public OfficeIMO.OfficeColor? LeftColor {
            get => Helpers.ParseNativeColor(LeftColorValue);
            set => SetEdgeColor("left", value);
        }

        /// <summary>
        /// Gets or sets the style of the left border.
        /// </summary>
        public WordBorderStyle? LeftStyle {
            get => ReadStyle("left");
            set => SetStyle("left", value);
        }

        /// <summary>
        /// Gets or sets the space between the left border and page text.
        /// </summary>
        /// <remarks>Nonnegative lengths round to the nearest a whole point; midpoint ties round away from zero. Null clears the attribute.</remarks>
        public OfficeLength? LeftSpace {
            get => WordBorderLengths.FromSpace(ReadEdge("left").WUInt32("space"));
            set => SetEdgeAttribute("left", "space", OfficeXmlViewValues.Format(WordBorderLengths.ToSpace(value)));
        }

        /// <summary>
        /// Gets or sets a value indicating whether the left border has a shadow.
        /// </summary>
        public bool? LeftShadow {
            get => ReadEdge("left").OnOffAttr(W, "shadow");
            set => SetEdgeAttribute("left", "shadow", OnOffToken(value));
        }

        /// <summary>
        /// Gets or sets a value indicating whether the left border is part of a frame.
        /// </summary>
        public bool? LeftFrame {
            get => ReadEdge("left").OnOffAttr(W, "frame");
            set => SetEdgeAttribute("left", "frame", OnOffToken(value));
        }

        /// <summary>
        /// Gets or sets the width of the right border.
        /// </summary>
        /// <remarks>Nonnegative lengths round to the nearest eighth of a point, or to a whole point for styles made of pictures; midpoint ties round away from zero. Null clears the attribute.</remarks>
        public OfficeLength? RightSize {
            get => ReadSize("right");
            set => SetSize("right", value);
        }

        /// <summary>Native border colour value (hexadecimal or <c>auto</c>).</summary>
        internal string? RightColorValue {
            get => Helpers.NormalizeOpenXmlColor(ReadEdge("right").WAttr("color"));
            set => SetEdgeAttribute("right", "color", Helpers.NormalizeOpenXmlColor(value));
        }

        /// <summary>
        /// Gets or sets the right border color using a <see cref="OfficeIMO.OfficeColor"/> value.
        /// </summary>
        public OfficeIMO.OfficeColor? RightColor {
            get => Helpers.ParseNativeColor(RightColorValue);
            set => SetEdgeColor("right", value);
        }

        /// <summary>
        /// Gets or sets the style of the right border.
        /// </summary>
        public WordBorderStyle? RightStyle {
            get => ReadStyle("right");
            set => SetStyle("right", value);
        }

        /// <summary>
        /// Gets or sets the space between the right border and page text.
        /// </summary>
        /// <remarks>Nonnegative lengths round to the nearest a whole point; midpoint ties round away from zero. Null clears the attribute.</remarks>
        public OfficeLength? RightSpace {
            get => WordBorderLengths.FromSpace(ReadEdge("right").WUInt32("space"));
            set => SetEdgeAttribute("right", "space", OfficeXmlViewValues.Format(WordBorderLengths.ToSpace(value)));
        }

        /// <summary>
        /// Gets or sets a value indicating whether the right border has a shadow.
        /// </summary>
        public bool? RightShadow {
            get => ReadEdge("right").OnOffAttr(W, "shadow");
            set => SetEdgeAttribute("right", "shadow", OnOffToken(value));
        }

        /// <summary>
        /// Gets or sets a value indicating whether the right border is part of a frame.
        /// </summary>
        public bool? RightFrame {
            get => ReadEdge("right").OnOffAttr(W, "frame");
            set => SetEdgeAttribute("right", "frame", OnOffToken(value));
        }

        /// <summary>
        /// Gets or sets the width of the top border.
        /// </summary>
        /// <remarks>Nonnegative lengths round to the nearest eighth of a point, or to a whole point for styles made of pictures; midpoint ties round away from zero. Null clears the attribute.</remarks>
        public OfficeLength? TopSize {
            get => ReadSize("top");
            set => SetSize("top", value);
        }

        /// <summary>Native border colour value (hexadecimal or <c>auto</c>).</summary>
        internal string? TopColorValue {
            get => Helpers.NormalizeOpenXmlColor(ReadEdge("top").WAttr("color"));
            set => SetEdgeAttribute("top", "color", Helpers.NormalizeOpenXmlColor(value));
        }

        /// <summary>
        /// Gets or sets the top border color using a <see cref="OfficeIMO.OfficeColor"/> value.
        /// </summary>
        public OfficeIMO.OfficeColor? TopColor {
            get => Helpers.ParseNativeColor(TopColorValue);
            set => SetEdgeColor("top", value);
        }

        /// <summary>
        /// Gets or sets the style of the top border.
        /// </summary>
        public WordBorderStyle? TopStyle {
            get => ReadStyle("top");
            set => SetStyle("top", value);
        }

        /// <summary>
        /// Gets or sets the space between the top border and page text.
        /// </summary>
        /// <remarks>Nonnegative lengths round to the nearest a whole point; midpoint ties round away from zero. Null clears the attribute.</remarks>
        public OfficeLength? TopSpace {
            get => WordBorderLengths.FromSpace(ReadEdge("top").WUInt32("space"));
            set => SetEdgeAttribute("top", "space", OfficeXmlViewValues.Format(WordBorderLengths.ToSpace(value)));
        }

        /// <summary>
        /// Gets or sets a value indicating whether the top border has a shadow.
        /// </summary>
        public bool? TopShadow {
            get => ReadEdge("top").OnOffAttr(W, "shadow");
            set => SetEdgeAttribute("top", "shadow", OnOffToken(value));
        }

        /// <summary>
        /// Gets or sets a value indicating whether the top border is part of a frame.
        /// </summary>
        public bool? TopFrame {
            get => ReadEdge("top").OnOffAttr(W, "frame");
            set => SetEdgeAttribute("top", "frame", OnOffToken(value));
        }

        /// <summary>
        /// Gets or sets the width of the bottom border.
        /// </summary>
        /// <remarks>Nonnegative lengths round to the nearest eighth of a point, or to a whole point for styles made of pictures; midpoint ties round away from zero. Null clears the attribute.</remarks>
        public OfficeLength? BottomSize {
            get => ReadSize("bottom");
            set => SetSize("bottom", value);
        }

        /// <summary>Native border colour value (hexadecimal or <c>auto</c>).</summary>
        internal string? BottomColorValue {
            get => Helpers.NormalizeOpenXmlColor(ReadEdge("bottom").WAttr("color"));
            set => SetEdgeAttribute("bottom", "color", Helpers.NormalizeOpenXmlColor(value));
        }

        /// <summary>
        /// Gets or sets the bottom border color using a <see cref="OfficeIMO.OfficeColor"/> value.
        /// </summary>
        public OfficeIMO.OfficeColor? BottomColor {
            get => Helpers.ParseNativeColor(BottomColorValue);
            set => SetEdgeColor("bottom", value);
        }

        /// <summary>
        /// Gets or sets the style of the bottom border.
        /// </summary>
        public WordBorderStyle? BottomStyle {
            get => ReadStyle("bottom");
            set => SetStyle("bottom", value);
        }

        /// <summary>
        /// Gets or sets the space between the bottom border and page text.
        /// </summary>
        /// <remarks>Nonnegative lengths round to the nearest a whole point; midpoint ties round away from zero. Null clears the attribute.</remarks>
        public OfficeLength? BottomSpace {
            get => WordBorderLengths.FromSpace(ReadEdge("bottom").WUInt32("space"));
            set => SetEdgeAttribute("bottom", "space", OfficeXmlViewValues.Format(WordBorderLengths.ToSpace(value)));
        }

        /// <summary>
        /// Gets or sets a value indicating whether the bottom border has a shadow.
        /// </summary>
        public bool? BottomShadow {
            get => ReadEdge("bottom").OnOffAttr(W, "shadow");
            set => SetEdgeAttribute("bottom", "shadow", OnOffToken(value));
        }

        /// <summary>
        /// Gets or sets a value indicating whether the bottom border is part of a frame.
        /// </summary>
        public bool? BottomFrame {
            get => ReadEdge("bottom").OnOffAttr(W, "frame");
            set => SetEdgeAttribute("bottom", "frame", OnOffToken(value));
        }

        internal void SetBorder(WordBorder border) {
            if (border is not (WordBorder.None or WordBorder.Custom or WordBorder.Box or WordBorder.Shadow)) {
                throw new ArgumentOutOfRangeException(nameof(border));
            }
            if (border == WordBorder.None) {
                if (ReadBorders().Exists) WordSection.FindSectionChild(_section.EditSectionNode(), "pgBorders").RemoveKeepingLeadingMarkup();
                return;
            }

            OfficeXmlNode page = EditBorders();
            if (page.NextSibling.Exists) {
                OfficeXmlNode parent = page.Parent;
                if (page.Tree is { } tree) tree.MoveWithLeadingMarkup(page.Node, parent.Node);
                else {
                    page.Remove();
                    parent.Append(page);
                }
            }
            foreach (OfficeXmlNode edge in page.Elements().Where(edge => edge.NamespaceId == W && Sides.Contains(edge.LocalName)).ToArray()) {
                edge.RemoveKeepingLeadingMarkup();
            }
            page.SetAttribute(W, "display", null);
            page.SetAttribute(W, "zOrder", null);
            page.SetAttribute(W, "offsetFrom", border == WordBorder.Custom ? null : "page");
            if (border == WordBorder.Custom) return;

            foreach (string side in Sides) {
                OfficeXmlNode edge = page.GetOrAddChild(W, side, EdgeOrder);
                edge.SetAttribute(W, "val", "single");
                edge.SetAttribute(W, "color", "auto");
                edge.SetAttribute(W, "sz", "4");
                edge.SetAttribute(W, "space", "24");
                if (border == WordBorder.Shadow) edge.SetAttribute(W, "shadow", "true");
            }
        }

        /// <summary>
        /// Gets or sets the preset border configuration applied to the section.
        /// </summary>
        public WordBorder Type {
            get {
                OfficeXmlNode page = ReadBorders();
                if (page.IsNone) return WordBorder.None;
                if (Sides.All(side => MatchesPreset(page.WChild(side), shadow: null))) return WordBorder.Box;
                if (Sides.All(side => MatchesPreset(page.WChild(side), shadow: true))) return WordBorder.Shadow;
                return WordBorder.Custom;
            }
            set => SetBorder(value);
        }

        private static bool MatchesPreset(OfficeXmlNode edge, bool? shadow) => edge.Exists
            && edge.OnOffAttr(W, "shadow") == shadow && edge.WAttr("color") == "auto"
            && edge.WUInt32("sz") == 4 && edge.WUInt32("space") == 24;
    }
}
