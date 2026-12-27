using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    /// <summary>Identifies how DrawingML content is persisted in the Word package.</summary>
    public enum WordDrawingPlacementKind {
        /// <summary>The drawing participates in the text line.</summary>
        Inline,
        /// <summary>The drawing uses an anchored floating frame.</summary>
        Anchored
    }

    /// <summary>Identifies the persisted wrapping primitive on an anchored drawing.</summary>
    internal enum WordDrawingWrapKind {
        /// <summary>Inline content has no floating wrap primitive.</summary>
        Inline,
        /// <summary>No text wrapping.</summary>
        None,
        /// <summary>Square wrapping.</summary>
        Square,
        /// <summary>Tight wrapping.</summary>
        Tight,
        /// <summary>Through wrapping.</summary>
        Through,
        /// <summary>Top-and-bottom wrapping.</summary>
        TopAndBottom,
        /// <summary>The producer emitted a wrapping shape OfficeIMO does not map.</summary>
        Unsupported
    }

    /// <summary>
    /// Captures persisted DrawingML geometry and anchoring evidence. Values describe package markup,
    /// not a claim about Word's final rendered coordinates after pagination and compatibility layout.
    /// </summary>
    public sealed class WordDrawingLayoutInfo {
        internal WordDrawingLayoutInfo(
            WordDrawingPlacementKind placement,
            string name,
            OfficeLength width,
            OfficeLength height,
            string? horizontalRelativeFrom,
            string? verticalRelativeFrom,
            OfficeLength? horizontalOffset,
            OfficeLength? verticalOffset,
            string? horizontalAlignment,
            string? verticalAlignment,
            bool usesSimplePosition,
            WordDrawingWrapKind wrap,
            bool behindDocument,
            bool layoutInCell,
            bool allowOverlap,
            uint relativeHeight,
            bool isGroup) {
            Placement = placement;
            Name = name;
            Width = width;
            Height = height;
            HorizontalRelativeFrom = horizontalRelativeFrom;
            VerticalRelativeFrom = verticalRelativeFrom;
            HorizontalOffset = horizontalOffset;
            VerticalOffset = verticalOffset;
            HorizontalAlignment = horizontalAlignment;
            VerticalAlignment = verticalAlignment;
            UsesSimplePosition = usesSimplePosition;
            WrapKind = wrap;
            BehindDocument = behindDocument;
            LayoutInCell = layoutInCell;
            AllowOverlap = allowOverlap;
            RelativeHeight = relativeHeight;
            IsGroup = isGroup;
        }

        /// <summary>The same drawing at a distance from its table cell instead of the page.</summary>
        internal WordDrawingLayoutInfo PlacedInCell(OfficeLength horizontalOffset, string? verticalRelativeFrom, OfficeLength verticalOffset) =>
            new(Placement, Name, Width, Height, "column", verticalRelativeFrom, horizontalOffset, verticalOffset, null, null,
                UsesSimplePosition, WrapKind, BehindDocument, true, AllowOverlap, RelativeHeight, IsGroup);

        // Point projections are internal conversion/comparison plumbing, not public geometry.
        internal double WidthPoints => Width.ToPoints();
        internal double HeightPoints => Height.ToPoints();
        internal double? HorizontalOffsetPoints => HorizontalOffset?.ToPoints();
        internal double? VerticalOffsetPoints => VerticalOffset?.ToPoints();

        /// <summary>Gets the persisted placement kind.</summary>
        public WordDrawingPlacementKind Placement { get; }
        /// <summary>Gets the producer-supplied non-visual drawing name.</summary>
        public string Name { get; }
        /// <summary>Gets the persisted physical frame width.</summary>
        public OfficeLength Width { get; }
        /// <summary>Gets the persisted physical frame height.</summary>
        public OfficeLength Height { get; }
        /// <summary>Gets the horizontal reference token for anchored content.</summary>
        public string? HorizontalRelativeFrom { get; }
        /// <summary>Gets the vertical reference token for anchored content.</summary>
        public string? VerticalRelativeFrom { get; }
        /// <summary>Gets the explicit physical horizontal offset, when the producer used an offset.</summary>
        public OfficeLength? HorizontalOffset { get; }
        /// <summary>Gets the explicit physical vertical offset, when the producer used an offset.</summary>
        public OfficeLength? VerticalOffset { get; }
        /// <summary>Gets the horizontal alignment token when the producer used alignment instead of an offset.</summary>
        public string? HorizontalAlignment { get; }
        /// <summary>Gets the vertical alignment token when the producer used alignment instead of an offset.</summary>
        public string? VerticalAlignment { get; }
        /// <summary>Gets whether an anchored producer selected page-relative simple positioning.</summary>
        public bool UsesSimplePosition { get; }
        internal WordDrawingWrapKind WrapKind { get; }

        /// <summary>
        /// Gets the persisted text wrapping, or <c>null</c> when the producer emitted a wrapping element OfficeIMO does not map.
        /// A drawing without wrapping reads as <see cref="WordTextWrapping.BehindText"/> or <see cref="WordTextWrapping.InFrontOfText"/>.
        /// </summary>
        public WordTextWrapping? Wrap => WrapKind switch {
            WordDrawingWrapKind.Inline => WordTextWrapping.InLineWithText,
            WordDrawingWrapKind.None => BehindDocument ? WordTextWrapping.BehindText : WordTextWrapping.InFrontOfText,
            WordDrawingWrapKind.Square => WordTextWrapping.Square,
            WordDrawingWrapKind.Tight => WordTextWrapping.Tight,
            WordDrawingWrapKind.Through => WordTextWrapping.Through,
            WordDrawingWrapKind.TopAndBottom => WordTextWrapping.TopAndBottom,
            _ => null
        };
        /// <summary>Gets whether the anchor is behind document text.</summary>
        public bool BehindDocument { get; }
        /// <summary>Gets whether the anchor participates in table-cell layout.</summary>
        public bool LayoutInCell { get; }
        /// <summary>Gets whether the anchor permits overlap with other floating objects.</summary>
        public bool AllowOverlap { get; }
        /// <summary>Gets the persisted relative z-order value.</summary>
        public uint RelativeHeight { get; }
        /// <summary>Gets whether the graphic data declares a WordprocessingGroup payload.</summary>
        public bool IsGroup { get; }
    }

    internal static partial class WordDrawingLayoutReader {
        /// <summary>
        /// Reads the persisted frame of a <c>w:drawing</c>. A malformed value in an attribute or in <c>wp:posOffset</c> reads
        /// as unknown.
        /// </summary>
        internal static bool TryRead(OfficeXmlNode drawing, out WordDrawingLayoutInfo snapshot) {
            OfficeXmlNode inline = WordAlternateContentResolver.EffectiveChild(drawing, Wp, "inline");
            OfficeXmlNode inlineExtent = WordAlternateContentResolver.EffectiveChild(inline, Wp, "extent");
            if (ReadInt64(inlineExtent, "cx") is long inlineWidth && ReadInt64(inlineExtent, "cy") is long inlineHeight) {
                snapshot = new WordDrawingLayoutInfo(
                    WordDrawingPlacementKind.Inline,
                    ReadName(inline),
                    OfficeLength.Emus(inlineWidth),
                    OfficeLength.Emus(inlineHeight),
                    null,
                    null,
                    null,
                    null,
                    null,
                    null,
                    false,
                    WordDrawingWrapKind.Inline,
                    false,
                    true,
                    false,
                    0,
                    IsGroupDrawing(drawing));
                return true;
            }

            OfficeXmlNode anchor = WordAlternateContentResolver.EffectiveChild(drawing, Wp, "anchor");
            OfficeXmlNode anchorExtent = WordAlternateContentResolver.EffectiveChild(anchor, Wp, "extent");
            if (ReadInt64(anchorExtent, "cx") is long anchorWidth && ReadInt64(anchorExtent, "cy") is long anchorHeight) {
                bool usesSimplePosition = ReadBoolean(anchor, "simplePos") == true;
                OfficeXmlNode horizontal = WordAlternateContentResolver.EffectiveChild(anchor, Wp, "positionH");
                OfficeXmlNode vertical = WordAlternateContentResolver.EffectiveChild(anchor, Wp, "positionV");
                OfficeXmlNode simplePosition = anchor.Child(Wp, "simplePos");
                OfficeLength? horizontalOffset = usesSimplePosition
                    ? ReadCoordinate(ReadInt64(simplePosition, "x"))
                    : ReadOffset(horizontal);
                OfficeLength? verticalOffset = usesSimplePosition
                    ? ReadCoordinate(ReadInt64(simplePosition, "y"))
                    : ReadOffset(vertical);
                snapshot = new WordDrawingLayoutInfo(
                    WordDrawingPlacementKind.Anchored,
                    ReadName(anchor),
                    OfficeLength.Emus(anchorWidth),
                    OfficeLength.Emus(anchorHeight),
                    usesSimplePosition ? "page" : ReadAttribute(horizontal, "relativeFrom"),
                    usesSimplePosition ? "page" : ReadAttribute(vertical, "relativeFrom"),
                    horizontalOffset,
                    verticalOffset,
                    usesSimplePosition ? null : ChildText(horizontal, "align"),
                    usesSimplePosition ? null : ChildText(vertical, "align"),
                    usesSimplePosition,
                    ReadWrap(anchor),
                    ReadBoolean(anchor, "behindDoc") ?? false,
                    ReadBoolean(anchor, "layoutInCell") ?? true,
                    ReadBoolean(anchor, "allowOverlap") ?? true,
                    ReadUInt32(anchor, "relativeHeight") ?? 0U,
                    IsGroupDrawing(drawing));
                return true;
            }

            snapshot = null!;
            return false;
        }

        /// <summary>
        /// Sets the extent of the drawing's frame, the inline frame first, looking through <c>mc:AlternateContent</c>. An
        /// anchored frame drops its relative size in each dimension that is set.
        /// </summary>
        internal static void SetExtent(OfficeXmlNode drawing, long? widthEmu, long? heightEmu) {
            OfficeXmlNode extent = WordAlternateContentResolver.EffectiveChild(
                WordAlternateContentResolver.EffectiveChild(drawing, Wp, "inline"), Wp, "extent");
            bool anchored = false;
            OfficeXmlNode anchor = default;
            if (extent.IsNone) {
                anchor = WordAlternateContentResolver.EffectiveChild(drawing, Wp, "anchor");
                extent = WordAlternateContentResolver.EffectiveChild(anchor, Wp, "extent");
                anchored = !extent.IsNone;
            }
            if (extent.IsNone) return;
            if (widthEmu.HasValue) extent.SetAttribute("cx", widthEmu.Value.ToString(CultureInfo.InvariantCulture));
            if (heightEmu.HasValue) extent.SetAttribute("cy", heightEmu.Value.ToString(CultureInfo.InvariantCulture));
            if (!anchored) return;
            OfficeXmlNode relativeWidth = widthEmu.HasValue ? anchor.Child(Wp14Uri, "sizeRelH") : default;
            if (!relativeWidth.IsNone) relativeWidth.Remove();
            OfficeXmlNode relativeHeight = heightEmu.HasValue ? anchor.Child(Wp14Uri, "sizeRelV") : default;
            if (!relativeHeight.IsNone) relativeHeight.Remove();
        }

        /// <summary>The drawing's wp:inline or wp:anchor frame, looking through <c>mc:AlternateContent</c>; or none.</summary>
        internal static OfficeXmlNode Frame(OfficeXmlNode drawing) {
            foreach (OfficeXmlNode child in WordAlternateContentResolver.EnumerateEffectiveChildren(drawing)) {
                if (child.Is(Wp, "inline") || child.Is(Wp, "anchor")) return child;
            }
            return default;
        }

        private const string Wp14Uri = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";

        private const int Wp = OfficeXmlNamespaces.WordprocessingDrawing;

        /// <summary>
        /// Whether a graphic data element of the drawing declares a group payload. Graphic data inside an extension list
        /// doesn't count: extension content is read as unknown markup.
        /// </summary>
        private static bool IsGroupDrawing(OfficeXmlNode drawing) {
            foreach (OfficeXmlNode data in drawing.Descendants(OfficeXmlNamespaces.DrawingML, "graphicData")) {
                if (data.Attribute("uri")?.IndexOf("wordprocessingGroup", StringComparison.OrdinalIgnoreCase) >= 0 && !IsInsideExtensionList(data, drawing)) return true;
            }
            return false;
        }

        private static bool IsInsideExtensionList(OfficeXmlNode element, OfficeXmlNode drawing) {
            for (OfficeXmlNode ancestor = element.Parent; !ancestor.IsNone && ancestor != drawing; ancestor = ancestor.Parent) {
                if (string.Equals(ancestor.LocalName, "extLst", StringComparison.Ordinal)) return true;
            }
            return false;
        }

        private static string ReadName(OfficeXmlNode frame) {
            OfficeXmlNode properties = frame.Child(Wp, "docPr");
            return (properties.IsNone ? null : properties.Attribute("name")) ?? string.Empty;
        }

        private static string? ChildText(OfficeXmlNode parent, string localName) {
            if (parent.IsNone) return null;
            OfficeXmlNode child = parent.Child(Wp, localName);
            return child.IsNone ? null : child.InnerText;
        }

        private static long? ReadInt64(OfficeXmlNode element, string localName) {
            return element.IsNone ? null : OfficeXmlViewValues.ParseInt64(element.Attribute(localName));
        }

        private static uint? ReadUInt32(OfficeXmlNode element, string localName) {
            return OfficeXmlViewValues.ParseUInt32(element.Attribute(localName));
        }

        private static bool? ReadBoolean(OfficeXmlNode element, string localName) {
            return OfficeXmlViewValues.ParseBoolean(element.Attribute(localName));
        }

        /// <summary>
        /// Reads a position's distance. Word stores a percentage of the page or margins (<c>wp14:pctPosHOffset</c>) in the
        /// markup-compatibility choice and the distance it stands for in the fallback of the same position.
        /// </summary>
        private static OfficeLength? ReadOffset(OfficeXmlNode position) {
            string? text = ChildText(position, "posOffset");
            if (text == null && !position.IsNone && position.Child(Wp, "align").IsNone && position.Parent.LocalName == "Choice")
                text = ChildText(position.Parent.Parent.Child(OfficeXmlNamespaces.MarkupCompatibility, "Fallback").Child(Wp, position.LocalName), "posOffset");
            return long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out long emu)
                ? OfficeLength.Emus(emu)
                : null;
        }

        private static OfficeLength? ReadCoordinate(long? emu) =>
            emu.HasValue ? OfficeLength.Emus(emu.Value) : null;

        // A missing or blank attribute reads as unknown, so one malformed anchor doesn't stop the whole layout read.
        private static string? ReadAttribute(OfficeXmlNode element, string localName) {
            string? value = element.IsNone ? null : element.Attribute(localName);
            return string.IsNullOrWhiteSpace(value) ? null : value;
        }

        private static WordDrawingWrapKind ReadWrap(OfficeXmlNode anchor) {
            if (!anchor.Child(Wp, "wrapNone").IsNone) return WordDrawingWrapKind.None;
            if (!anchor.Child(Wp, "wrapSquare").IsNone) return WordDrawingWrapKind.Square;
            if (!anchor.Child(Wp, "wrapTight").IsNone) return WordDrawingWrapKind.Tight;
            if (!anchor.Child(Wp, "wrapThrough").IsNone) return WordDrawingWrapKind.Through;
            if (!anchor.Child(Wp, "wrapTopAndBottom").IsNone) return WordDrawingWrapKind.TopAndBottom;
            return WordDrawingWrapKind.Unsupported;
        }
    }
}
