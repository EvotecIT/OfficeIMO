using AngleSharp.Dom;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using SixColor = OfficeIMO.OfficeColor;

namespace OfficeIMO.Word.Html {
    internal partial class HtmlToWordConverter {
        private enum BlockBorderSide {
            Left,
            Right,
            Top,
            Bottom
        }

        private readonly struct BlockBorder {
            internal BlockBorder(WordBorderStyle style, uint size, SixColor? color) {
                Style = style;
                Size = size;
                Color = color;
            }

            internal WordBorderStyle Style { get; }
            internal uint Size { get; }
            internal SixColor? Color { get; }
        }

        private struct BlockBorderState {
            internal BlockBorderState(
                WordBorderStyle style,
                uint size,
                SixColor? color,
                bool transparentColor = false) {
                Style = style;
                Size = size;
                Color = color;
                TransparentColor = transparentColor;
            }

            internal WordBorderStyle? Style { get; set; }
            internal uint? Size { get; set; }
            internal SixColor? Color { get; set; }
            internal bool TransparentColor { get; set; }

            internal BlockBorder? Materialize() =>
                !TransparentColor &&
                Style.HasValue &&
                Style.Value != WordBorderStyle.None &&
                (Size == null || Size.Value > 0)
                    // A CSS border width spans every line and gap of a compound Word border.
                    ? new BlockBorder(Style.Value, WordBorderCss.ToLineEighths(Style.Value, Size ?? 18U), Color)
                    : null;
        }

        private void ApplyParagraphFrameFromCss(WordParagraph paragraph, IElement element) {
            ApplyBlockFrameFromCss(element, new[] { paragraph }, applyContainerSpacing: false);
        }

        private CssStyleMapper.CssProperties ParseElementBoxStyles(IElement element) {
            if (_computedBoxStyles.TryGetValue(element, out CssStyleMapper.CssProperties? cached)) {
                return cached;
            }

            var lineage = new Stack<IElement>();
            CssStyleMapper.CssProperties? inheritedBox = null;
            bool inheritedRightToLeft = false;
            for (IElement? current = element;
                 current != null;
                 current = current.ParentElement) {
                if (_computedBoxStyles.TryGetValue(
                        current,
                        out inheritedBox)) {
                    inheritedRightToLeft = GetBidiFromDir(current) == true;
                    break;
                }
                lineage.Push(current);
            }

            while (lineage.Count > 0) {
                IElement current = lineage.Pop();
                double elementFontSizePixels = ResolveComputedFontSizePixels(current);
                bool rightToLeft = GetBidiFromDir(current) == true;
                inheritedBox = CssStyleMapper.ParseStyles(
                    current.GetAttribute("style"),
                    rightToLeft,
                    inheritedBox,
                    inheritedRightToLeft,
                    _rootFontSizePixels,
                    elementFontSizePixels);
                _computedBoxStyles[current] = inheritedBox;
                inheritedRightToLeft = rightToLeft;
            }

            return inheritedBox ?? new CssStyleMapper.CssProperties();
        }

        private bool RequiresEmptyBlockParagraph(IElement element) {
            if (StyleRequestsPageBreakBefore(element) || StyleRequestsPageBreakAfter(element)) {
                return true;
            }

            CssStyleMapper.CssProperties box = ParseElementBoxStyles(element);
            if ((box.MarginTop ?? 0) != 0 ||
                (box.MarginBottom ?? 0) != 0 ||
                (box.PaddingTop ?? 0) != 0 ||
                (box.PaddingRight ?? 0) != 0 ||
                (box.PaddingBottom ?? 0) != 0 ||
                (box.PaddingLeft ?? 0) != 0) {
                return true;
            }

            if (string.IsNullOrWhiteSpace(element.GetAttribute("style"))) {
                return false;
            }

            ParseElementBlockFrameStyles(element, out string? background, out var sideBorders);
            return background != null || sideBorders.Values.Any(border => border.Materialize().HasValue);
        }

        private static void ParseElementBlockFrameStyles(
            IElement element,
            out string? background,
            out Dictionary<BlockBorderSide, BlockBorderState> sideBorders) {
            var lineage = new Stack<IElement>();
            for (IElement? current = element; current != null; current = current.ParentElement) {
                lineage.Push(current);
            }

            string? effectiveBackdrop = null;
            string? currentBackground = null;
            var inheritedBorders = new Dictionary<BlockBorderSide, BlockBorderState>();
            while (lineage.Count > 0) {
                IElement current = lineage.Pop();
                ParseBlockFrameStyles(
                    current.GetAttribute("style") ?? string.Empty,
                    effectiveBackdrop,
                    inheritedBorders,
                    out currentBackground,
                    out sideBorders);
                if (currentBackground != null) {
                    effectiveBackdrop = currentBackground;
                }
                inheritedBorders = sideBorders;
            }

            background = currentBackground;
            sideBorders = inheritedBorders;
        }

        private static void ParseBlockFrameStyles(
            string styleText,
            string? inheritedBackground,
            IReadOnlyDictionary<BlockBorderSide, BlockBorderState> inheritedBorders,
            out string? background,
            out Dictionary<BlockBorderSide, BlockBorderState> sideBorders) {
            background = ResolveBlockBackground(styleText, inheritedBackground);
            sideBorders = new Dictionary<BlockBorderSide, BlockBorderState>();
            for (int priorityPass = 0; priorityPass < 2; priorityPass++) {
                bool important = priorityPass == 1;
                foreach (string part in styleText.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries)) {
                    if (!CssStyleMapper.TryParseDeclaration(
                            part,
                            out string name,
                            out string value,
                            out bool declarationIsImportant) ||
                        declarationIsImportant != important) {
                        continue;
                    }

                    if (name == "background-color") {
                        continue;
                    } else if (name == "border" && IsCssInheritanceValue(value)) {
                        CopyAllBlockBorders(inheritedBorders, sideBorders);
                    } else if (name == "border" && IsCssWideResetValue(value)) {
                        ResetAllBlockBorders(sideBorders);
                    } else if (name == "border" &&
                               TryParseBlockBorder(
                                   value,
                                   out var borderStyle,
                                   out var borderSize,
                                   out var borderColor,
                                   out bool hasBorderStyle,
                                   out bool hasBorderColor,
                                   out bool hasTransparentBorderColor,
                                   background ?? inheritedBackground)) {
                        var border = new BlockBorderState(
                            hasBorderStyle ? borderStyle : WordBorderStyle.None,
                            borderSize,
                            hasBorderColor ? borderColor : null,
                            hasTransparentBorderColor);
                        sideBorders[BlockBorderSide.Left] = border;
                        sideBorders[BlockBorderSide.Right] = border;
                        sideBorders[BlockBorderSide.Top] = border;
                        sideBorders[BlockBorderSide.Bottom] = border;
                    } else if (TryGetBlockBorderSide(name, out BlockBorderSide side) &&
                               IsCssInheritanceValue(value)) {
                        CopyBlockBorder(inheritedBorders, sideBorders, side);
                    } else if (TryGetBlockBorderSide(name, out side) &&
                               IsCssWideResetValue(value)) {
                        sideBorders[side] = default;
                    } else if (TryGetBlockBorderSide(name, out side) &&
                               TryParseBlockBorder(
                                   value,
                                   out var sideStyle,
                                   out var sideSize,
                                   out var sideColor,
                                   out bool hasSideStyle,
                                   out bool hasSideColor,
                                   out bool hasTransparentSideColor,
                                   background ?? inheritedBackground)) {
                        sideBorders[side] = new BlockBorderState(
                            hasSideStyle ? sideStyle : WordBorderStyle.None,
                            sideSize,
                            hasSideColor ? sideColor : null,
                            hasTransparentSideColor);
                    } else if (TryGetBlockBorderLonghand(name, out side, out string component)) {
                        ApplyBlockBorderLonghand(
                            sideBorders,
                            inheritedBorders,
                            side,
                            component,
                            value,
                            background ?? inheritedBackground);
                    }
                }
            }
        }

        private void ApplyContainerFrameFromCss(
            IElement element,
            IReadOnlyList<WordParagraph> paragraphs,
            bool applyContainerSpacing = true) {
            if (paragraphs.Count == 0) {
                return;
            }

            ApplyBlockFrameFromCss(element, paragraphs, applyContainerSpacing);
        }

        private void ApplyContainerFrameFromCss(
            IElement element,
            IReadOnlyList<WordParagraph> paragraphs,
            IReadOnlyList<WordTable> tables) {
            OfficeXmlNode first = GetGeneratedBlockBoundary(paragraphs, tables, first: true);
            OfficeXmlNode last = GetGeneratedBlockBoundary(paragraphs, tables, first: false);
            ApplyBlockFrameFromCss(
                element,
                paragraphs,
                applyContainerSpacing: false,
                applyTopBorder: paragraphs.Any(
                    paragraph => paragraph.Node() == first),
                applyBottomBorder: paragraphs.Any(
                    paragraph => paragraph.Node() == last));
            foreach (WordTable table in tables) {
                ApplyTableContainerFrameFromCss(
                    element,
                    table,
                    applyTopBorder: table.Node() == first,
                    applyBottomBorder: table.Node() == last);
            }
            ApplyContainerSpacingFromCss(element, paragraphs, tables);
        }

        private void ApplyTableContainerFrameFromCss(
            IElement element,
            WordTable table,
            bool applyTopBorder = true,
            bool applyBottomBorder = true) {
            IReadOnlyList<WordTableRow> rows = table.Rows;
            if (rows.Count == 0) {
                return;
            }

            ParseElementBlockFrameStyles(element, out string? background, out var sideBorders);
            foreach (WordTableRow row in rows) {
                foreach (WordTableCell cell in row.Cells) {
                    if (!string.IsNullOrEmpty(background) && string.IsNullOrEmpty(cell.ShadingFillValue)) {
                        cell.ShadingFillValue = background!;
                    }
                }
            }

            BlockBorder? left = GetBlockBorder(sideBorders, BlockBorderSide.Left);
            BlockBorder? right = GetBlockBorder(sideBorders, BlockBorderSide.Right);
            BlockBorder? top = GetBlockBorder(sideBorders, BlockBorderSide.Top);
            BlockBorder? bottom = GetBlockBorder(sideBorders, BlockBorderSide.Bottom);
            string fallbackColor = ResolveElementTextColor(element);

            if (applyTopBorder) {
                foreach (WordTableCell cell in rows[0].Cells) {
                    ApplyTableCellBorder(cell, BlockBorderSide.Top, top, fallbackColor);
                }
            }
            if (applyBottomBorder) {
                foreach (WordTableCell cell in rows[rows.Count - 1].Cells) {
                    ApplyTableCellBorder(cell, BlockBorderSide.Bottom, bottom, fallbackColor);
                }
            }
            foreach (WordTableRow row in rows) {
                IReadOnlyList<WordTableCell> cells = row.Cells;
                if (cells.Count == 0) {
                    continue;
                }
                ApplyTableCellBorder(cells[0], BlockBorderSide.Left, left, fallbackColor);
                ApplyTableCellBorder(cells[cells.Count - 1], BlockBorderSide.Right, right, fallbackColor);
            }
        }

        private static void ApplyTableCellBorder(
            WordTableCell cell,
            BlockBorderSide side,
            BlockBorder? border,
            string fallbackColor) {
            if (!border.HasValue || HasTableCellBorder(cell, side)) {
                return;
            }

            BlockBorder value = border.Value;
            string color = value.Color?.ToRgbHex() ?? fallbackColor;
            switch (side) {
                case BlockBorderSide.Left:
                    cell.Borders.LeftStyle = value.Style;
                    cell.Borders.LeftSize = WordBorderLengths.FromSize(value.Size);
                    cell.Borders.LeftColorValue = color;
                    break;
                case BlockBorderSide.Right:
                    cell.Borders.RightStyle = value.Style;
                    cell.Borders.RightSize = WordBorderLengths.FromSize(value.Size);
                    cell.Borders.RightColorValue = color;
                    break;
                case BlockBorderSide.Top:
                    cell.Borders.TopStyle = value.Style;
                    cell.Borders.TopSize = WordBorderLengths.FromSize(value.Size);
                    cell.Borders.TopColorValue = color;
                    break;
                case BlockBorderSide.Bottom:
                    cell.Borders.BottomStyle = value.Style;
                    cell.Borders.BottomSize = WordBorderLengths.FromSize(value.Size);
                    cell.Borders.BottomColorValue = color;
                    break;
            }
        }

        private static bool HasTableCellBorder(WordTableCell cell, BlockBorderSide side) =>
            side switch {
                BlockBorderSide.Left => cell.Borders.LeftStyle.HasValue,
                BlockBorderSide.Right => cell.Borders.RightStyle.HasValue,
                BlockBorderSide.Top => cell.Borders.TopStyle.HasValue,
                BlockBorderSide.Bottom => cell.Borders.BottomStyle.HasValue,
                _ => false,
            };

        private string ResolveElementTextColor(IElement element) {
            for (IElement? current = element; current != null; current = current.ParentElement) {
                var declarations = CollectCssDeclarations(current, inheritedOnly: false);
                if (!declarations.TryGetValue("color", out var declaration)) {
                    continue;
                }

                string value = declaration.Value.Trim();
                if (value.Equals("inherit", StringComparison.OrdinalIgnoreCase) ||
                    value.Equals("unset", StringComparison.OrdinalIgnoreCase) ||
                    value.Equals("currentcolor", StringComparison.OrdinalIgnoreCase)) {
                    continue;
                }
                if (value.Equals("initial", StringComparison.OrdinalIgnoreCase) ||
                    value.Equals("revert", StringComparison.OrdinalIgnoreCase) ||
                    value.Equals("revert-layer", StringComparison.OrdinalIgnoreCase)) {
                    return SixColor.Black.ToRgbHex();
                }

                string? normalized = NormalizeColor(value);
                if (normalized != null) {
                    return normalized;
                }
            }

            return SixColor.Black.ToRgbHex();
        }

        private void ApplyBlockFrameFromCss(
            IElement element,
            IReadOnlyList<WordParagraph> paragraphs,
            bool applyContainerSpacing,
            bool applyTopBorder = true,
            bool applyBottomBorder = true) {
            string? styleText = element.GetAttribute("style");
            if (string.IsNullOrWhiteSpace(styleText) || paragraphs.Count == 0) {
                return;
            }

            paragraphs = DistinctPhysicalParagraphs(paragraphs);
            ParseElementBlockFrameStyles(element, out string? background, out var sideBorders);

            if (!string.IsNullOrEmpty(background)) {
                foreach (WordParagraph paragraph in paragraphs) {
                    if (string.IsNullOrEmpty(paragraph.ShadingFillValue)) {
                        paragraph.ShadingFillValue = background!;
                    }
                }
            }

            BlockBorder? left = GetBlockBorder(sideBorders, BlockBorderSide.Left);
            BlockBorder? right = GetBlockBorder(sideBorders, BlockBorderSide.Right);
            BlockBorder? top = GetBlockBorder(sideBorders, BlockBorderSide.Top);
            BlockBorder? bottom = GetBlockBorder(sideBorders, BlockBorderSide.Bottom);
            string fallbackColor = ResolveElementTextColor(element);
            // A Word border group: every paragraph in it carries the whole border, and a top border
            // on a later paragraph is the group's between border.
            bool borderGroup = element.ClassList.Contains(HtmlWordRoundTripMarkers.ParagraphBorderGroupClass);
            for (int index = 0; index < paragraphs.Count; index++) {
                WordParagraph paragraph = paragraphs[index];
                if (borderGroup && index > 0) {
                    paragraph.Borders.MoveTopToBetween();
                }
                ApplyParagraphBorder(paragraph, BlockBorderSide.Left, left, fallbackColor);
                ApplyParagraphBorder(paragraph, BlockBorderSide.Right, right, fallbackColor);
                if ((index == 0 || borderGroup) && applyTopBorder) {
                    ApplyParagraphBorder(paragraph, BlockBorderSide.Top, top, fallbackColor);
                }
                if ((index == paragraphs.Count - 1 || borderGroup) && applyBottomBorder) {
                    ApplyParagraphBorder(paragraph, BlockBorderSide.Bottom, bottom, fallbackColor);
                }
            }
            if (borderGroup) {
                // The between border belongs to the whole group, so the first paragraph carries it too.
                WordParagraph? withBetween = paragraphs.FirstOrDefault(_ => _.Borders.Edge("between").Exists);
                if (withBetween != null) {
                    foreach (WordParagraph paragraph in paragraphs) {
                        if (!paragraph.Borders.Edge("between").Exists) {
                            paragraph.Borders.CopyEdgeFrom(withBetween.Borders, "between");
                        }
                    }
                }
            }

            if (!applyContainerSpacing) {
                return;
            }

            CssStyleMapper.CssProperties box = ParseElementBoxStyles(element);
            // Padding beside a border is the border's w:space; a side border sits outside the text.
            BorderSpacing borderSpacing = ApplyParagraphBorderSpacing(
                element,
                paragraphs,
                box.PaddingLeft ?? 0,
                box.PaddingRight ?? 0,
                applyTopBorder ? box.PaddingTop ?? 0 : 0,
                applyBottomBorder ? box.PaddingBottom ?? 0 : 0);
            bool topPaddingIsSpace = applyTopBorder && borderSpacing.HasTop;
            bool bottomPaddingIsSpace = applyBottomBorder && borderSpacing.HasBottom;
            int horizontalStart = (box.MarginLeft ?? 0) + (box.PaddingLeft ?? 0) + borderSpacing.LeftWidthTwips;
            int horizontalEnd = (box.MarginRight ?? 0) + (box.PaddingRight ?? 0) + borderSpacing.RightWidthTwips;
            foreach (WordParagraph paragraph in paragraphs) {
                if (horizontalStart != 0) {
                    // Container margins add to the paragraph's own indent, including one its style gives.
                    paragraph.IndentationBefore = global::OfficeIMO.OfficeLength.Points((paragraph._document.GetEffectiveIndentationBeforeTwips(paragraph) + horizontalStart) / 20D);
                }
                if (horizontalEnd != 0) {
                    paragraph.IndentationAfter = global::OfficeIMO.OfficeLength.Points(((checked((int?)(paragraph.IndentationAfter?.ToTwips())) ?? 0) + horizontalEnd) / 20D);
                }
            }

            int verticalStart = (box.MarginTop ?? 0) + (topPaddingIsSpace ? 0 : box.PaddingTop ?? 0);
            if (verticalStart != 0) {
                paragraphs[0].LineSpacingBefore = global::OfficeIMO.OfficeLength.Points(((checked((int?)(paragraphs[0].LineSpacingBefore?.ToTwips())) ?? 0) + verticalStart) / 20D);
            }
            int verticalEnd = (box.MarginBottom ?? 0) + (bottomPaddingIsSpace ? 0 : box.PaddingBottom ?? 0);
            if (verticalEnd != 0) {
                WordParagraph last = paragraphs[paragraphs.Count - 1];
                last.LineSpacingAfter = global::OfficeIMO.OfficeLength.Points(((checked((int?)(last.LineSpacingAfter?.ToTwips())) ?? 0) + verticalEnd) / 20D);
            }
        }

        private readonly struct BorderSpacing {
            internal BorderSpacing(bool hasTop, bool hasBottom, int leftWidthTwips, int rightWidthTwips) {
                HasTop = hasTop;
                HasBottom = hasBottom;
                LeftWidthTwips = leftWidthTwips;
                RightWidthTwips = rightWidthTwips;
            }

            internal bool HasTop { get; }
            internal bool HasBottom { get; }
            internal int LeftWidthTwips { get; }
            internal int RightWidthTwips { get; }
        }

        /// <summary>
        /// Gives the paragraphs an element frames the w:space its padding puts beside each of its
        /// borders: the side spaces on every paragraph, the top on the first and the bottom on the
        /// last. Returns whether the first paragraph's top and the last paragraph's bottom border are
        /// the element's, so their padding is border space rather than paragraph spacing, and the CSS
        /// width of each side border, which Word draws outside the text indent.
        /// </summary>
        private BorderSpacing ApplyParagraphBorderSpacing(
            IElement element,
            IReadOnlyList<WordParagraph> paragraphs,
            int paddingLeft,
            int paddingRight,
            int paddingTop,
            int paddingBottom) {
            if (paragraphs.Count == 0 || string.IsNullOrWhiteSpace(element.GetAttribute("style"))) {
                return default;
            }

            ParseElementBlockFrameStyles(element, out _, out var sideBorders);
            BlockBorder? left = GetBlockBorder(sideBorders, BlockBorderSide.Left);
            BlockBorder? right = GetBlockBorder(sideBorders, BlockBorderSide.Right);
            BlockBorder? top = GetBlockBorder(sideBorders, BlockBorderSide.Top);
            BlockBorder? bottom = GetBlockBorder(sideBorders, BlockBorderSide.Bottom);
            string fallbackColor = ResolveElementTextColor(element);
            // A paragraph that keeps its own, different border on a side keeps that border's space.
            foreach (WordParagraph paragraph in paragraphs) {
                if (left.HasValue && paddingLeft > 0 && IsElementBorder(paragraph, BlockBorderSide.Left, left.Value, fallbackColor)) {
                    paragraph.Borders.LeftSpace = OfficeLength.Points(paddingLeft / 20D);
                }
                if (right.HasValue && paddingRight > 0 && IsElementBorder(paragraph, BlockBorderSide.Right, right.Value, fallbackColor)) {
                    paragraph.Borders.RightSpace = OfficeLength.Points(paddingRight / 20D);
                }
            }
            // Every paragraph of a Word border group carries the group's whole border.
            bool borderGroup = element.ClassList.Contains(HtmlWordRoundTripMarkers.ParagraphBorderGroupClass);
            for (int index = 0; index < paragraphs.Count; index++) {
                if (top.HasValue && paddingTop > 0 && (index == 0 || borderGroup) &&
                    IsElementBorder(paragraphs[index], BlockBorderSide.Top, top.Value, fallbackColor)) {
                    paragraphs[index].Borders.TopSpace = OfficeLength.Points(paddingTop / 20D);
                }
                if (bottom.HasValue && paddingBottom > 0 && (index == paragraphs.Count - 1 || borderGroup) &&
                    IsElementBorder(paragraphs[index], BlockBorderSide.Bottom, bottom.Value, fallbackColor)) {
                    paragraphs[index].Borders.BottomSpace = OfficeLength.Points(paddingBottom / 20D);
                }
            }

            // Padding stays paragraph spacing on a side whose border is the paragraph's own.
            bool topIsSpace = top.HasValue && IsElementBorder(paragraphs[0], BlockBorderSide.Top, top.Value, fallbackColor);
            bool bottomIsSpace = bottom.HasValue &&
                IsElementBorder(paragraphs[paragraphs.Count - 1], BlockBorderSide.Bottom, bottom.Value, fallbackColor);
            return new BorderSpacing(topIsSpace, bottomIsSpace, CssWidthTwips(left), CssWidthTwips(right));

            static int CssWidthTwips(BlockBorder? border) =>
                border is { } value
                    ? (int)Math.Round(WordBorderCss.ToCssWidthPoints(value.Style.ToOpenXmlToken(), value.Size / 8D) * 20)
                    : 0;
        }

        private static IReadOnlyList<WordParagraph> DistinctPhysicalParagraphs(
            IReadOnlyList<WordParagraph> paragraphs) {
            var result = new List<WordParagraph>(paragraphs.Count);
            foreach (WordParagraph paragraph in paragraphs) {
                if (!result.Any(existing => existing.Node() == paragraph.Node())) {
                    result.Add(paragraph);
                }
            }
            return result;
        }

        private static BlockBorder? GetBlockBorder(
            IReadOnlyDictionary<BlockBorderSide, BlockBorderState> sideBorders,
            BlockBorderSide side) =>
            sideBorders.TryGetValue(side, out BlockBorderState border) ? border.Materialize() : null;

        private static void ApplyBlockBorderLonghand(
            IDictionary<BlockBorderSide, BlockBorderState> sideBorders,
            IReadOnlyDictionary<BlockBorderSide, BlockBorderState> inheritedBorders,
            BlockBorderSide side,
            string component,
            string value,
            string? backdrop) {
            BlockBorderState border = sideBorders.TryGetValue(side, out BlockBorderState existing)
                ? existing
                : default;
            if (IsCssInheritanceValue(value)) {
                BlockBorderState inherited = inheritedBorders.TryGetValue(side, out BlockBorderState inheritedBorder)
                    ? inheritedBorder
                    : default;
                switch (component) {
                    case "style":
                        border.Style = inherited.Style;
                        break;
                    case "width":
                        border.Size = inherited.Size;
                        break;
                    case "color":
                        border.Color = inherited.Color;
                        border.TransparentColor = inherited.TransparentColor;
                        break;
                    default:
                        return;
                }
                sideBorders[side] = border;
                return;
            }
            if (IsCssWideResetValue(value)) {
                switch (component) {
                    case "style":
                        border.Style = WordBorderStyle.None;
                        break;
                    case "width":
                        border.Size = null;
                        break;
                    case "color":
                        border.Color = null;
                        border.TransparentColor = false;
                        break;
                    default:
                        return;
                }
                sideBorders[side] = border;
                return;
            }
            switch (component) {
                case "style":
                    if (!TryParseBlockBorderStyle(value, out WordBorderStyle style)) {
                        return;
                    }
                    border.Style = style;
                    break;
                case "width":
                    if (!TryParseBlockBorderWidth(value, out uint size)) {
                        return;
                    }
                    border.Size = size;
                    break;
                case "color":
                    if (!TryResolveBlockBorderColor(
                            value,
                            backdrop,
                            out SixColor color,
                            out bool transparentColor)) {
                        return;
                    }
                    border.Color = transparentColor ? null : color;
                    border.TransparentColor = transparentColor;
                    break;
                default:
                    return;
            }
            sideBorders[side] = border;
        }

        private static bool IsCssInheritanceValue(string value) =>
            value.Trim().Equals("inherit", StringComparison.OrdinalIgnoreCase);

        private static bool IsCssWideResetValue(string value) {
            string normalized = value.Trim().ToLowerInvariant();
            return normalized is "initial" or "unset" or "revert" or "revert-layer";
        }

        private static void CopyAllBlockBorders(
            IReadOnlyDictionary<BlockBorderSide, BlockBorderState> source,
            IDictionary<BlockBorderSide, BlockBorderState> destination) {
            foreach (BlockBorderSide side in global::OfficeIMO.Internal.EnumCompat.GetValues<BlockBorderSide>()) {
                CopyBlockBorder(source, destination, side);
            }
        }

        private static void CopyBlockBorder(
            IReadOnlyDictionary<BlockBorderSide, BlockBorderState> source,
            IDictionary<BlockBorderSide, BlockBorderState> destination,
            BlockBorderSide side) {
            destination[side] = source.TryGetValue(side, out BlockBorderState inherited)
                ? inherited
                : default;
        }

        private static void ResetAllBlockBorders(IDictionary<BlockBorderSide, BlockBorderState> sideBorders) {
            foreach (BlockBorderSide side in global::OfficeIMO.Internal.EnumCompat.GetValues<BlockBorderSide>()) {
                sideBorders[side] = default;
            }
        }

        private static bool TryParseBlockBorder(
            string value,
            out WordBorderStyle style,
            out uint size,
            out SixColor color,
            out bool hasExplicitStyle,
            out bool hasExplicitColor,
            out bool hasTransparentColor,
            string? backdrop) {
            hasTransparentColor = false;
            string[] tokens = SplitBorderTokens(value).ToArray();
            string normalized = string.Join(
                " ",
                tokens.Select(token => token.Trim() == "0" ? "0px" : token));
            if (!TryParseBorderTokens(
                    normalized,
                    out style,
                    out size,
                    out color,
                    out hasExplicitStyle,
                    out hasExplicitColor,
                    out _)) {
                return false;
            }

            bool hasExplicitWidth = false;
            foreach (string token in tokens) {
                if (!TryParseRawBlockBorderWidth(token, out double width)) {
                    if (hasExplicitColor &&
                        !TryParseBlockBorderStyle(token, out _) &&
                        TryResolveBlockBorderColor(
                            token,
                            backdrop,
                            out SixColor resolvedColor,
                            out bool transparentColor)) {
                        color = resolvedColor;
                        hasTransparentColor = transparentColor;
                    }
                } else {
                    hasExplicitWidth = true;
                    if (width < 0) {
                        return false;
                    }
                    if (width == 0) {
                        size = 0U;
                    }
                }
            }

            if (!hasExplicitWidth) {
                size = 18U;
            }
            return true;
        }

        private static bool TryParseBlockBorderWidth(string value, out uint size) {
            if (!TryParseRawBlockBorderWidth(value, out double width) || width < 0) {
                size = 0U;
                return false;
            }
            if (width == 0) {
                size = 0U;
                return true;
            }

            return TryParseBorderWidth(value, out size);
        }

        private static bool TryParseRawBlockBorderWidth(string value, out double width) {
            string normalized = value.Trim().ToLowerInvariant();
            if (normalized == "0") {
                width = 0;
                return true;
            }

            if (normalized.EndsWith("px", StringComparison.Ordinal) ||
                normalized.EndsWith("pt", StringComparison.Ordinal)) {
                return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(normalized.Substring(0, normalized.Length - 2), NumberStyles.Float, CultureInfo.InvariantCulture, out width);
            }

            width = 0;
            return false;
        }

        private static bool TryParseBlockBorderStyle(string value, out WordBorderStyle style) =>
            WordBorderCss.TryParseCssStyle(value, out style);

        private static bool TryGetBlockBorderLonghand(
            string propertyName,
            out BlockBorderSide side,
            out string component) {
            string[] pieces = propertyName.Split('-');
            if (pieces.Length == 3 &&
                pieces[0].Equals("border", StringComparison.OrdinalIgnoreCase) &&
                TryParseBlockBorderSide(pieces[1], out side) &&
                (pieces[2].Equals("style", StringComparison.OrdinalIgnoreCase) ||
                 pieces[2].Equals("width", StringComparison.OrdinalIgnoreCase) ||
                 pieces[2].Equals("color", StringComparison.OrdinalIgnoreCase))) {
                component = pieces[2].ToLowerInvariant();
                return true;
            }

            side = default;
            component = string.Empty;
            return false;
        }

        private static bool TryParseBlockBorderSide(string value, out BlockBorderSide side) {
            switch (value.ToLowerInvariant()) {
                case "left":
                    side = BlockBorderSide.Left;
                    return true;
                case "right":
                    side = BlockBorderSide.Right;
                    return true;
                case "top":
                    side = BlockBorderSide.Top;
                    return true;
                case "bottom":
                    side = BlockBorderSide.Bottom;
                    return true;
                default:
                    side = default;
                    return false;
            }
        }

        private static bool TryGetBlockBorderSide(string propertyName, out BlockBorderSide side) {
            switch (propertyName) {
                case "border-left":
                    side = BlockBorderSide.Left;
                    return true;
                case "border-right":
                    side = BlockBorderSide.Right;
                    return true;
                case "border-top":
                    side = BlockBorderSide.Top;
                    return true;
                case "border-bottom":
                    side = BlockBorderSide.Bottom;
                    return true;
                default:
                    side = default;
                    return false;
            }
        }

        private static void ApplyParagraphBorder(
            WordParagraph paragraph,
            BlockBorderSide side,
            BlockBorder? border,
            string fallbackColor) {
            if (!border.HasValue || HasParagraphBorder(paragraph, side)) {
                return;
            }

            BlockBorder value = border.Value;
            string color = value.Color?.ToRgbHex() ?? fallbackColor;
            switch (side) {
                case BlockBorderSide.Left:
                    paragraph.Borders.LeftStyle = value.Style;
                    paragraph.Borders.LeftSize = OfficeLength.Points(value.Size / 8D);
                    paragraph.Borders.LeftColorValue = color;
                    break;
                case BlockBorderSide.Right:
                    paragraph.Borders.RightStyle = value.Style;
                    paragraph.Borders.RightSize = OfficeLength.Points(value.Size / 8D);
                    paragraph.Borders.RightColorValue = color;
                    break;
                case BlockBorderSide.Top:
                    paragraph.Borders.TopStyle = value.Style;
                    paragraph.Borders.TopSize = OfficeLength.Points(value.Size / 8D);
                    paragraph.Borders.TopColorValue = color;
                    break;
                case BlockBorderSide.Bottom:
                    paragraph.Borders.BottomStyle = value.Style;
                    paragraph.Borders.BottomSize = OfficeLength.Points(value.Size / 8D);
                    paragraph.Borders.BottomColorValue = color;
                    break;
            }
        }

        /// <summary>
        /// Whether the paragraph's border on a side is the element's border (same style, width and
        /// colour), or the paragraph has none there, rather than a different border of its own.
        /// </summary>
        private static bool IsElementBorder(WordParagraph paragraph, BlockBorderSide side, BlockBorder border, string fallbackColor) {
            (WordBorderStyle? style, OfficeLength? size, string? color) = side switch {
                BlockBorderSide.Left => (paragraph.Borders.LeftStyle, paragraph.Borders.LeftSize, paragraph.Borders.LeftColorValue),
                BlockBorderSide.Right => (paragraph.Borders.RightStyle, paragraph.Borders.RightSize, paragraph.Borders.RightColorValue),
                BlockBorderSide.Top => (paragraph.Borders.TopStyle, paragraph.Borders.TopSize, paragraph.Borders.TopColorValue),
                _ => (paragraph.Borders.BottomStyle, paragraph.Borders.BottomSize, paragraph.Borders.BottomColorValue),
            };
            string elementColor = border.Color?.ToRgbHex() ?? fallbackColor;
            // An automatic colour follows the text, as a border without a CSS colour does.
            bool sameColor = color == null || string.Equals(color, "auto", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(color, elementColor, StringComparison.OrdinalIgnoreCase);
            return !style.HasValue ||
                (style.Value == border.Style && size == OfficeLength.Points(border.Size / 8D) && sameColor);
        }

        /// <summary>
        /// Whether the element's padding on a side is the w:space of the paragraph's border there,
        /// because the paragraph carries the element's own border on that side.
        /// </summary>
        private bool IsBorderSpacePadding(IElement element, WordParagraph paragraph, BlockBorderSide side) {
            if (string.IsNullOrWhiteSpace(element.GetAttribute("style"))) {
                return false;
            }
            ParseElementBlockFrameStyles(element, out _, out var sideBorders);
            return GetBlockBorder(sideBorders, side) is { } border &&
                IsElementBorder(paragraph, side, border, ResolveElementTextColor(element));
        }

        private static bool HasParagraphBorder(WordParagraph paragraph, BlockBorderSide side) =>
            side switch {
                BlockBorderSide.Left => paragraph.Borders.LeftStyle.HasValue,
                BlockBorderSide.Right => paragraph.Borders.RightStyle.HasValue,
                BlockBorderSide.Top => paragraph.Borders.TopStyle.HasValue,
                BlockBorderSide.Bottom => paragraph.Borders.BottomStyle.HasValue,
                _ => false,
            };

    }
}
