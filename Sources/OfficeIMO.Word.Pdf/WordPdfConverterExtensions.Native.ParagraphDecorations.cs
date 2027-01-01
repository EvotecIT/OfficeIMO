using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private const double MaxNativeParagraphBorderSpacingPoints = 31D;
        // Word places side borders outside the text frame, including a 1.5-point gap. The shading and the borders above
        // and below fill that gap on a side without a border too.
        private const double NativeParagraphBorderHorizontalGapPoints = 1.5D;

        /// <summary>
        /// A full-width rule cannot follow a paragraph's indents or sit under its shading. Such body
        /// paragraphs draw the rule as a panel border instead, so it is painted once, inside the indent.
        /// </summary>
        private static bool HasNativePanelOwnedRule(WordParagraph paragraph, PdfCore.PdfParagraphStyle paragraphStyle) {
            // A numbered heading is laid out as a paragraph, so its borders belong to a panel too.
            if (GetHeadingLevel(paragraph) > 0 && WordDocumentTraversal.GetListInfo(paragraph) == null) {
                return false;
            }
            double left = paragraphStyle.IndentStart.ToPoints() + Math.Min(paragraphStyle.FirstLineIndent.ToPoints(), 0D);
            return ParseNativeColor(GetNativeEffectiveParagraphShadingFill(paragraph)).HasValue ||
                Math.Abs(left) > 0.01D || Math.Abs(paragraphStyle.IndentEnd.ToPoints()) > 0.01D;
        }

        /// <summary>
        /// Where a paragraph's shading and borders start. A number aligned right or centered on its position reaches out
        /// to the left of them.
        /// </summary>
        private static double ResolveNativeParagraphPanelLeft(WordParagraph paragraph, PdfCore.PdfParagraphStyle paragraphStyle) =>
            WordDocumentTraversal.GetListInfo(paragraph) is { Alignment: OfficeHorizontalAlignment.Right or OfficeHorizontalAlignment.Center } &&
                !HasNativeRemovedNumber(paragraph)
                ? ResolveNativeParagraphBorderGroupLeft(paragraph, GetNativeParagraphStyleDefaults(paragraph))
                : paragraphStyle.IndentStart.ToPoints() + Math.Min(paragraphStyle.FirstLineIndent.ToPoints(), 0D);

        private static PdfCore.PdfPanelStyle? CreateNativeParagraphPanelStyle(WordParagraph paragraph, PdfCore.PdfParagraphStyle paragraphStyle) {
            NativeParagraphBorders borders = GetNativeEffectiveParagraphBorders(paragraph);
            global::OfficeIMO.OfficeColor? background = ParseNativeColor(GetNativeEffectiveParagraphShadingFill(paragraph));
            (global::OfficeIMO.OfficeColor? Color, double Width)? border = GetNativeUniformParagraphBorder(borders);
            bool renderAsRule = !background.HasValue && !HasNativeBorder(borders.Between.Style) &&
                !HasNativePanelOwnedRule(paragraph, paragraphStyle) &&
                (HasNativeOnlyTopParagraphBorder(borders) || HasNativeOnlyBottomParagraphBorder(borders));
            if (renderAsRule) {
                return null;
            }

            bool hasParagraphBorder = HasNativeParagraphBorder(borders);
            if (!background.HasValue && border == null && !hasParagraphBorder) {
                double openTop = GetNativeUndrawnBorderSpace(paragraph, borders.Top, next: false);
                double openBottom = GetNativeUndrawnBorderSpace(paragraph, borders.Bottom, next: true);
                if (openTop <= 0D && openBottom <= 0D) return null;
                return new PdfCore.PdfPanelStyle {
                    BorderWidth = OfficeLength.Zero,
                    Padding = OfficeInsets.Uniform(OfficeLength.Zero),
                    PaddingTopOverride = openTop,
                    PaddingBottomOverride = openBottom,
                    LeftInset = OfficeLength.Points(paragraphStyle.IndentStart.ToPoints() + Math.Min(paragraphStyle.FirstLineIndent.ToPoints(), 0D)),
                    RightInset = OfficeLength.Points(paragraphStyle.IndentEnd.ToPoints()),
                    FitInsetsToFrame = true,
                    AllowTrailingPaddingOverflow = true,
                    SpacingBefore = paragraphStyle.SpacingBefore ?? OfficeLength.Zero,
                    SpacingAfter = OfficeLength.Points((paragraphStyle.SpacingAfter?.ToPoints()) ?? 6D),
                    ClipSpacingAfterAtFrameEnd = true,
                    KeepWithNext = paragraphStyle.KeepWithNext,
                    Alignment = ResolveNativeParagraphAlign(paragraph, allowJustify: false)
                };
            }

            bool backgroundOnly = background.HasValue && border == null && !hasParagraphBorder;
            var style = new PdfCore.PdfPanelStyle {
                OpenSideOutset = NativeParagraphBorderHorizontalGapPoints,
                Background = background,
                BorderColor = border?.Color,
                BorderWidth = global::OfficeIMO.OfficeLength.Points(border?.Width ?? 0D),
                Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D)),
                LeftInset = OfficeLength.Points(ResolveNativeParagraphPanelLeft(paragraph, paragraphStyle)),
                RightInset = OfficeLength.Points(paragraphStyle.IndentEnd.ToPoints()),
                FitInsetsToFrame = true,
                PaddingTopOverride = backgroundOnly ? 0D : ResolveNativeParagraphPanelPadding(borders.Top),
                PaddingBottomOverride = backgroundOnly ? 0D : ResolveNativeParagraphPanelPadding(borders.Bottom),
                RepeatFragmentDecoration = !hasParagraphBorder,
                AllowTrailingPaddingOverflow = hasParagraphBorder,
                FragmentBottomInset = global::OfficeIMO.OfficeLength.Points(hasParagraphBorder && !UsesModernNativeWordLayout(paragraph._document)
                    ? ResolveNativeParagraphPanelPadding(borders.Bottom) : 0D),
                SpacingBefore = paragraphStyle.SpacingBefore ?? global::OfficeIMO.OfficeLength.Zero,
                SpacingAfter = global::OfficeIMO.OfficeLength.Points((paragraphStyle.SpacingAfter?.ToPoints()) ?? 6D),
                ClipSpacingAfterAtFrameEnd = true,
                KeepWithNext = paragraphStyle.KeepWithNext,
                Alignment = ResolveNativeParagraphAlign(paragraph, allowJustify: false)
            };

            if (hasParagraphBorder) {
                style.TopBorder = CreateNativePanelBorder(borders.Top);
                style.RightBorder = CreateNativePanelBorder(borders.Right);
                style.BottomBorder = CreateNativePanelBorder(borders.Bottom);
                style.LeftBorder = CreateNativePanelBorder(borders.Left);
                if (style.TopBorder is { } top) {
                    top.Offset = global::OfficeIMO.OfficeLength.Points(-GetNativeBorderThickness(borders.Top) / 2D);
                    style.TopBorder = top;
                }
                if (style.BottomBorder is { } bottom) {
                    bottom.Offset = global::OfficeIMO.OfficeLength.Points(-GetNativeBorderThickness(borders.Bottom) / 2D);
                    style.BottomBorder = bottom;
                }
                if (style.LeftBorder is { } left) {
                    left.Offset = global::OfficeIMO.OfficeLength.Points(NativeParagraphBorderHorizontalGapPoints + Math.Min(borders.Left.Space ?? 0D, MaxNativeParagraphBorderSpacingPoints) + GetNativeBorderThickness(borders.Left) / 2D);
                    style.LeftBorder = left;
                }
                if (style.RightBorder is { } right) {
                    right.Offset = global::OfficeIMO.OfficeLength.Points(NativeParagraphBorderHorizontalGapPoints + Math.Min(borders.Right.Space ?? 0D, MaxNativeParagraphBorderSpacingPoints) + GetNativeBorderThickness(borders.Right) / 2D);
                    style.RightBorder = right;
                }
            }

            JoinNativeParagraphBorderGroup(paragraph, borders, style);
            return style;
        }

        /// <summary>
        /// The space of a top or bottom border whose style is "none". Word draws no line but keeps its distance from the
        /// text, once for neighbouring paragraphs with the same border. A "nil" border has neither.
        /// </summary>
        private static double GetNativeUndrawnBorderSpace(WordParagraph paragraph, NativeParagraphBorderSide side, bool next) {
            if (side.Style != "none" || side.Space is not > 0U) return 0D;
            OfficeXmlNode neighbor = GetNativeBorderNeighbor(paragraph.Node(), next, out bool sameParagraph);
            if (sameParagraph) return 0D;
            if (neighbor.IsW("p")) {
                NativeParagraphBorders other = GetNativeEffectiveParagraphBorders(paragraph._document.ParagraphView(neighbor));
                NativeParagraphBorderSide same = next ? other.Bottom : other.Top;
                if (same.Style == side.Style && same.Space == side.Space) return 0D;
            }
            return Math.Min(side.Space.Value, MaxNativeParagraphBorderSpacingPoints);
        }

        private static bool IsNativeHorizontalRuleParagraph(WordParagraph paragraph, IReadOnlyList<WordParagraph> runs, string content) {
            if (!string.IsNullOrEmpty(content) ||
                paragraph.Image != null ||
                paragraph.NativeShape() != null ||
                paragraph.NativeTextBox() != null ||
                runs.Any(run => run.IsImage || !string.IsNullOrEmpty(run.Text))) {
                return false;
            }

            return HasNativeOnlyBottomParagraphBorder(GetNativeEffectiveParagraphBorders(paragraph));
        }

        // An empty paragraph with only a bottom border keeps the line of its paragraph mark: the border is drawn
        // below that line, its border space away, and the paragraph spacing follows the border. The mark's line and
        // the border space are the rule's leading offset, so they move to a new page together with the stroke.
        private static PdfCore.PdfHorizontalRuleStyle? CreateNativeHorizontalRuleStyle(WordParagraph paragraph, PdfCore.PdfParagraphStyle paragraphStyle,
            NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
            NativeParagraphBorders borders = GetNativeEffectiveParagraphBorders(paragraph);
            if (!HasNativeBorder(borders.Bottom.Style)) {
                return null;
            }

            double markLine = ShouldRenderNativeEmptyParagraphLineBox(paragraph)
                ? MeasureNativeEmptyParagraphLineHeight(paragraph, nativeDefaults, nativeFontMap)
                : 0D;
            return new PdfCore.PdfHorizontalRuleStyle {
                LeadingOffset = markLine + (borders.Bottom.Space ?? 0D),
                SideOutset = NativeParagraphBorderHorizontalGapPoints,
                Thickness = global::OfficeIMO.OfficeLength.Points((borders.Bottom.Size ?? 4U) / 8D),
                Color = ParseNativeColor(NormalizeNativeBorderColor(borders.Bottom.ColorHex)) ?? global::OfficeIMO.OfficeColor.Black,
                SpacingBefore = global::OfficeIMO.OfficeLength.Zero,
                SpacingAfter = global::OfficeIMO.OfficeLength.Points((paragraphStyle.SpacingAfter?.ToPoints()) ?? nativeDefaults.ParagraphSpacingAfter),
                KeepWithNext = paragraphStyle.KeepWithNext
            };
        }

        private static PdfCore.PdfHorizontalRuleStyle? CreateNativeBottomBorderRuleStyle(WordParagraph paragraph, PdfCore.PdfParagraphStyle paragraphStyle) {
            NativeParagraphBorders borders = GetNativeEffectiveParagraphBorders(paragraph);
            if (HasNativePanelOwnedRule(paragraph, paragraphStyle)) {
                return null;
            }
            // A following empty paragraph with the same border closes the group with its own rule.
            if (!HasNativeOnlyBottomParagraphBorder(borders) || HasNativeMatchingBorderNeighbor(paragraph, borders, next: true) ||
                HasNativeMatchingRuleAfter(paragraph, borders)) {
                return null;
            }

            return new PdfCore.PdfHorizontalRuleStyle {
                Thickness = global::OfficeIMO.OfficeLength.Points((borders.Bottom.Size ?? 4U) / 8D),
                Color = ParseNativeColor(NormalizeNativeBorderColor(borders.Bottom.ColorHex)) ?? global::OfficeIMO.OfficeColor.Black,
                SpacingBefore = global::OfficeIMO.OfficeLength.Points(borders.Bottom.Space ?? 0D),
                SpacingAfter = global::OfficeIMO.OfficeLength.Points((paragraphStyle.SpacingAfter?.ToPoints()) ?? 6D),
                KeepWithNext = paragraphStyle.KeepWithNext,
                LeadsParagraph = false,
                SideOutset = NativeParagraphBorderHorizontalGapPoints
            };
        }

        // The thin line of a thick and thin border, and the small gap beside it, keep this width at every border size.
        private const double NativeThinBorderLinePoints = 0.75D;
        // So does the thicker of the thin lines beside a large gap.
        private const double NativeLargeGapBorderLinePoints = 1.5D;

        /// <summary>
        /// The widths of a border's lines and of the gaps between them, from the top down or from the left. Word names a thick and
        /// thin border from the bottom up, for a top border as for a bottom one. Null for a border of one line.
        /// </summary>
        private static double[]? GetNativeCompoundBorderStrokes(string? style, uint? size) {
            double width = (size ?? 4U) / 8D, half = width / 2D;
            const double thin = NativeThinBorderLinePoints, large = NativeLargeGapBorderLinePoints;
            return style switch {
                "double" => new[] { width, width, width },
                "triple" => new[] { width, width, width, width, width },
                "thinThickSmallGap" => new[] { width, thin, thin },
                "thickThinSmallGap" => new[] { thin, thin, width },
                "thinThickThinSmallGap" => new[] { thin, thin, width, thin, thin },
                "thinThickMediumGap" => new[] { width, half, half },
                "thickThinMediumGap" => new[] { half, half, width },
                "thinThickThinMediumGap" => new[] { half, half, width, half, half },
                "thinThickLargeGap" => new[] { large, width, thin },
                "thickThinLargeGap" => new[] { thin, width, large },
                "thinThickThinLargeGap" => new[] { thin, width, large, width, thin },
                _ => null
            };
        }

        private static double[] GetNativeBorderStrokes(NativeParagraphBorderSide border) =>
            GetNativeCompoundBorderStrokes(border.Style, border.Size) ?? new[] { (border.Size ?? 4U) / 8D };

        private static double GetNativeBorderThickness(NativeParagraphBorderSide border) => GetNativeBorderStrokes(border).Sum();

        private static void RenderNativeBorderRule(INativePdfFlow flow, PdfCore.PdfHorizontalRuleStyle style, NativeParagraphBorderSide border) {
            double[] strokes = GetNativeBorderStrokes(border);
            if (strokes.Length == 1) {
                flow.HR(style: style);
                return;
            }
            PdfCore.PdfHorizontalRuleStyle first = style.Clone();
            first.Thickness = global::OfficeIMO.OfficeLength.Points(strokes[0]);
            first.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            first.KeepWithNext = true;
            flow.HR(style: first);
            for (int index = 2; index < strokes.Length; index += 2) {
                PdfCore.PdfHorizontalRuleStyle next = style.Clone();
                next.LeadingOffset = 0D;
                next.SpacingBefore = global::OfficeIMO.OfficeLength.Points(strokes[index - 1]);
                next.Thickness = global::OfficeIMO.OfficeLength.Points(strokes[index]);
                if (index < strokes.Length - 1) {
                    next.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
                    next.KeepWithNext = true;
                }
                flow.HR(style: next);
            }
        }

        private static void RenderNativeParagraphBottomBorder(INativePdfFlow flow, PdfCore.PdfHorizontalRuleStyle style, WordParagraph paragraph) {
            RenderNativeBorderRule(flow, style, GetNativeEffectiveParagraphBorders(paragraph).Bottom);
            // The rule paints part of the preceding paragraph. Its trailing
            // paragraph spacing still collapses against the next paragraph.
            if (flow is NativeSpacingCollapseFlow collapse) collapse.RestorePendingSpacingAfter(style.SpacingAfter.ToPoints());
        }

        /// <summary>
        /// Draws the line of a paragraph with only a top border, which takes its own room above the paragraph's text or empty line.
        /// The returned style leaves out the spacing before that the line has taken.
        /// </summary>
        private static PdfCore.PdfParagraphStyle RenderNativeParagraphTopBorder(INativePdfFlow flow, WordParagraph paragraph, PdfCore.PdfParagraphStyle style) {
            if (CreateNativeTopBorderRuleStyle(paragraph, style) is not { } rule) return style;
            PdfCore.PdfParagraphStyle below = style.Clone();
            below.SpacingBefore = OfficeLength.Zero;
            if (flow is NativeSpacingCollapseFlow collapse)
                rule.SpacingBefore = OfficeLength.Points(collapse.ResolveSpacingBefore(rule.SpacingBefore.ToPoints()));
            NativeParagraphBorderSide top = GetNativeEffectiveParagraphBorders(paragraph).Top;
            RenderNativeBorderRule(flow, rule, top);
            KeepNativeAnchorsAboveLeadingSpace(below, rule.SpacingBefore.ToPoints() + GetNativeBorderThickness(top) + rule.SpacingAfter.ToPoints());
            return below;
        }

        private static PdfCore.PdfHorizontalRuleStyle? CreateNativeTopBorderRuleStyle(WordParagraph paragraph, PdfCore.PdfParagraphStyle paragraphStyle) {
            NativeParagraphBorders borders = GetNativeEffectiveParagraphBorders(paragraph);
            if (HasNativePanelOwnedRule(paragraph, paragraphStyle)) {
                return null;
            }
            if (!HasNativeOnlyTopParagraphBorder(borders) || HasNativeMatchingBorderNeighbor(paragraph, borders, next: false)) {
                return null;
            }

            return new PdfCore.PdfHorizontalRuleStyle {
                Thickness = global::OfficeIMO.OfficeLength.Points((borders.Top.Size ?? 4U) / 8D),
                Color = ParseNativeColor(NormalizeNativeBorderColor(borders.Top.ColorHex)) ?? global::OfficeIMO.OfficeColor.Black,
                SpacingBefore = paragraphStyle.SpacingBefore ?? global::OfficeIMO.OfficeLength.Zero,
                SpacingAfter = global::OfficeIMO.OfficeLength.Points(borders.Top.Space ?? 0D),
                KeepWithNext = true,
                LeadsParagraph = true,
                SideOutset = NativeParagraphBorderHorizontalGapPoints
            };
        }

        private static (global::OfficeIMO.OfficeColor? Color, double Width)? GetNativeUniformParagraphBorder(NativeParagraphBorders borders) {
            if (!HasNativeBorder(borders.Top.Style) ||
                !HasNativeBorder(borders.Bottom.Style) ||
                !HasNativeBorder(borders.Left.Style) ||
                !HasNativeBorder(borders.Right.Style)) {
                return null;
            }

            if (borders.Top.Style != borders.Bottom.Style ||
                borders.Top.Style != borders.Left.Style ||
                borders.Top.Style != borders.Right.Style) {
                return null;
            }

            uint topSize = borders.Top.Size ?? 4U;
            if (topSize != (borders.Bottom.Size ?? 4U) ||
                topSize != (borders.Left.Size ?? 4U) ||
                topSize != (borders.Right.Size ?? 4U)) {
                return null;
            }

            string? topColor = NormalizeNativeBorderColor(borders.Top.ColorHex);
            if (!string.Equals(topColor, NormalizeNativeBorderColor(borders.Bottom.ColorHex), StringComparison.OrdinalIgnoreCase) ||
                !string.Equals(topColor, NormalizeNativeBorderColor(borders.Left.ColorHex), StringComparison.OrdinalIgnoreCase) ||
                !string.Equals(topColor, NormalizeNativeBorderColor(borders.Right.ColorHex), StringComparison.OrdinalIgnoreCase)) {
                return null;
            }

            global::OfficeIMO.OfficeColor color = ParseNativeColor(topColor) ?? global::OfficeIMO.OfficeColor.Black;
            return (color, topSize / 8D);
        }

        private static bool HasNativeBorder(string? style) =>
            style != null && style != "nil" && style != "none";

        private static bool HasNativeBorder(WordBorderStyle? style) =>
            style.HasValue && HasNativeBorder(style.Value.ToOpenXmlToken());

        private static bool HasNativeParagraphBorder(NativeParagraphBorders borders) =>
            HasNativeBorder(borders.Top.Style) ||
            HasNativeBorder(borders.Right.Style) ||
            HasNativeBorder(borders.Bottom.Style) ||
            HasNativeBorder(borders.Left.Style) ||
            HasNativeBorder(borders.Between.Style);

        private static PdfCore.PdfPanelBorder? CreateNativePanelBorder(NativeParagraphBorderSide border) {
            if (!HasNativeBorder(border.Style)) {
                return null;
            }

            return new PdfCore.PdfPanelBorder {
                Color = ParseNativeColor(NormalizeNativeBorderColor(border.ColorHex)) ?? global::OfficeIMO.OfficeColor.Black,
                Width = global::OfficeIMO.OfficeLength.Points((border.Size ?? 4U) / 8D),
                Strokes = GetNativeCompoundBorderStrokes(border.Style, border.Size)
            };
        }

        private static double ResolveNativeParagraphPanelPadding(NativeParagraphBorderSide border) =>
            HasNativeBorder(border.Style)
                ? Math.Min(border.Space ?? 0D, MaxNativeParagraphBorderSpacingPoints) + GetNativeBorderThickness(border)
                : 0D;

        private static bool HasNativeOnlyBottomParagraphBorder(NativeParagraphBorders borders) =>
            HasNativeBorder(borders.Bottom.Style) &&
            !HasNativeBorder(borders.Between.Style) &&
            !HasNativeBorder(borders.Top.Style) &&
            !HasNativeBorder(borders.Left.Style) &&
            !HasNativeBorder(borders.Right.Style);

        private static bool HasNativeOnlyTopParagraphBorder(NativeParagraphBorders borders) =>
            HasNativeBorder(borders.Top.Style) &&
            !HasNativeBorder(borders.Between.Style) &&
            !HasNativeBorder(borders.Bottom.Style) &&
            !HasNativeBorder(borders.Left.Style) &&
            !HasNativeBorder(borders.Right.Style);

        private static string? NormalizeNativeBorderColor(string? color) =>
            string.IsNullOrWhiteSpace(color) || string.Equals(color, "auto", StringComparison.OrdinalIgnoreCase)
                ? null
                : color;

        // A direct shading declaration, including an automatic fill, replaces the style fill. A pattern is drawn as the mix of its colors.
        private static string? GetNativeEffectiveParagraphShadingFill(WordParagraph paragraph) =>
            paragraph.ParagraphPropertiesNode().WChild("shd") is { Exists: true } shading
                ? WordConverterNodes.ResolveShadingFillColorHex(shading, paragraph._document)
                : GetNativeParagraphStyleDefaults(paragraph).ShadingFillColorHex;

        private static NativeParagraphBorders GetNativeEffectiveParagraphBorders(WordParagraph paragraph) =>
            MergeNativeParagraphBorders(GetNativeParagraphStyleDefaults(paragraph).Borders, GetNativeDirectParagraphBorders(paragraph));

        private static NativeParagraphBorders GetNativeDirectParagraphBorders(WordParagraph paragraph) {
            OfficeXmlNode borders = paragraph.Node().WChild("pPr").WChild("pBdr");
            return new NativeParagraphBorders(
                ReadNativeParagraphBorderSide(borders.WChild("top")) ?? default,
                ReadNativeParagraphBorderSide(borders.WChild("right")) ?? default,
                ReadNativeParagraphBorderSide(borders.WChild("bottom")) ?? default,
                ReadNativeParagraphBorderSide(borders.WChild("left")) ?? default) {
                Between = ReadNativeParagraphBorderSide(borders.WChild("between")) ?? default
            };
        }

        private static NativeParagraphBorders MergeNativeParagraphBorders(NativeParagraphBorders styleBorders, NativeParagraphBorders directBorders) =>
            styleBorders with {
                Top = directBorders.Top.IsEmpty ? styleBorders.Top : directBorders.Top,
                Right = directBorders.Right.IsEmpty ? styleBorders.Right : directBorders.Right,
                Bottom = directBorders.Bottom.IsEmpty ? styleBorders.Bottom : directBorders.Bottom,
                Left = directBorders.Left.IsEmpty ? styleBorders.Left : directBorders.Left,
                Between = directBorders.Between.IsEmpty ? styleBorders.Between : directBorders.Between
            };

    }
}
