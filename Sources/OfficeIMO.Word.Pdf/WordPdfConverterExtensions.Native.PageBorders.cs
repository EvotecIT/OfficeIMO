using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        private static readonly string[] NativePageBorderSides = { "top", "left", "bottom", "right" };

        /// <summary>
        /// The page borders Word draws for a section. While changes are shown, a section that lost its borders in a tracked
        /// change keeps drawing the ones it had.
        /// </summary>
        private static OfficeXmlNode GetNativePageBorders(WordSection section) {
            OfficeXmlNode properties = section.Node(), borders = properties.WChild("pgBorders");
            return borders.IsNone && CurrentNativeReviewMarkup != null
                ? properties.WChild("sectPrChange").WChild("sectPr").WChild("pgBorders") : borders;
        }

        /// <summary>Draws a section's page borders with the distances, sides and pages Word stores for them.</summary>
        private static void ConfigureNativePageBorders(PdfCore.PdfPageBuilder page, WordSection section) {
            OfficeXmlNode borders = GetNativePageBorders(section);
            if (!HasNativePageBorders(borders)) return;
            bool fromText = borders.WAttr("offsetFrom") != "page";
            OfficeXmlNode settings = section._document.SettingsNode();
            page.PageBorder(new PdfCore.PdfPageBorder {
                Frame = new PdfCore.PdfPageBorderFrame {
                    Top = Side("top"),
                    Right = Side("right"),
                    Bottom = Side("bottom"),
                    Left = Side("left"),
                    Space = (Space("top"), Space("right"), Space("bottom"), Space("left")),
                    HasShadow = HasNativeBorderShadow(borders),
                    MeasuredFromText = fromText,
                    // Unless the document turns it off, a border measured from the text goes around headers and footers too.
                    HeaderDistance = fromText && settings.WChild("bordersDoNotSurroundHeader").OnOff() != true && HasNativeSectionStory(section, isFooter: false)
                        ? section.PageSetup.Margins.HeaderDistance?.ToPoints() : null,
                    FooterDistance = fromText && settings.WChild("bordersDoNotSurroundFooter").OnOff() != true && HasNativeSectionStory(section, isFooter: true)
                        ? section.PageSetup.Margins.FooterDistance?.ToPoints() : null,
                    Pages = borders.WAttr("display") switch {
                        "firstPage" => PdfCore.PdfPageBorderPages.First,
                        "notFirstPage" => PdfCore.PdfPageBorderPages.NotFirst,
                        _ => PdfCore.PdfPageBorderPages.All
                    }
                }
            });

            PdfCore.PdfCellBorderSide? Side(string side) =>
                CreateNativePageBorderSide(borders.WChild(side), section._document, isFarSide: side is "bottom" or "right");

            double Space(string side) => borders.WChild(side).WUInt32("space") ?? 0U;
        }

        /// <summary>Whether a page border has a shadow. Word draws it for borders of straight lines.</summary>
        private static bool HasNativeBorderShadow(OfficeXmlNode borders) =>
            NativePageBorderSides.Select(side => borders.WChild(side)).Any(border => HasNativeBorder(border.WVal()) &&
                WordXml.ParseOnOff(border.WAttr("shadow")) == true && !IsNativeArtBorder(border.WVal()) && CreateNativePageBorderOrnament(border) == null);

        private static PdfCore.PdfCellBorderSide? CreateNativePageBorderSide(OfficeXmlNode border, WordDocument document, bool isFarSide) {
            string? style = border.WVal(), color = WordConverterNodes.ResolveBorderColorHex(border, document);
            if (CreateNativePageBorderOrnament(border) is { } pattern) {
                PdfCore.PdfCellBorderSide side = CreateNativeCellBorderSide("single", pattern.Color ?? color, 8U)!;
                side.Width = global::OfficeIMO.OfficeLength.Points(pattern.Size);
                side.Ornament = pattern.Ornament;
                return side;
            }
            // An art border stores its size in points, not eighths. One that is made of pictures is drawn as a thin line in its place.
            if (IsNativeArtBorder(style)) return CreateNativeCellBorderSide("single", color, 8U);
            PdfCore.PdfCellBorderSide? line = CreateNativeCellBorderSide(style, color, border.WUInt32("sz"));
            if (line == null) return null;
            line.DashPattern = GetNativePageBorderDashes(style);
            if (style is "threeDEmboss" or "threeDEngrave") SetNativeRelief(line, engraved: style == "threeDEngrave");
            // A border kept as a frame, as one with a shadow is, turns the order of its lines around on the other two sides, so that it is the same all around.
            if (isFarSide && line.Strokes != null && (WordXml.ParseOnOff(border.WAttr("frame")) == true || WordXml.ParseOnOff(border.WAttr("shadow")) == true)) {
                line.Strokes = line.Strokes.AsEnumerable().Reverse().ToArray();
                line.StrokeColors = line.StrokeColors?.AsEnumerable().Reverse().ToArray();
            }
            return line;
        }

        /// <summary>
        /// Gives a line the three strokes of a raised or lowered border, which touch each other: a light one, a wide one in a
        /// darker shade and the darkest, from the top down or from the left. A lowered border has them the other way around.
        /// </summary>
        private static void SetNativeRelief(PdfCore.PdfCellBorderSide line, bool engraved) {
            double width = line.Width.ToPoints(), edge = Math.Min(NativeLargeGapBorderLinePoints, Math.Max(NativeThinBorderLinePoints, width));
            global::OfficeIMO.OfficeColor color = line.Color!.Value;
            // Black has no darker shades, so its border goes up to a light gray instead.
            global::OfficeIMO.OfficeColor[] shades = color.R == 0 && color.G == 0 && color.B == 0
                ? new[] { global::OfficeIMO.OfficeColor.FromRgb(192, 192, 192), global::OfficeIMO.OfficeColor.FromRgb(96, 96, 96), color }
                : new[] { color, OfficeColorTransforms.OffsetLuminance(color, -.29D), OfficeColorTransforms.OffsetLuminance(color, -1D / 3D) };
            line.LineStyle = PdfCore.PdfCellBorderLineStyle.TwoLine;
            line.Strokes = new[] { edge, 0D, width, 0D, edge };
            line.StrokeColors = engraved ? shades.AsEnumerable().Reverse().ToArray() : shades;
        }

        /// <summary>
        /// The pattern of a border that is not made of straight lines, with its thickness and, where Word doesn't use the color of
        /// the border, its own color. Null for lines, and for art borders whose pictures the PDF doesn't draw.
        /// </summary>
        private static (PdfCore.PdfPageBorderOrnament Ornament, double Size, string? Color)? CreateNativePageBorderOrnament(OfficeXmlNode border) {
            uint? stored = border.WUInt32("sz");
            // Word draws a wave in two sizes and the double wave and the slanted dashes in one, whatever width is stored.
            switch (border.WVal()) {
                case "wave": return stored == 12U ? Lines(PdfCore.PdfPageBorderPattern.Wave, 3.75D, 7.5D) : Lines(PdfCore.PdfPageBorderPattern.Wave, 3D, 6D);
                case "doubleWave": return Lines(PdfCore.PdfPageBorderPattern.DoubleWave, 5.2D, 5.2D);
                case "dashDotStroked": return Lines(PdfCore.PdfPageBorderPattern.SlantedDashDot, 3D, 5.76D);
            }
            PdfCore.PdfPageBorderPattern? pattern = border.WVal() switch {
                "basicBlackDashes" => PdfCore.PdfPageBorderPattern.Dashes,
                "basicBlackDots" => PdfCore.PdfPageBorderPattern.Dots,
                "basicBlackSquares" => PdfCore.PdfPageBorderPattern.Squares,
                "basicThinLines" => PdfCore.PdfPageBorderPattern.ThinLines,
                "basicWhiteDashes" => PdfCore.PdfPageBorderPattern.HollowDashes,
                "basicWhiteDots" => PdfCore.PdfPageBorderPattern.HollowDots,
                "basicWhiteSquares" => PdfCore.PdfPageBorderPattern.HollowSquares,
                "basicWideInline" => PdfCore.PdfPageBorderPattern.WideInner,
                "basicWideMidline" => PdfCore.PdfPageBorderPattern.WideMiddle,
                "basicWideOutline" => PdfCore.PdfPageBorderPattern.WideOuter,
                "checkedBarBlack" => PdfCore.PdfPageBorderPattern.CheckedBar,
                "checkered" => PdfCore.PdfPageBorderPattern.Checkers,
                "diamondsGray" => PdfCore.PdfPageBorderPattern.Diamonds,
                _ => null
            };
            if (pattern is not { } art) return null;
            // The width of an art border is in points and between 1 and 31.
            double size = Math.Min(31D, Math.Max(1D, stored ?? 1U));
            bool dashes = art is PdfCore.PdfPageBorderPattern.Dashes or PdfCore.PdfPageBorderPattern.HollowDashes;
            return (new PdfCore.PdfPageBorderOrnament(art, dashes ? size * 2.5D : size), size, art == PdfCore.PdfPageBorderPattern.Diamonds ? "808080" : null);

            static (PdfCore.PdfPageBorderOrnament, double, string?) Lines(PdfCore.PdfPageBorderPattern pattern, double size, double period) =>
                (new PdfCore.PdfPageBorderOrnament(pattern, period), size, null);
        }

        /// <summary>The dashes and gaps Word prints for a border line, as multiples of its width.</summary>
        private static double[]? GetNativePageBorderDashes(string? style) => style switch {
            "dotted" => new[] { 1D, 1D },
            "dashed" => new[] { 4D, 4D },
            "dashSmallGap" => new[] { 4D, 1D },
            "dotDash" => new[] { 7D, 3D, 3D, 3D },
            "dotDotDash" => new[] { 6D, 2D, 2D, 2D, 2D, 2D },
            _ => null
        };

        private static bool HasNativePageBorders(OfficeXmlNode borders) =>
            NativePageBorderSides.Any(side => HasNativeBorder(borders.WChild(side).WVal()));

        /// <summary>The art borders of a section that the PDF replaces with a thin line, because they are made of pictures.</summary>
        private static IEnumerable<string> GetNativeUndrawnPageBorders(OfficeXmlNode borders) =>
            NativePageBorderSides.Select(side => borders.WChild(side)).Where(border => IsNativeArtBorder(border.WVal()) && CreateNativePageBorderOrnament(border) == null)
                .Select(border => border.WVal()!).Distinct();

        private static bool IsNativeArtBorder(string? style) => HasNativeBorder(style) && style is not (
            "single" or "thick" or "double" or "dotted" or "dashed" or "dotDash" or "dotDotDash" or "triple" or
            "thinThickSmallGap" or "thickThinSmallGap" or "thinThickThinSmallGap" or "thinThickMediumGap" or "thickThinMediumGap" or
            "thinThickThinMediumGap" or "thinThickLargeGap" or "thickThinLargeGap" or "thinThickThinLargeGap" or "wave" or "doubleWave" or
            "dashSmallGap" or "dashDotStroked" or "threeDEmboss" or "threeDEngrave" or "outset" or "inset");

        /// <summary>Whether two sections draw the same page borders, so one page setup can serve both.</summary>
        private static bool NativePageBordersEquivalent(WordSection first, WordSection second) =>
            string.Equals(DescribeNativePageBorders(first), DescribeNativePageBorders(second), StringComparison.Ordinal);

        private static string DescribeNativePageBorders(WordSection section) {
            OfficeXmlNode borders = GetNativePageBorders(section);
            return !HasNativePageBorders(borders) ? string.Empty : borders.WAttr("offsetFrom") + "|" + borders.WAttr("display") + "|" +
                string.Join("|", NativePageBorderSides.Select(side => borders.WChild(side)).Select(border => string.Join(",",
                    border.WVal(), border.WAttr("sz"), border.WAttr("space"), border.WAttr("shadow"), border.WAttr("frame"),
                    WordConverterNodes.ResolveBorderColorHex(border, section._document))));
        }
    }
}
