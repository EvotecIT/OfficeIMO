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
            page.PageBorder(new PdfCore.PdfPageBorder { Frame = CreateFrame(inner: false) });

            PdfCore.PdfPageBorderFrame CreateFrame(bool inner) =>
                new PdfCore.PdfPageBorderFrame {
                    Top = Side("top", inner),
                    Right = Side("right", inner),
                    Bottom = Side("bottom", inner),
                    Left = Side("left", inner),
                    Space = (Space("top", inner), Space("right", inner), Space("bottom", inner), Space("left", inner)),
                    Inner = !inner && NativePageBorderSides.Any(side => HasNativeInnerPageBorderLine(borders.WChild(side).WVal(), side)) ? CreateFrame(inner: true) : null,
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
                };

            PdfCore.PdfCellBorderSide? Side(string side, bool inner) {
                OfficeXmlNode border = borders.WChild(side);
                PdfCore.PdfCellBorderSide? line = CreateNativePageBorderSide(border, section._document);
                if (!inner) return line;
                if (line == null || !HasNativeInnerPageBorderLine(border.WVal(), side)) return null;
                line.Width = global::OfficeIMO.OfficeLength.Points(line.Width.ToPoints() / 2D);
                return line;
            }

            // The thick line stands outside, and the gap and the thin line inside it are half as wide.
            double Space(string side, bool inner) {
                OfficeXmlNode border = borders.WChild(side);
                double space = border.WUInt32("space") ?? 0U;
                if (!HasNativeInnerPageBorderLine(border.WVal(), side)) return space;
                double thick = (border.WUInt32("sz") ?? 4U) / 8D;
                return fromText ? inner ? space : space + thick : inner ? space + thick * 1.5D : space;
            }
        }

        /// <summary>
        /// Whether a side has the medium gap border that Word offers for a page: a thick line outside a thin one. Word names it
        /// from the inside for the top and left sides, and from the outside for the others.
        /// </summary>
        private static bool HasNativeInnerPageBorderLine(string? style, string side) =>
            style == (side is "top" or "left" ? "thinThickMediumGap" : "thickThinMediumGap");

        private static PdfCore.PdfCellBorderSide? CreateNativePageBorderSide(OfficeXmlNode border, WordDocument document) {
            string? color = WordConverterNodes.ResolveBorderColorHex(border, document);
            // An art border stores its size in points, not eighths, and is drawn as a thin line in its place.
            if (IsNativeArtBorder(border.WVal())) return CreateNativeCellBorderSide("single", color, 8U);
            PdfCore.PdfCellBorderSide? side = CreateNativeCellBorderSide(border.WVal(), color, border.WUInt32("sz"));
            if (side == null) return null;
            side.DashPattern = GetNativePageBorderDashes(border.WVal());
            // The thin line of a page border is a frame of its own, so each frame draws one line.
            if (border.WVal() != "double") {
                side.Strokes = null;
                side.LineStyle = PdfCore.PdfCellBorderLineStyle.Standard;
            }
            return side;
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

        private static bool IsNativePageBorderApproximated(OfficeXmlNode borders) =>
            NativePageBorderSides.Select(side => (Name: side, Border: borders.WChild(side))).Any(side => side.Border is var border && HasNativeBorder(border.WVal()) &&
                (border.WVal() is not ("single" or "thick" or "double" or "dotted" or "dashed" or "dashSmallGap" or "dotDash" or "dotDotDash") &&
                 !HasNativeInnerPageBorderLine(border.WVal(), side.Name) ||
                 WordXml.ParseOnOff(border.WAttr("shadow")) == true || WordXml.ParseOnOff(border.WAttr("frame")) == true));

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
                    border.WVal(), border.WAttr("sz"), border.WAttr("space"), WordConverterNodes.ResolveBorderColorHex(border, section._document))));
        }
    }
}
