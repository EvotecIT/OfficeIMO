using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        private static readonly string[] NativePageBorderSides = { "top", "left", "bottom", "right" };

        /// <summary>Draws a section's page borders with the distances, sides and pages Word stores for them.</summary>
        private static void ConfigureNativePageBorders(PdfCore.PdfPageBuilder page, WordSection section) {
            OfficeXmlNode borders = section.Node().WChild("pgBorders");
            if (!HasNativePageBorders(borders)) return;
            bool fromText = borders.WAttr("offsetFrom") != "page";
            OfficeXmlNode settings = section._document.SettingsNode();
            page.PageBorder(new PdfCore.PdfPageBorder {
                Frame = new PdfCore.PdfPageBorderFrame {
                    Top = CreateNativePageBorderSide(borders.WChild("top"), section._document),
                    Right = CreateNativePageBorderSide(borders.WChild("right"), section._document),
                    Bottom = CreateNativePageBorderSide(borders.WChild("bottom"), section._document),
                    Left = CreateNativePageBorderSide(borders.WChild("left"), section._document),
                    Space = (Space("top"), Space("right"), Space("bottom"), Space("left")),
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

            double Space(string side) => borders.WChild(side).WUInt32("space") ?? 0U;
        }

        private static PdfCore.PdfCellBorderSide? CreateNativePageBorderSide(OfficeXmlNode border, WordDocument document) {
            string? color = WordConverterNodes.ResolveBorderColorHex(border, document);
            // An art border stores its size in points, not eighths, and is drawn as a thin line in its place.
            if (IsNativeArtBorder(border.WVal())) return CreateNativeCellBorderSide("single", color, 8U);
            PdfCore.PdfCellBorderSide? side = CreateNativeCellBorderSide(border.WVal(), color, border.WUInt32("sz"));
            if (side != null) side.DashPattern = GetNativePageBorderDashes(border.WVal());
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
            NativePageBorderSides.Select(side => borders.WChild(side)).Any(border => HasNativeBorder(border.WVal()) &&
                (border.WVal() is not ("single" or "thick" or "double" or "dotted" or "dashed" or "dashSmallGap" or "dotDash" or "dotDotDash") ||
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
            OfficeXmlNode borders = section.Node().WChild("pgBorders");
            return !HasNativePageBorders(borders) ? string.Empty : borders.WAttr("offsetFrom") + "|" + borders.WAttr("display") + "|" +
                string.Join("|", NativePageBorderSides.Select(side => borders.WChild(side)).Select(border => string.Join(",",
                    border.WVal(), border.WAttr("sz"), border.WAttr("space"), WordConverterNodes.ResolveBorderColorHex(border, section._document))));
        }
    }
}
