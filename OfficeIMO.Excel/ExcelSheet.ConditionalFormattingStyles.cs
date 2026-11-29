using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const string Excel2010DifferentialNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        private const int ConditionalStylesNamespace = OfficeXmlNamespaces.SpreadsheetML;

        private uint? CreateOrReuseStandardConditionalDifferentialFormat(ExcelConditionalFormattingInfo definition) {
            if (!HasProjectedConditionalFormattingStyle(definition) && !definition.DifferentialFormatId.HasValue) return null;
            return _excelDocument.EditWorkbookStyles(styles =>
                styles.EditDifferentialFormat(definition.DifferentialFormatId, candidate => ApplyProjectedConditionalFormattingStyle(candidate, definition)));
        }

        private static void ApplyOffice2010ConditionalDifferentialFormat(
            OfficeXmlNode rule,
            ExcelConditionalFormattingInfo definition) {
            OfficeXmlNode differential = rule.Child(Excel2010DifferentialNamespace, "dxf");
            if (!HasProjectedConditionalFormattingStyle(definition)) {
                if (differential.IsNone) return;
                RemoveProjectedStyleChildren(differential, removeBorder: true);
                if (!differential.FirstChild.Exists && differential.Attributes().Count == 0) differential.Remove();
                return;
            }

            if (differential.IsNone) {
                OfficeXmlNode created = rule.CreateElement(Excel2010DifferentialNamespace, "dxf", "x14");
                OfficeXmlNode extension = rule.Children().ToList().FirstOrDefault(child => child.LocalName == "extLst");
                differential = rule.InsertBefore(created, extension);
            }
            ApplyProjectedConditionalFormattingStyle(differential, definition);
        }

        private static void RemoveProjectedStyleChildren(OfficeXmlNode differential, bool removeBorder) {
            differential.Child(ConditionalStylesNamespace, "fill").Remove();
            differential.Child(ConditionalStylesNamespace, "font").Remove();
            if (removeBorder) differential.Child(ConditionalStylesNamespace, "border").Remove();
        }

        private static void ApplyProjectedConditionalFormattingStyle(
            OfficeXmlNode differential,
            ExcelConditionalFormattingInfo definition) {
            RemoveProjectedStyleChildren(differential, removeBorder: definition.DifferentialBorder == null);
            if (!string.IsNullOrWhiteSpace(definition.DifferentialFillColorArgb)) {
                var value = new ExcelStyleColor("rgb", NormalizeHexColor(definition.DifferentialFillColorArgb!));
                AddConditionalFill(differential, value);
            }

            if (HasProjectedConditionalFormattingFont(definition)) {
                OfficeXmlNode font = differential.CreateElement(ConditionalStylesNamespace, "font");
                if (definition.DifferentialFontBold is bool bold) AddConditionalStyleChild(font, "b").SetBooleanAttribute("val", bold);
                if (definition.DifferentialFontItalic is bool italic) AddConditionalStyleChild(font, "i").SetBooleanAttribute("val", italic);
                if (definition.DifferentialFontStrike is bool strike) AddConditionalStyleChild(font, "strike").SetBooleanAttribute("val", strike);
                if (definition.DifferentialFontUnderline is bool underline) AddConditionalStyleChild(font, "u").SetAttribute("val", underline ? "single" : "none");
                if (definition.DifferentialFontSize is { } size) AddConditionalStyleChild(font, "sz").SetDoubleAttribute("val", size.ToPoints());
                if (!string.IsNullOrWhiteSpace(definition.DifferentialFontColorArgb)) {
                    AddConditionalStyleChild(font, "color").SetAttribute("rgb", NormalizeHexColor(definition.DifferentialFontColorArgb!));
                }
                if (!string.IsNullOrWhiteSpace(definition.DifferentialFontName)) AddConditionalStyleChild(font, "name").SetAttribute("val", definition.DifferentialFontName);
                InsertDifferentialStyleChild(differential, font);
            }

            if (definition.DifferentialBorder is { } snapshot) {
                OfficeXmlNode border = differential.Child(ConditionalStylesNamespace, "border");
                if (border.IsNone) border = InsertDifferentialStyleChild(differential, differential.CreateElement(ConditionalStylesNamespace, "border"));
                SetDifferentialBorderSide(border, "left", snapshot.Left);
                SetDifferentialBorderSide(border, "right", snapshot.Right);
                SetDifferentialBorderSide(border, "top", snapshot.Top);
                SetDifferentialBorderSide(border, "bottom", snapshot.Bottom);
                SetDifferentialBorderSide(border, "diagonal", snapshot.Diagonal);
                border.SetBooleanAttribute("diagonalUp", snapshot.Diagonal != null && snapshot.DiagonalUp);
                border.SetBooleanAttribute("diagonalDown", snapshot.Diagonal != null && snapshot.DiagonalDown);
            }
        }

        private static readonly string[] DifferentialBorderOrder = { "start", "end", "left", "right", "top", "bottom", "diagonal", "vertical", "horizontal" };

        private static void SetDifferentialBorderSide(OfficeXmlNode border, string name, ExcelBorderSideInfo? snapshot) {
            OfficeXmlNode previous = border.Child(ConditionalStylesNamespace, name);
            if (snapshot == null || string.IsNullOrWhiteSpace(snapshot.Style)) {
                previous.Remove();
                return;
            }
            OfficeXmlNode side = border.CreateElement(ConditionalStylesNamespace, name);
            side.SetAttribute("style", NormalizeConditionalFormattingBorderStyle(snapshot.Style));
            if (!string.IsNullOrWhiteSpace(snapshot.ColorArgb)) AddConditionalStyleChild(side, "color").SetAttribute("rgb", NormalizeHexColor(snapshot.ColorArgb!));
            OfficeXmlNode reference = previous;
            if (reference.IsNone) {
                int rank = Array.IndexOf(DifferentialBorderOrder, name);
                reference = border.Children().ToList().FirstOrDefault(child => child.NamespaceId == ConditionalStylesNamespace
                    && Array.IndexOf(DifferentialBorderOrder, child.LocalName) > rank);
            }
            border.InsertBefore(side, reference);
            previous.Remove();
        }

        private static OfficeXmlNode AddConditionalStyleChild(OfficeXmlNode parent, string name) =>
            parent.Append(parent.CreateElement(ConditionalStylesNamespace, name));

        private static void AddConditionalFill(OfficeXmlNode differential, ExcelStyleColor value) {
            OfficeXmlNode fill = differential.CreateElement(ConditionalStylesNamespace, "fill");
            OfficeXmlNode pattern = AddConditionalStyleChild(fill, "patternFill");
            pattern.SetAttribute("patternType", "solid");
            AddConditionalStyleChild(pattern, "fgColor").SetAttribute(value.Attribute, value.Value);
            AddConditionalStyleChild(pattern, "bgColor").SetAttribute(value.Attribute, value.Value);
            InsertDifferentialStyleChild(differential, fill);
        }

        private static OfficeXmlNode InsertDifferentialStyleChild(OfficeXmlNode differential, OfficeXmlNode child) {
            bool insertsFont = child.LocalName == "font";
            OfficeXmlNode reference = default;
            foreach (OfficeXmlNode sibling in differential.Children()) {
                if (sibling.NamespaceId != ConditionalStylesNamespace) continue;
                if (sibling.LocalName is "border" or "alignment" or "protection" or "extLst"
                    || insertsFont && sibling.LocalName is "numFmt" or "fill") {
                    reference = sibling;
                    break;
                }
            }
            return differential.InsertBefore(child, reference);
        }

        private static bool HasProjectedConditionalFormattingStyle(ExcelConditionalFormattingInfo definition) =>
            !string.IsNullOrWhiteSpace(definition.DifferentialFillColorArgb) ||
            HasProjectedConditionalFormattingFont(definition) ||
            definition.DifferentialBorder != null;

        private static bool HasProjectedConditionalFormattingFont(ExcelConditionalFormattingInfo definition) =>
            !string.IsNullOrWhiteSpace(definition.DifferentialFontColorArgb) ||
            definition.DifferentialFontBold.HasValue ||
            definition.DifferentialFontItalic.HasValue ||
            definition.DifferentialFontStrike.HasValue ||
            definition.DifferentialFontUnderline.HasValue ||
            !string.IsNullOrWhiteSpace(definition.DifferentialFontName) ||
            definition.DifferentialFontSize.HasValue;
    }
}
