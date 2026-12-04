using System.Text;
using System.Xml.Linq;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        // The model's default stylesheet; font zero, the Normal font, takes the creation theme's body size and family.
        private const string StylesXmlDeclaration = "<?xml version=\"1.0\" encoding=\"utf-8\"?>";
        private const string CreatedStylesXmlStart = "<x:styleSheet xmlns:x=\"" + SpreadsheetMainNamespace + "\">"
            + "<x:fonts count=\"1\"><x:font><x:sz val=\"";
        private const string CreatedStylesXmlEnd = "\" /></x:font></x:fonts>"
            + "<x:fills count=\"2\"><x:fill><x:patternFill patternType=\"none\" /></x:fill><x:fill><x:patternFill patternType=\"gray125\" /></x:fill></x:fills>"
            + "<x:borders count=\"1\"><x:border /></x:borders>"
            + "<x:cellStyleXfs count=\"1\"><x:xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" /></x:cellStyleXfs>"
            + "<x:cellXfs count=\"1\"><x:xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" /></x:cellXfs>"
            + "<x:cellStyles count=\"1\"><x:cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\" /></x:cellStyles>"
            + "<x:dxfs count=\"0\" /><x:tableStyles count=\"0\" defaultTableStyle=\"TableStyleMedium2\" defaultPivotStyle=\"PivotStyleLight16\" /></x:styleSheet>";

        internal static string CreatedStylesXml(OfficeTheme? theme) => StylesXmlDeclaration + CreateDefaultStylesMarkup(theme);

        private static string CreateDefaultStylesMarkup(OfficeTheme? theme) {
            OfficeTheme source = theme ?? OfficeTheme.Default;
            return CreatedStylesXmlStart
                + source.TypeScale.Body.ToPoints().ToString("R", System.Globalization.CultureInfo.InvariantCulture)
                + "\" /><x:name val=\"" + ExcelPartEdits.Escape(source.Fonts.Body.Family) + CreatedStylesXmlEnd;
        }

        /// <summary>Retains the Office effect and script-font schemes while applying the shared visual identity.</summary>
        private static byte[] CreateDefaultThemeBytes() {
            OfficeTheme theme = OfficeTheme.Default;
            XDocument document = XDocument.Parse(Encoding.UTF8.GetString(
                LoadEmbeddedResource("OfficeIMO.Excel.Resources.theme1.xml")));
            XNamespace ns = DrawingNamespace;
            XElement root = document.Root!;
            XElement elements = root.Element(ns + "themeElements")!;
            XElement colors = elements.Element(ns + "clrScheme")!;
            root.SetAttributeValue("name", "OfficeIMO " + theme.Name);
            colors.SetAttributeValue("name", theme.Name);
            void SetColor(string slot, OfficeColor value) => colors.Element(ns + slot)!.ReplaceNodes(
                new XElement(ns + "srgbClr", new XAttribute("val", value.Resolve(theme).ToRgbHex())));
            SetColor("dk1", theme.Palette.Text);
            SetColor("lt1", OfficeColor.White);
            SetColor("dk2", theme.Palette.TextMuted);
            SetColor("lt2", theme.Surfaces.Surface);
            SetColor("accent1", theme.Palette.Accent1);
            SetColor("accent2", theme.Palette.Accent2);
            SetColor("accent3", theme.Palette.Accent3);
            SetColor("accent4", theme.Palette.Accent4);
            SetColor("accent5", theme.Palette.Accent5);
            SetColor("accent6", theme.Palette.Accent6);
            SetColor("hlink", theme.TextStyle.LinkColor);
            SetColor("folHlink", theme.Palette.Accent4);
            XElement fonts = elements.Element(ns + "fontScheme")!;
            fonts.SetAttributeValue("name", theme.Name);
            fonts.Element(ns + "majorFont")!.Element(ns + "latin")!.SetAttributeValue("typeface", theme.Fonts.Heading.Family);
            fonts.Element(ns + "minorFont")!.Element(ns + "latin")!.SetAttributeValue("typeface", theme.Fonts.Body.Family);
            return Encoding.UTF8.GetBytes(document.ToString(SaveOptions.DisableFormatting));
        }
    }
}
