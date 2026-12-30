using System.Text;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    // Represents an Excel document and provides methods for creating,
    // loading and saving spreadsheets.
    public partial class ExcelDocument {
        private static readonly XNamespace DrawingNamespace = "http://schemas.openxmlformats.org/drawingml/2006/main";

        /// <summary>
        /// Ensures the workbook contains the shared default theme and stylesheet parts.
        /// </summary>
        public ExcelDocument EnsureWorkbookTheme() {
            if (TryEnsureDeferredWorkbookThemeAndStyles()) return this;
            if (EnsureWorkbookThemeAndStyles()) {
                MarkPackageDirty();
            }

            return this;
        }

        /// <summary>
        /// Replaces the workbook theme with the shared default theme.
        /// </summary>
        public ExcelDocument ResetWorkbookTheme(string? name = null) {
            string xml = Encoding.UTF8.GetString(DefaultThemeBytes.Value);
            if (!string.IsNullOrWhiteSpace(name)) {
                xml = RenameThemeXml(xml, name!);
            }

            SetWorkbookThemeXml(xml);
            _creationTheme = OfficeTheme.Default;
            return this;
        }

        /// <summary>
        /// Replaces or creates the workbook theme part with caller-supplied DrawingML theme XML.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelDocument SetWorkbookThemeXml(string themeXml) {
            ArgumentException.ThrowIfNullOrWhiteSpace(themeXml);

            XDocument.Parse(themeXml);
            if (TrySetDeferredWorkbookThemeXml(themeXml)) {
                _creationTheme = null;
                return this;
            }

            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            ExcelPartRef theme = workbook.Theme;
            if (theme.IsNone) theme = workbook.AddNewPart(ExcelPartKind.Theme);
            byte[] bytes = Encoding.UTF8.GetBytes(themeXml);
            MarkPackageDirty();
            theme.Feed(bytes);
            if (ClearDefaultThemeVersion(workbook.Root)) workbook.SaveRoot();
            _creationTheme = null;

            EnsureWorkbookThemeAndStyles();
            return this;
        }

        /// <summary>
        /// Removes the version of a built-in Office theme. Excel shows that theme instead of the one in the workbook as long
        /// as the workbook states a version.
        /// </summary>
        private static bool ClearDefaultThemeVersion(OfficeXmlNode workbook) {
            OfficeXmlNode properties = workbook.Child(OfficeXmlNamespaces.SpreadsheetML, "workbookPr");
            if (properties.Attribute("defaultThemeVersion") == null) return false;
            properties.SetAttribute("defaultThemeVersion", null);
            return true;
        }

        /// <summary>
        /// Sets the workbook theme name while preserving the rest of the theme XML.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelDocument SetWorkbookThemeName(string name) {
            ArgumentException.ThrowIfNullOrWhiteSpace(name);

            string xml = GetWorkbookThemeXml() ?? Encoding.UTF8.GetString(DefaultThemeBytes.Value);
            OfficeTheme? palette = _creationTheme;
            SetWorkbookThemeXml(RenameThemeXml(xml, name));
            _creationTheme = palette;
            return this;
        }

        /// <summary>
        /// Gets workbook theme metadata and optionally includes the raw theme XML.
        /// </summary>
        public ExcelWorkbookThemeInfo GetWorkbookTheme(bool includeXml = false) {
            string? xml = GetWorkbookThemeXml();
            if (xml == null) {
                return new ExcelWorkbookThemeInfo(false, null, null);
            }

            return new ExcelWorkbookThemeInfo(true, TryGetThemeName(xml), includeXml ? xml : null);
        }

        /// <summary>
        /// Gets the raw workbook theme XML when a theme part exists.
        /// </summary>
        public string? GetWorkbookThemeXml() {
            if (TryReadDeferredThemeXml(out string? ownedTheme)) return ownedTheme;
            ExcelPartRef theme = ExcelPartRef.Workbook(this).Theme;
            if (theme.IsNone) return null;

            using Stream stream = theme.OpenRead();
            using var reader = new StreamReader(stream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
            return reader.ReadToEnd();
        }

        /// <summary>
        /// Applies the Office 2007 theme that a legacy workbook refers to by version alone, so its theme colors and fonts
        /// resolve as in Excel.
        /// </summary>
        internal void ApplyOffice2007Theme() {
            XDocument document = XDocument.Parse(Encoding.UTF8.GetString(DefaultThemeBytes.Value));
            XElement elements = document.Root!.Element(DrawingNamespace + "themeElements")!;
            var colors = new (string Slot, string Rgb)[] {
                ("dk1", "000000"), ("lt1", "FFFFFF"), ("dk2", "1F497D"), ("lt2", "EEECE1"),
                ("accent1", "4F81BD"), ("accent2", "C0504D"), ("accent3", "9BBB59"), ("accent4", "8064A2"),
                ("accent5", "4BACC6"), ("accent6", "F79646"), ("hlink", "0000FF"), ("folHlink", "800080")
            };
            foreach ((string slot, string rgb) in colors) {
                elements.Element(DrawingNamespace + "clrScheme")!.Element(DrawingNamespace + slot)!
                    .ReplaceNodes(new XElement(DrawingNamespace + "srgbClr", new XAttribute("val", rgb)));
            }
            XElement fonts = elements.Element(DrawingNamespace + "fontScheme")!;
            fonts.Element(DrawingNamespace + "majorFont")!.Element(DrawingNamespace + "latin")!.SetAttributeValue("typeface", "Cambria");
            fonts.Element(DrawingNamespace + "minorFont")!.Element(DrawingNamespace + "latin")!.SetAttributeValue("typeface", "Calibri");
            SetWorkbookThemeXml(document.ToString(SaveOptions.DisableFormatting));
        }

        private static string RenameThemeXml(string themeXml, string name) {
            XDocument document = XDocument.Parse(themeXml);
            XElement root = document.Root ?? throw new InvalidOperationException("Theme XML did not contain a root element.");
            if (root.Name != DrawingNamespace + "theme") {
                throw new InvalidOperationException("Theme XML root must be a DrawingML theme element.");
            }

            root.SetAttributeValue("name", name);
            return document.ToString(SaveOptions.DisableFormatting);
        }

        private static string? TryGetThemeName(string themeXml) {
            try {
                XDocument document = XDocument.Parse(themeXml);
                return document.Root?.Attribute("name")?.Value;
            } catch {
                return null;
            }
        }
    }
}
