using System.Globalization;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>Adapts immutable shared theme tokens to native Word table styles.</summary>
    internal static partial class WordThemeDefaults {
        internal const string TableStyleId = "OfficeIMOModern";
        internal const double NativeBodyLineSpacing = 259D / 240D;
        // Native layout policy retained from the canonical Word table-style builder.
        private const double TableHorizontalPaddingRatio = 1.4D;
        private static string Hex(OfficeColor color, OfficeTheme theme) => color.Resolve(theme).ToRgbHex();
        // Word retains a light page for screen themes. Keep the dark header pair,
        // while page text and unpainted/striped body rows use a readable light-page pair.
        internal static OfficeColor PageText(OfficeTheme theme) => theme.IsDark ? theme.Palette.Background : theme.Palette.Text;
        internal static OfficeColor PageTextColor(OfficeColor color, OfficeTheme theme) =>
            theme.IsDark && color.Role == OfficeColorRole.Text ? PageText(theme) : color.Resolve(theme);
        internal static string HalfPoints(OfficeLength size) =>
            Math.Max(2, (int)Math.Round(size.ToPoints() * 2D, MidpointRounding.AwayFromZero)).ToString(CultureInfo.InvariantCulture);
        internal static string Twips(double points) =>
            ((int)Math.Round(points * 20D, MidpointRounding.AwayFromZero)).ToString(CultureInfo.InvariantCulture);
        internal static uint EighthPoints(double points) =>
            (uint)Math.Min(96, Math.Max(2, Math.Round(points * 8D, MidpointRounding.AwayFromZero)));

        internal static OfficeLength HeadingSize(int level, OfficeTheme theme) {
            OfficeThemeTypeScale scale = theme.TypeScale;
            return level switch {
                1 => scale.Heading1,
                2 => scale.Heading2,
                3 => scale.Heading3,
                4 => scale.Heading4,
                5 => scale.Heading5,
                _ => scale.Heading6
            };
        }

        private const int W = WordXml.W;

        internal static OfficeXmlNode Add(OfficeXmlNode parent, string name, string? value = null) {
            OfficeXmlNode child = parent.CreateElement(W, name);
            if (value != null) child.SetAttribute(W, "val", value);
            return parent.Append(child);
        }

        private static OfficeXmlNode Style(OfficeXmlNode context, string kind, string id, string name) {
            OfficeXmlNode style = context.CreateElement(W, "style");
            style.SetAttribute(W, "type", kind);
            style.SetAttribute(W, "styleId", id);
            Add(style, "name", name);
            return style;
        }

        internal static OfficeXmlNode AddThemeFonts(OfficeXmlNode run, bool major) {
            OfficeXmlNode fonts = Add(run, "rFonts");
            string role = major ? "major" : "minor";
            fonts.SetAttribute(W, "asciiTheme", role + "HAnsi");
            fonts.SetAttribute(W, "hAnsiTheme", role + "HAnsi");
            fonts.SetAttribute(W, "eastAsiaTheme", role + "EastAsia");
            fonts.SetAttribute(W, "cstheme", role + "Bidi");
            return fonts;
        }

        internal static void SetLiteralFonts(OfficeXmlNode fonts, string family) {
            fonts.SetAttribute(W, "ascii", family);
            fonts.SetAttribute(W, "hAnsi", family);
            fonts.SetAttribute(W, "eastAsia", family);
            fonts.SetAttribute(W, "cs", family);
        }

        private static void AddHeadingFonts(OfficeXmlNode run, OfficeTheme theme) =>
            AddThemeFonts(run, !string.Equals(theme.Fonts.Heading.Family, theme.Fonts.Body.Family, StringComparison.OrdinalIgnoreCase));

        internal static void AddSize(OfficeXmlNode run, string size) {
            Add(run, "sz", size);
            Add(run, "szCs", size);
        }

        private static void AddBold(OfficeXmlNode run, string? flag) {
            Add(run, "b", flag);
            Add(run, "bCs", flag);
        }

        private static OfficeXmlNode AddSpacing(OfficeXmlNode paragraph, string before, string after, string? line = null) {
            OfficeXmlNode spacing = Add(paragraph, "spacing");
            spacing.SetAttribute(W, "before", before);
            spacing.SetAttribute(W, "after", after);
            if (line != null) {
                spacing.SetAttribute(W, "line", line);
                spacing.SetAttribute(W, "lineRule", "auto");
            }
            return spacing;
        }

        /// <summary>Creates semantic Heading 1–9. Levels 7–9 use the level 6 visual scale.</summary>
        internal static OfficeXmlNode CreateHeading(OfficeXmlNode context, int level, OfficeTheme theme) {
            if (level is < 1 or > 9) throw new ArgumentOutOfRangeException(nameof(level));
            string levelText = level.ToString(CultureInfo.InvariantCulture);
            OfficeXmlNode style = Style(context, "paragraph", "Heading" + levelText, "heading " + levelText);
            Add(style, "basedOn", "Normal");
            Add(style, "next", "Normal");
            Add(style, "link", "Heading" + levelText + "Char");
            Add(style, "uiPriority", "9");
            Add(style, level == 1 ? "qFormat" : "unhideWhenUsed");
            OfficeXmlNode paragraph = Add(style, "pPr");
            Add(paragraph, "keepNext");
            Add(paragraph, "keepLines");
            OfficeThemeParagraphSpacing spacing = theme.TextStyle.GetHeadingSpacing(Math.Min(level, 6));
            AddSpacing(paragraph, Twips(spacing.Before.ToPoints()), Twips(spacing.After.ToPoints()));
            Add(paragraph, "outlineLvl", (level - 1).ToString(CultureInfo.InvariantCulture));

            OfficeXmlNode run = Add(style, "rPr");
            AddHeadingFonts(run, theme);
            AddBold(run, theme.TextStyle.HeadingBold ? null : "false");
            Add(run, "color", PageTextColor(theme.TextStyle.HeadingColor, theme).ToRgbHex());
            AddSize(run, HalfPoints(HeadingSize(level, theme)));
            return style;
        }

        /// <summary>Creates the linked character style with the same heading typography.</summary>
        internal static OfficeXmlNode CreateHeadingCharacter(OfficeXmlNode context, int level, OfficeTheme theme) {
            OfficeXmlNode heading = CreateHeading(context, level, theme);
            string id = heading.WAttr("styleId")!;
            OfficeXmlNode style = Style(context, "character", id + "Char", "Heading " + level.ToString(CultureInfo.InvariantCulture) + " Char");
            style.SetAttribute(W, "customStyle", "true");
            Add(style, "basedOn", "DefaultParagraphFont");
            Add(style, "link", id);
            Add(style, "uiPriority", "9");
            Add(style, "semiHidden");
            Add(style, "unhideWhenUsed");
            OfficeXmlNode run = heading.WChild("rPr");
            run.Remove();
            style.Append(run);
            return style;
        }

        internal static OfficeXmlNode CreateTitle(OfficeXmlNode context, OfficeTheme theme) {
            OfficeXmlNode style = Style(context, "paragraph", "Title", "Title");
            Add(style, "basedOn", "Normal");
            Add(style, "next", "Normal");
            Add(style, "uiPriority", "10");
            Add(style, "qFormat");
            OfficeXmlNode paragraph = Add(style, "pPr");
            Add(paragraph, "keepNext");
            OfficeThemeParagraphSpacing spacing = theme.TextStyle.TitleSpacing;
            AddSpacing(paragraph, Twips(spacing.Before.ToPoints()), Twips(spacing.After.ToPoints()), "240");
            Add(paragraph, "contextualSpacing");
            OfficeXmlNode run = Add(style, "rPr");
            AddHeadingFonts(run, theme);
            AddBold(run, theme.TextStyle.HeadingBold ? null : "false");
            Add(run, "color", PageTextColor(theme.TextStyle.TitleColor, theme).ToRgbHex());
            Add(run, "kern", "28");
            AddSize(run, HalfPoints(theme.TypeScale.Title));
            return style;
        }

        internal static OfficeXmlNode CreateSubtitle(OfficeXmlNode context, OfficeTheme theme) {
            OfficeXmlNode style = Style(context, "paragraph", "Subtitle", "Subtitle");
            Add(style, "basedOn", "Normal");
            Add(style, "next", "Normal");
            Add(style, "uiPriority", "11");
            Add(style, "qFormat");
            OfficeXmlNode paragraph = Add(style, "pPr");
            Add(paragraph, "keepNext");
            AddSpacing(paragraph, "0", Twips(theme.Spacing.ParagraphAfter.ToPoints() * 1.5D));
            OfficeXmlNode run = Add(style, "rPr");
            Add(run, "color", PageTextColor(theme.TextStyle.SubtitleColor, theme).ToRgbHex());
            AddSize(run, HalfPoints(theme.TypeScale.Heading3));
            return style;
        }

        /// <summary>Builds a fresh table definition for one document.</summary>
        internal static OfficeXmlNode CreateTableStyle(OfficeXmlNode context, OfficeTheme theme) {
            OfficeThemeTableStyle table = theme.TableStyle;
            string border = Hex(table.BorderColor, theme);
            uint borderSize = EighthPoints(table.BorderWidth.ToPoints());
            double padding = table.CellPadding.ToPoints();
            string vertical = Twips(padding);
            string horizontal = short.Parse(Twips(padding * TableHorizontalPaddingRatio), CultureInfo.InvariantCulture).ToString(CultureInfo.InvariantCulture);
            string bodySize = HalfPoints(OfficeLength.Points(Math.Max(1D, theme.TypeScale.Body.ToPoints() - 1D)));

            OfficeXmlNode style = Style(context, "table", TableStyleId, "OfficeIMO " + theme.Name);
            Add(style, "basedOn", "TableNormal");
            Add(style, "uiPriority", "40");
            AddSpacing(Add(style, "pPr"), "0", "0", "240");
            OfficeXmlNode run = Add(style, "rPr");
            SetLiteralFonts(Add(run, "rFonts"), theme.Fonts.Body.Family);
            Add(run, "color", Hex(PageText(theme), theme));
            AddSize(run, bodySize);

            OfficeXmlNode tablePr = Add(style, "tblPr");
            Add(tablePr, "tblStyleRowBandSize", "1");
            Add(tablePr, "tblStyleColBandSize", "1");
            OfficeXmlNode borders = Add(tablePr, "tblBorders");
            bool grid = table.BorderMode == OfficeThemeTableBorderMode.Grid;
            string borderKind = table.BorderMode == OfficeThemeTableBorderMode.None ? "nil" : "single";
            if (grid) {
                AddBorder(borders, "top", "single", border, borderSize);
                AddBorder(borders, "left", "single", border, borderSize);
            }
            AddBorder(borders, "bottom", borderKind, border, borderSize);
            if (grid) AddBorder(borders, "right", "single", border, borderSize);
            AddBorder(borders, "insideH", borderKind, border, borderSize);
            if (grid) AddBorder(borders, "insideV", "single", border, borderSize);
            OfficeXmlNode margins = Add(tablePr, "tblCellMar");
            AddMargin(margins, "top", vertical);
            AddMargin(margins, "left", horizontal);
            AddMargin(margins, "bottom", vertical);
            AddMargin(margins, "right", horizontal);

            OfficeXmlNode header = Add(style, "tblStylePr");
            header.SetAttribute(W, "type", "firstRow");
            Add(Add(header, "pPr"), "keepNext");
            OfficeXmlNode headerRun = Add(header, "rPr");
            AddBold(headerRun, table.HeaderBold ? "true" : "false");
            Add(headerRun, "color", Hex(table.HeaderText, theme));
            Add(Add(header, "trPr"), "tblHeader");
            OfficeXmlNode headerCell = Add(header, "tcPr");
            AddBorder(Add(headerCell, "tcBorders"), "bottom", table.HeaderRule.IsVisible ? "single" : "nil",
                Hex(table.HeaderRule.Color, theme), EighthPoints(table.HeaderRule.Width.ToPoints()));
            AddShading(headerCell, Hex(table.HeaderFill, theme), includeAutomaticForeground: true);
            if (table.Banding) {
                OfficeXmlNode band = Add(style, "tblStylePr");
                band.SetAttribute(W, "type", "band2Horz");
                AddShading(Add(band, "tcPr"), Hex(theme.IsDark ? OfficeTheme.Modern.TableStyle.BandFill : table.BandFill, theme),
                    includeAutomaticForeground: false);
            }
            return style;
        }

        private static void AddBorder(OfficeXmlNode borders, string edge, string kind, string color, uint size) {
            OfficeXmlNode border = Add(borders, edge, kind);
            border.SetAttribute(W, "color", color);
            border.SetAttribute(W, "sz", size.ToString(CultureInfo.InvariantCulture));
            border.SetAttribute(W, "space", "0");
        }

        private static void AddMargin(OfficeXmlNode margins, string edge, string width) {
            OfficeXmlNode margin = Add(margins, edge);
            margin.SetAttribute(W, "w", width);
            margin.SetAttribute(W, "type", "dxa");
        }

        private static void AddShading(OfficeXmlNode cell, string fill, bool includeAutomaticForeground) {
            OfficeXmlNode shading = Add(cell, "shd", "clear");
            if (includeAutomaticForeground) shading.SetAttribute(W, "color", "auto");
            shading.SetAttribute(W, "fill", fill);
        }
    }
}
