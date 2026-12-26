using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    /// <summary>Writes the Word styles a document uses as ODF styles, and formatting on top of them.</summary>
    private sealed class OdtStyleWriter {
        private static readonly XName Paragraph = OdfNamespaces.Style + "paragraph-properties", Text = OdfNamespaces.Style + "text-properties";
        private readonly WordDocument _source;
        private readonly OdtDocument _target;
        private readonly OfficeXmlNode _styles;
        private readonly Dictionary<string, StyleState> _written = new(StringComparer.Ordinal);
        private readonly Dictionary<string, XElement> _shared = new(StringComparer.Ordinal);
        private readonly HashSet<string> _names = new(StringComparer.Ordinal);

        internal OdtStyleWriter(WordDocument source, OdtDocument target) {
            _source = source;
            _target = target;
            _styles = WordRunFormatting.GetStylesRoot(source);
            OdfStyle defaults = target.Styles.GetOrCreateDefault(OdfStyleFamily.Paragraph);
            // What Word uses for text that neither a style nor the document defaults describe.
            defaults.FontFamily = "Times New Roman";
            SetFontSize(defaults, 10D, asian: true, complex: true);
            defaults.SetProperty(Paragraph, OdfNamespaces.Fo + "widows", "2");
            defaults.SetProperty(Paragraph, OdfNamespaces.Fo + "orphans", "2");
            var state = new ParagraphState();
            WriteParagraph(_styles.WChild("docDefaults").WChild("pPrDefault").WChild("pPr"), defaults, state);
            WriteTabs(defaults, state, new ParagraphState());
            defaults.SetProperty(Paragraph, OdfNamespaces.Style + "tab-stop-distance",
                OdfLength.Format(OfficeLength.Points(Number(source.GetSettingsRoot().WChild("defaultTabStop").WVal()) / 20D is double tab && tab > 0D ? tab : 36D)));
            WriteRun(_styles.WChild("docDefaults").WChild("rPrDefault").WChild("rPr"), defaults, language: true);
            Defaults = state;
        }

        private ParagraphState Defaults { get; }

        /// <summary>Paragraphs with a vertical line at a tab stop, which ODF does not have.</summary>
        internal int BarTabs { get; private set; }

        /// <summary>The ODF style of a Word paragraph style, written with the styles it is based on when it is first used.</summary>
        private StyleState? StyleFor(string? styleId) {
            OfficeXmlNode[] chain = WordRunFormatting.GetStyleChain(_styles, styleId, "paragraph").ToArray();
            if (chain.Length == 0) return null;
            if (_written.TryGetValue(chain[0].WAttr("styleId") ?? string.Empty, out StyleState? known)) return known;
            StyleState? parent = null;
            foreach (OfficeXmlNode style in Enumerable.Reverse(chain)) {
                string id = style.WAttr("styleId") ?? string.Empty;
                if (_written.TryGetValue(id, out known)) {
                    parent = known;
                    continue;
                }
                string display = DisplayName(style, id);
                string name = EncodeName(display);
                while (!_names.Add(name) || _target.Styles.Find(OdfStyleFamily.Paragraph, name) != null) name += "_";
                OdfStyle written = _target.Styles.CreateNamed(name, OdfStyleFamily.Paragraph, parent?.Name);
                if (name != display) written.Element.SetAttributeValue(OdfNamespaces.Style + "display-name", display);
                ParagraphState inherited = parent?.Paragraph ?? Defaults, state = inherited.Copy();
                WriteParagraph(style.WChild("pPr"), written, state);
                WriteTabs(written, state, inherited);
                WriteRun(style.WChild("rPr"), written, language: true);
                int level = WordBuiltInStyleNames.GetHeadingLevel(WordBuiltInStyleNames.IsBuiltInId(id) ? id : WordBuiltInStyleNames.GetId(style.WChild("name").WVal()));
                if (level > 0) written.Element.SetAttributeValue(OdfNamespaces.Style + "default-outline-level", level.ToString(CultureInfo.InvariantCulture));
                parent = new StyleState(name, state, style.WChild("pPr").WChild("ind").Exists || parent?.HasIndent == true);
                _written.Add(id, parent);
            }
            return parent;
        }

        private static string DisplayName(OfficeXmlNode style, string id) {
            string name = style.WChild("name").WVal() ?? id;
            // The names that ODF programs give their own default and heading styles.
            if (name.Equals("Normal", StringComparison.OrdinalIgnoreCase)) return "Standard";
            return name.StartsWith("heading ", StringComparison.Ordinal) ? "H" + name.Substring(1) : name;
        }

        private static string EncodeName(string display) {
            var name = new System.Text.StringBuilder(display.Length);
            foreach (char character in display) {
                bool plain = character is >= 'a' and <= 'z' or >= 'A' and <= 'Z' || name.Length > 0 && character is >= '0' and <= '9';
                if (plain) name.Append(character);
                else name.Append('_').Append(((int)character).ToString("x", CultureInfo.InvariantCulture)).Append('_');
            }
            return name.Length == 0 ? "Style" : name.ToString();
        }

        /// <summary>Gives a paragraph its style and everything that differs from it.</summary>
        internal void Write(WordParagraphInfo source, OdtParagraph target) {
            OfficeXmlNode direct = source.Source.WChild("pPr");
            StyleState? named = StyleFor(source.StyleId);
            if (named != null) target.StyleName = named.Name;
            bool inTable = source.Source.Ancestor(WordXml.W, "tbl").Exists;
            if (!inTable && source.NumberingLevel == null && source.Runs.Count > 0 && !direct.Elements().Any(child => child.LocalName is not ("pStyle" or "rPr"))) {
                CountBarTabs(named?.Paragraph ?? Defaults);
                return;
            }
            string part = _target.GetPartPath(target.Element);
            OdfStyle style = _target.Styles.CreateAutomaticIn(part, OdfStyleFamily.Paragraph, "ofP", named?.Name);
            ParagraphState inherited = named?.Paragraph ?? Defaults, state = inherited.Copy();
            OfficeXmlNode[] table = WordRunFormatting.EnumerateTableRunPropertySources(source.Source, _styles, "pPr").Reverse().ToArray();
            OfficeXmlNode[] tableText = WordRunFormatting.EnumerateTableRunPropertySources(source.Source, _styles).Reverse().ToArray();
            foreach (OfficeXmlNode properties in table) WriteParagraph(properties, style, state);
            foreach (OfficeXmlNode properties in tableText) WriteRun(properties, style);
            // The paragraph's own style comes before the table style, whose formatting is now closer to the text.
            if (table.Length + tableText.Length > 0) foreach (OfficeXmlNode definition in WordRunFormatting.GetStyleChain(_styles, source.StyleId, "paragraph").Reverse()) {
                if (table.Length > 0) WriteParagraph(definition.WChild("pPr"), style, state);
                if (tableText.Length > 0) WriteRun(definition.WChild("rPr"), style);
            }
            // The table style and the paragraph style turn these on and off together.
            if (tableText.Length > 0) foreach (string toggle in Toggles)
                if (tableText.Select(item => item.WChild(toggle).OnOff()).LastOrDefault(value => value.HasValue) is bool first &&
                    WordRunFormatting.GetStyleChain(_styles, source.StyleId, "paragraph").Select(item => item.WChild("rPr").WChild(toggle).OnOff()).FirstOrDefault(value => value.HasValue) is bool second)
                    SetToggle(style, toggle, first ^ second);
            if (source.NumberingLevel is { } level && (direct.WChild("numPr").Exists || named?.HasIndent != true)) {
                if (level.LeftIndentTwips is int left) SetIndent(style, state, "margin-left", left / 20D);
                if (level.HangingIndentTwips is int hanging) SetIndent(style, state, "text-indent", -hanging / 20D);
                else if (level.FirstLineIndentTwips is int first) SetIndent(style, state, "text-indent", first / 20D);
            }
            WriteParagraph(direct, style, state);
            WriteTabs(style, state, inherited);
            CountBarTabs(state);
            // An empty paragraph is as high as the text its mark would start.
            if (source.Runs.Count == 0) WriteRun(direct.WChild("rPr"), style);
            target.StyleName = Share(style, part) ?? named?.Name;
        }

        private void CountBarTabs(ParagraphState state) {
            if (state.Tabs.Values.Any(tab => tab.Kind == "bar")) BarTabs++;
        }

        /// <summary>
        /// The name of the earlier style that says the same as a new one, which is then removed, or else its own name.
        /// Null for a style that says nothing.
        /// </summary>
        private string? Share(OdfStyle style, string part) {
            if (!style.Element.HasElements) {
                style.Element.Remove();
                return null;
            }
            string text = Describe(style.Element), key = part + text;
            // A page break may have been added to the earlier style since.
            if (_shared.TryGetValue(key, out XElement? earlier) && Describe(earlier) == text) {
                style.Element.Remove();
                return (string?)earlier.Attribute(OdfNamespaces.Style + "name");
            }
            _shared[key] = style.Element;
            return style.Name;

            static string Describe(XElement element) => (string?)element.Attribute(OdfNamespaces.Style + "parent-style-name") + "|" +
                string.Concat(element.Elements().Select(child => child.ToString(SaveOptions.DisableFormatting)));
        }

        internal static bool HasFormatting(WordRunInfo source) => source.Source is { } run &&
            (WordRunFormatting.GetDirectRunProperties(run).Elements().Any(child => child.LocalName is not ("noProof" or "lang")) || !string.IsNullOrEmpty(run.CharacterStyleId));

        /// <summary>Writes the formatting that a run has in addition to its paragraph.</summary>
        internal void Write(WordRunInfo source, OdfStyle target) {
            if (source.Source is not { } run) return;
            OfficeXmlNode direct = WordRunFormatting.GetDirectRunProperties(run);
            string? characterStyle = run.CharacterStyleId;
            // Word leaves the look of links out of a table of contents.
            if (characterStyle == "Hyperlink" && WordRunFormatting.GetParagraphStyleId(run)?.StartsWith("TOC", StringComparison.Ordinal) == true) characterStyle = null;
            if (!string.IsNullOrEmpty(characterStyle)) {
                foreach (OfficeXmlNode style in WordRunFormatting.GetStyleChain(_styles, characterStyle, "character").Reverse()) WriteRun(style.WChild("rPr"), target);
                // Two styles that both ask for one of these cancel each other out.
                WordEffectiveFormatting effective = run.EffectiveFormatting;
                if (target.Bold == true && !effective.Bold) SetToggle(target, "b", false);
                if (target.Italic == true && !effective.Italic) SetToggle(target, "i", false);
                if (target.NativeLineThroughStyle is { } line && line != OdfTextDecorationStyle.None && !effective.Strikethrough) SetToggle(target, "strike", false);
                if (target.TextCase == OfficeTextCase.Uppercase && effective.Capitalization != OfficeCapitalization.AllCaps) SetToggle(target, "caps", false);
                if (target.SmallCaps == true && effective.Capitalization == OfficeCapitalization.None) SetToggle(target, "smallCaps", false);
            }
            WriteRun(direct, target);
        }

        private static readonly string[] Toggles = { "b", "i", "strike", "caps", "smallCaps" };

        private static void SetToggle(OdfStyle target, string name, bool on) {
            switch (name) {
                case "b":
                    target.Bold = on;
                    target.SetProperty(Text, OdfNamespaces.Style + "font-weight-asian", on ? "bold" : "normal");
                    break;
                case "i":
                    target.Italic = on;
                    target.SetProperty(Text, OdfNamespaces.Style + "font-style-asian", on ? "italic" : "normal");
                    break;
                case "strike":
                    target.NativeLineThroughStyle = on ? OdfTextDecorationStyle.Solid : OdfTextDecorationStyle.None;
                    target.NativeLineThroughType = on ? OdfTextDecorationType.Single : OdfTextDecorationType.None;
                    break;
                case "caps":
                    target.TextCase = on ? OfficeTextCase.Uppercase : OfficeTextCase.None;
                    break;
                default:
                    target.SetProperty(Text, OdfNamespaces.Fo + "font-variant", on ? "small-caps" : "normal");
                    break;
            }
        }

        private void WriteParagraph(OfficeXmlNode properties, OdfStyle target, ParagraphState state) {
            if (!properties.Exists) return;
            bool? rightToLeft = properties.WChild("bidi").OnOff();
            if (rightToLeft.HasValue) {
                state.RightToLeft = rightToLeft.Value;
                target.WritingMode = rightToLeft.Value ? "rl-tb" : "lr-tb";
            }
            // Word's left and right swap with the direction, so a new direction also turns the alignment that a style gave.
            string? justification = properties.WChild("jc").WVal() ?? (rightToLeft.HasValue ? state.Justification : null);
            state.Justification = justification ?? state.Justification;
            string? alignment = justification switch {
                null => null,
                "left" => state.RightToLeft ? "right" : "left",
                "right" => state.RightToLeft ? "left" : "right",
                "start" => "start",
                "end" => "end",
                "center" => "center",
                _ => "justify"
            };
            if (alignment != null) target.TextAlign = alignment;

            OfficeXmlNode indent = properties.WChild("ind");
            if (Twips(indent, "start", "left") is double start) SetIndent(target, state, "margin-left", start);
            if (Twips(indent, "end", "right") is double end) SetIndent(target, state, "margin-right", end);
            if (Twips(indent, "hanging") is double hanging) SetIndent(target, state, "text-indent", -hanging);
            else if (Twips(indent, "firstLine") is double first) SetIndent(target, state, "text-indent", first);

            OfficeXmlNode spacing = properties.WChild("spacing");
            // Automatic spacing is the 14 points Word uses for web pages.
            if (On(spacing.WAttr("beforeAutospacing"))) target.SpacingBefore = OfficeLength.Points(14D);
            else if (Twips(spacing, "before") is double before) target.SpacingBefore = OfficeLength.Points(before);
            if (On(spacing.WAttr("afterAutospacing"))) target.SpacingAfter = OfficeLength.Points(14D);
            else if (Twips(spacing, "after") is double after) target.SpacingAfter = OfficeLength.Points(after);
            if (Twips(spacing, "line") is double line && line > 0D) target.LineSpacing = spacing.WAttr("lineRule") switch {
                "exact" => OfficeLineSpacing.Exact(OfficeLength.Points(line)),
                "atLeast" => OfficeLineSpacing.AtLeast(OfficeLength.Points(line)),
                _ => OfficeLineSpacing.Multiple(line / 12D)
            };
            if (properties.WChild("contextualSpacing").OnOff() is bool contextual) Set("contextual-spacing", contextual ? "true" : "false", OdfNamespaces.Style);
            if (properties.WChild("keepNext").OnOff() is bool keepNext) Set("keep-with-next", keepNext ? "always" : "auto", OdfNamespaces.Fo);
            if (properties.WChild("keepLines").OnOff() is bool keepLines) Set("keep-together", keepLines ? "always" : "auto", OdfNamespaces.Fo);
            if (properties.WChild("widowControl").OnOff() is bool widows) {
                Set("widows", widows ? "2" : "0", OdfNamespaces.Fo);
                Set("orphans", widows ? "2" : "0", OdfNamespaces.Fo);
            }
            if (properties.WChild("pageBreakBefore").OnOff() is bool pageBreak) target.BreakBefore = pageBreak ? "page" : "auto";

            OfficeXmlNode shading = properties.WChild("shd");
            if (shading.Exists) Set("background-color", FillOf(shading), OdfNamespaces.Fo);
            OfficeXmlNode borders = properties.WChild("pBdr");
            foreach (string side in OdfBorder.Sides) {
                OfficeXmlNode border = borders.WChild(side);
                if (!border.Exists) continue;
                Set("border-" + side, OdfBorder.Format(ReadBorder(border, _source)), OdfNamespaces.Fo);
                if (Number(border.WAttr("space")) is double space) Set("padding-" + side, OdfLength.Format(OfficeLength.Points(space)), OdfNamespaces.Fo);
            }
            foreach (OfficeXmlNode tab in properties.WChild("tabs").WElements("tab")) {
                if (Number(tab.WAttr("pos")) is not double position) continue;
                if (tab.WVal() == "clear") state.Tabs.Remove(position);
                else state.Tabs[position] = (tab.WVal() ?? "left", tab.WAttr("leader"));
            }

            void Set(string name, string? value, XNamespace space) => target.SetProperty(Paragraph, space + name, value);
        }

        private static void SetIndent(OdfStyle target, ParagraphState state, string name, double points) {
            if (name == "margin-left") state.Left = points;
            target.SetProperty(Paragraph, OdfNamespaces.Fo + name, OdfLength.Format(OfficeLength.Points(points)));
        }

        /// <summary>
        /// ODF measures tab stops from the paragraph's indent and a style replaces all inherited ones, while Word measures
        /// them from the margin and adds them up.
        /// </summary>
        private void WriteTabs(OdfStyle target, ParagraphState state, ParagraphState inherited) {
            if (state.HasTabsOf(inherited)) return;
            var stops = new XElement(OdfNamespaces.Style + "tab-stops");
            foreach (KeyValuePair<double, (string Kind, string? Leader)> tab in state.Tabs) {
                if (tab.Value.Kind is "bar" or "num") continue;
                var stop = new XElement(OdfNamespaces.Style + "tab-stop", new XAttribute(OdfNamespaces.Style + "position",
                    OdfLength.Format(OfficeLength.Points(tab.Key / 20D - state.Left))!));
                string? kind = tab.Value.Kind switch { "center" => "center", "right" or "end" => "right", "decimal" => "char", _ => null };
                if (kind != null) stop.SetAttributeValue(OdfNamespaces.Style + "type", kind);
                if (kind == "char") stop.SetAttributeValue(OdfNamespaces.Style + "char", DecimalSeparator);
                (string Style, string Text)? leader = tab.Value.Leader switch {
                    "dot" => ("dotted", "."),
                    "middleDot" => ("dotted", "\u00B7"),
                    "hyphen" => ("dash", "-"),
                    "underscore" or "heavy" => ("solid", "_"),
                    _ => null
                };
                if (leader is { } line) {
                    stop.SetAttributeValue(OdfNamespaces.Style + "leader-style", line.Style);
                    stop.SetAttributeValue(OdfNamespaces.Style + "leader-text", line.Text);
                }
                stops.Add(stop);
            }
            XElement properties = target.GetProperties(Paragraph);
            properties.Elements(OdfNamespaces.Style + "tab-stops").Remove();
            properties.AddFirst(stops);
        }

        private string DecimalSeparator => _decimalSeparator ??= WordXml.WVal(_source.GetSettingsRoot().WChild("decimalSymbol")) is { Length: 1 } symbol ? symbol : ".";
        private string? _decimalSeparator;

        private void WriteRun(OfficeXmlNode properties, OdfStyle target, bool language = false) {
            if (!properties.Exists) return;
            if (properties.WChild("b").OnOff() is bool bold) SetScripts("font-weight", bold ? "bold" : "normal", complex: false);
            if (properties.WChild("i").OnOff() is bool italic) SetScripts("font-style", italic ? "italic" : "normal", complex: false);
            if (properties.WChild("bCs").OnOff() is bool complexBold) Set("font-weight-complex", complexBold ? "bold" : "normal", OdfNamespaces.Style);
            if (properties.WChild("iCs").OnOff() is bool complexItalic) Set("font-style-complex", complexItalic ? "italic" : "normal", OdfNamespaces.Style);
            OfficeXmlNode underline = properties.WChild("u");
            if (underline.WVal() is string line) {
                (target.NativeUnderlineStyle, target.NativeUnderlineType) = MapWordUnderline(line);
                // Both are stated each time because a style may have set them for another kind of underline.
                if (line != "none") Set("text-underline-width", line.IndexOf("heavy", StringComparison.OrdinalIgnoreCase) >= 0 || line == "thick" ? "bold" : "auto", OdfNamespaces.Style);
                if (line != "none") Set("text-underline-mode", line == "words" ? "skip-white-space" : "continuous", OdfNamespaces.Style);
                if (line != "none") Set("text-underline-color", underline.WAttr("color") is null or "auto" ? "font-color"
                    : OdfColor.TryParse(underline.WAttr("color"), out OdfColor ink) ? ink.ToString() : null, OdfNamespaces.Style);
            }
            bool? single = properties.WChild("strike").OnOff(), twice = properties.WChild("dstrike").OnOff();
            if (single.HasValue || twice.HasValue) {
                bool strike = single == true || twice == true;
                target.NativeLineThroughStyle = strike ? OdfTextDecorationStyle.Solid : OdfTextDecorationStyle.None;
                target.NativeLineThroughType = twice == true ? OdfTextDecorationType.Double : strike ? OdfTextDecorationType.Single : OdfTextDecorationType.None;
            }
            if (properties.WChild("caps").OnOff() is bool capitals) target.TextCase = capitals ? OfficeTextCase.Uppercase : OfficeTextCase.None;
            if (properties.WChild("smallCaps").OnOff() is bool smallCapitals) Set("font-variant", smallCapitals ? "small-caps" : "normal", OdfNamespaces.Fo);
            if (properties.WChild("vanish").OnOff() is bool hidden) Set("display", hidden ? "none" : "true", OdfNamespaces.Text);
            if (properties.WChild("outline").OnOff() is bool outline) Set("text-outline", outline ? "true" : "false", OdfNamespaces.Style);
            if (properties.WChild("shadow").OnOff() is bool shadow) Set("text-shadow", shadow ? "1pt 1pt" : "none", OdfNamespaces.Fo);
            if (properties.WChild("emboss").OnOff() is bool emboss) Set("font-relief", emboss ? "embossed" : "none", OdfNamespaces.Style);
            else if (properties.WChild("imprint").OnOff() is bool imprint) Set("font-relief", imprint ? "engraved" : "none", OdfNamespaces.Style);

            double? size = Number(properties.WChild("sz").WVal()) / 2D, complexSize = Number(properties.WChild("szCs").WVal()) / 2D;
            if (size > 0D) SetFontSize(target, size.Value, asian: true, complex: false);
            if (complexSize > 0D) Set("font-size-complex", OdfLength.Format(OfficeLength.Points(complexSize.Value)), OdfNamespaces.Style);
            OfficeXmlNode fonts = properties.WChild("rFonts");
            if (Font(fonts, "asciiTheme", "hAnsiTheme", "ascii", "hAnsi") is { } latin) target.FontFamily = latin;
            if (Font(fonts, "eastAsiaTheme", null, "eastAsia", null) is { } asian) Set("font-family-asian", OdfStyle.NormalizeFontFamily(asian), OdfNamespaces.Style);
            if (Font(fonts, "cstheme", null, "cs", null) is { } complexFont) Set("font-family-complex", OdfStyle.NormalizeFontFamily(complexFont), OdfNamespaces.Style);
            OfficeXmlNode color = properties.WChild("color");
            if (color.Exists) {
                bool known = OdfColor.TryParse(WordRunFormatting.ResolveColorHex(color, _source), out OdfColor value);
                if (known) target.Color = (OfficeColor)value;
                Set("use-window-font-color", known ? null : "true", OdfNamespaces.Style);
                if (!known) target.Color = null;
            }
            OfficeXmlNode shading = properties.WChild("shd");
            if (shading.Exists) Set("background-color", FillOf(shading), OdfNamespaces.Fo);
            if (properties.WChild("highlight").WVal() is string highlight)
                Set("background-color", TryMapWordHighlight(highlight, out OdfColor marker) ? marker.ToString() : "transparent", OdfNamespaces.Fo);
            string? position = properties.WChild("vertAlign").WVal();
            if (position != null) target.Baseline = position switch {
                "superscript" => OfficeTextBaseline.Superscript,
                "subscript" => OfficeTextBaseline.Subscript,
                _ => OfficeTextBaseline.Normal
            };
            if (Number(properties.WChild("spacing").WVal()) is double tracking) Set("letter-spacing", OdfLength.Format(OfficeLength.Points(tracking / 20D)), OdfNamespaces.Fo);
            if (Number(properties.WChild("w").WVal()) is double scale && scale > 0D) Set("text-scale", scale.ToString(CultureInfo.InvariantCulture) + "%", OdfNamespaces.Style);
            if (language && properties.WChild("lang").WVal() is { } tag && tag.Split('-') is { Length: >= 2 } parts && parts[0].Length is 2 or 3 && parts[parts.Length - 1].Length == 2) {
                Set("language", parts[0], OdfNamespaces.Fo);
                Set("country", parts[parts.Length - 1], OdfNamespaces.Fo);
            }

            void Set(string name, string? value, XNamespace space) => target.SetProperty(Text, space + name, value);
            void SetScripts(string name, string value, bool complex) {
                Set(name, value, OdfNamespaces.Fo);
                Set(name + "-asian", value, OdfNamespaces.Style);
                if (complex) Set(name + "-complex", value, OdfNamespaces.Style);
            }
        }

        private static void SetFontSize(OdfStyle target, double points, bool asian, bool complex) {
            OfficeLength size = OfficeLength.Points(points);
            target.FontSize = size;
            if (asian) target.SetProperty(Text, OdfNamespaces.Style + "font-size-asian", OdfLength.Format(size));
            if (complex) target.SetProperty(Text, OdfNamespaces.Style + "font-size-complex", OdfLength.Format(size));
        }

        private string? Font(OfficeXmlNode fonts, string theme, string? otherTheme, string name, string? otherName) {
            if (!fonts.Exists) return null;
            string? role = fonts.WAttr(theme) ?? (otherTheme == null ? null : fonts.WAttr(otherTheme));
            string? stated = fonts.WAttr(name) ?? (otherName == null ? null : fonts.WAttr(otherName));
            if (role == null || otherTheme == null) return stated;
            return _source.Theme.GetFont(role.StartsWith("major", StringComparison.Ordinal) ? WordThemeFont.Major : WordThemeFont.Minor) ?? stated;
        }

        /// <summary>The color of a shading, or transparent when it has none.</summary>
        internal string FillOf(OfficeXmlNode shading) =>
            OdfColor.TryParse(WordRunFormatting.ResolveShadingFillColorHex(shading, _source), out OdfColor fill) ? fill.ToString() : "transparent";

        private static bool On(string? value) => value is "1" or "true" or "on";
        private static double? Number(string? value) =>
            double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) && Math.Abs(number) < 1_000_000D ? number : null;
        private static double? Twips(OfficeXmlNode node, string name, string? other = null) =>
            Number(node.WAttr(name) ?? (other == null ? null : node.WAttr(other))) / 20D;

        private sealed record StyleState(string Name, ParagraphState Paragraph, bool HasIndent);

        /// <summary>What a style passes on that ODF counts differently than Word.</summary>
        private sealed class ParagraphState {
            internal SortedDictionary<double, (string Kind, string? Leader)> Tabs { get; private set; } = new();
            internal double Left { get; set; }
            internal bool RightToLeft { get; set; }
            internal string? Justification { get; set; }

            internal ParagraphState Copy() => new() { Tabs = new SortedDictionary<double, (string Kind, string? Leader)>(Tabs), Left = Left, RightToLeft = RightToLeft, Justification = Justification };
            internal bool HasTabsOf(ParagraphState other) => Tabs.Count == other.Tabs.Count && (Tabs.Count == 0 || Left == other.Left && Tabs.SequenceEqual(other.Tabs));
        }
    }

    /// <summary>Reads a Word border as a line with a width.</summary>
    private static OfficeBorderSide? ReadBorder(OfficeXmlNode border, WordDocument document) {
        string? kind = border.WVal();
        if (kind == null) return null;
        if (kind is "nil" or "none") return new OfficeBorderSide(OfficeColor.Transparent, OfficeLength.Zero);
        OfficeColor color = OdfColor.TryParse(WordRunFormatting.ResolveBorderColorHex(border, document), out OdfColor known) ? (OfficeColor)known : OfficeColor.Black;
        double width = double.TryParse(border.WAttr("sz"), NumberStyles.Float, CultureInfo.InvariantCulture, out double eighths) && eighths > 0D ? Math.Min(eighths, 96D) / 8D : 0.5D;
        OfficeLength size = OfficeLength.Points(width);
        return kind switch {
            "dotted" => new OfficeBorderSide(color, size, OfficeStrokeDashStyle.Dot),
            "double" or "triple" or "doubleWave" => new OfficeBorderSide(color, size, OfficeStrokeDashStyle.Solid, OfficeBorderLineKind.Double, OfficeLength.Points(2D * width)),
            _ when kind.IndexOf("dash", StringComparison.OrdinalIgnoreCase) >= 0 => new OfficeBorderSide(color, size, OfficeStrokeDashStyle.Dash),
            _ => new OfficeBorderSide(color, size, OfficeStrokeDashStyle.Solid)
        };
    }

    private static (OdfTextDecorationStyle? Style, OdfTextDecorationType? Type) MapWordUnderline(string style) => style switch {
        "none" => (OdfTextDecorationStyle.None, OdfTextDecorationType.None),
        "double" => (OdfTextDecorationStyle.Solid, OdfTextDecorationType.Double),
        "wavyDouble" => (OdfTextDecorationStyle.Wave, OdfTextDecorationType.Double),
        "dotted" or "dottedHeavy" => (OdfTextDecorationStyle.Dotted, OdfTextDecorationType.Single),
        "dash" or "dashedHeavy" => (OdfTextDecorationStyle.Dash, OdfTextDecorationType.Single),
        "dashLong" or "dashLongHeavy" => (OdfTextDecorationStyle.LongDash, OdfTextDecorationType.Single),
        "dotDash" or "dashDotHeavy" => (OdfTextDecorationStyle.DotDash, OdfTextDecorationType.Single),
        "dotDotDash" or "dashDotDotHeavy" => (OdfTextDecorationStyle.DotDotDash, OdfTextDecorationType.Single),
        "wave" or "wavyHeavy" => (OdfTextDecorationStyle.Wave, OdfTextDecorationType.Single),
        _ => (OdfTextDecorationStyle.Solid, OdfTextDecorationType.Single)
    };
}
