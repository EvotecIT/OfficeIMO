using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using System.Text;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal sealed partial class LegacyXlsFontTable {
        private const int FontNamespace = OfficeXmlNamespaces.SpreadsheetML;
        private const ushort AutomaticColorIndex = 0x7fff;
        private const string DefaultFontName = "Calibri";
        private const double DefaultFontSize = 11d;

        private readonly Dictionary<FontKey, ushort> _indexes = new();
        private readonly Dictionary<FontKey, ushort> _richTextIndexes = new();
        private readonly List<FontKey> _entries = new();
        private readonly Dictionary<string, ushort> _customColorIndexes = new(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<int> _reservedPaletteSlots = new();
        private readonly LegacyXlsThemeColorResolver? _themeColors;
        private List<string>? _paletteColors;
        private bool _ownsPalette;
        private string?[] _indexedColors = [];
        private OfficeXmlNode _stylesheet;
        private readonly Dictionary<uint, ushort> _cellFontIndexes = new();

        private LegacyXlsFontTable() { }

        private LegacyXlsFontTable(LegacyXlsThemeColorResolver themeColors) =>
            _themeColors = themeColors ?? throw new ArgumentNullException(nameof(themeColors));

        /// <summary>The formats that conditional formatting rules refer to by position.</summary>
        internal IReadOnlyList<OfficeXmlNode> DifferentialFormats { get; private init; } = Array.Empty<OfficeXmlNode>();

        internal IReadOnlyList<byte[]> FontRecords => _entries.Select(BuildFontPayload).ToArray();

        internal byte[]? PaletteRecord => _paletteColors == null ? null : BuildPalettePayload(_paletteColors);

        internal static LegacyXlsFontTable Create(ExcelDocument document) {
            OfficeXmlNode stylesheet = ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(document));
            var table = new LegacyXlsFontTable(LegacyXlsThemeColorResolver.Create(document)) {
                _ownsPalette = true,
                _stylesheet = stylesheet,
                _indexedColors = ExcelStylesheet.StyleChildren(ExcelStylesheet.IndexedPalette(stylesheet), "rgbColor")
                    .Select(color => NormalizeArgb(color.Attribute("rgb") ?? string.Empty)).ToArray(),
                DifferentialFormats = ExcelStylesheet.StyleChildren(ExcelStylesheet.StyleCollection(stylesheet, "dxfs"), "dxf").ToArray()
            };
            OfficeXmlNode font = ExcelStylesheet.StyleChildren(ExcelStylesheet.StyleCollection(stylesheet, "fonts"), "font").FirstOrDefault();
            table.TryGetFontIndex(font, out _, out _);
            table.AddRequiredDefaultFonts();
            return table;
        }

        /// <summary>
        /// The font of a run. A run without properties has the font of its cell, and one without a typeface or size takes
        /// those from it.
        /// </summary>
        internal bool TryGetRichTextFontIndex(OfficeXmlNode properties, out ushort fontIndex, out string? reason, ushort? cellFont = null) =>
            TryGetFontIndex(properties, richText: true, out fontIndex, out reason, cellFont);

        /// <summary>The font of a cell style, which text without its own run formatting is shown in.</summary>
        internal ushort GetCellFontIndex(uint? styleIndex) {
            uint style = styleIndex ?? 0U;
            if (_cellFontIndexes.TryGetValue(style, out ushort known)) return known;
            OfficeXmlNode Item(string collection, string element, uint? index) => index is uint position && position < int.MaxValue
                ? ExcelStylesheet.StyleChildren(ExcelStylesheet.StyleCollection(_stylesheet, collection), element).Skip((int)position).FirstOrDefault()
                : default;
            OfficeXmlNode format = Item("cellXfs", "xf", style);
            uint? font = format.UInt32Attribute("fontId")
                ?? Item("cellStyleXfs", "xf", format.UInt32Attribute("xfId")).UInt32Attribute("fontId");
            // The same font as the cell format has, also when its color is the closest one of a full palette.
            if (!TryGetCellFormatFontIndex(Item("fonts", "font", font), keepColor: false, out ushort index, out _)) index = 0;
            _cellFontIndexes.Add(style, index);
            return index;
        }

        internal bool TryGetFontIndex(OfficeXmlNode font, out ushort fontIndex, out string? reason) =>
            TryGetFontIndex(font, richText: false, out fontIndex, out reason);

        /// <summary>Keeps the exact colors of cell formats when the palette is full; null when they must have a palette color.</summary>
        internal LegacyXlsExtendedColors? ExtendedColors { get; private init; }

        /// <summary>The font of a cell format, whose color can be kept in the format's XFExt record.</summary>
        internal bool TryGetCellFormatFontIndex(OfficeXmlNode font, out ushort fontIndex, out string? reason) =>
            TryGetCellFormatFontIndex(font, keepColor: true, out fontIndex, out reason);

        private bool TryGetCellFormatFontIndex(OfficeXmlNode font, bool keepColor, out ushort fontIndex, out string? reason) {
            if (ExtendedColors == null) return TryGetFontIndex(font, out fontIndex, out reason);
            int count = ExtendedColors.Count;
            bool found = false;
            ExtendedColors.Property = 0x000d;
            try {
                return found = TryGetFontIndex(font, out fontIndex, out reason);
            } finally {
                ExtendedColors.Property = null;
                if (!found || !keepColor) ExtendedColors.RemoveFrom(count);
            }
        }

        /// <summary>A color of a cell format, which can be kept as <paramref name="property"/> of the format's XFExt record.</summary>
        internal bool TryGetCellFormatColorIndex(OfficeXmlNode color, ushort property, string context, string subject, out ushort colorIndex, out string? reason) {
            if (ExtendedColors != null) ExtendedColors.Property = property;
            try {
                return TryGetColorIndex(color, context, subject, out colorIndex, out reason);
            } finally {
                if (ExtendedColors != null) ExtendedColors.Property = null;
            }
        }

        private bool TryGetFontIndex(OfficeXmlNode font, bool richText, out ushort fontIndex, out string? reason, ushort? cellFont = null) {
            reason = null;
            fontIndex = cellFont ?? 0;
            if (font.IsNone) {
                return true;
            }

            string context = richText ? "rich-text" : "cell";
            if (!SupportsFontPropertyMetadata(font, richText, context, out reason)) {
                return false;
            }

            if (!font.FirstChild.Exists && !font.HasAttributes) {
                return true;
            }

            // External font indexes skip number 4.
            FontKey? inherited = richText && cellFont is ushort index ? _entries[index < 4 ? index : index - 1] : null;
            string? ownName = ExcelStylesheet.StyleCollection(font, richText ? "rFont" : "name").Attribute("val");
            string fontName = ownName ?? inherited?.Name ?? DefaultFontName;
            if (string.IsNullOrWhiteSpace(fontName)) {
                fontName = DefaultFontName;
            }

            fontName = _themeColors?.ResolveFontName(fontName, ExcelStylesheet.StyleCollection(font, "scheme").Attribute("val")) ?? fontName;
            if (fontName.Length > byte.MaxValue) {
                reason = richText ? "rich-text comment font names longer than 255 characters" : "cell font names longer than 255 characters";
                return false;
            }

            OfficeXmlNode size = ExcelStylesheet.StyleCollection(font, "sz");
            double? parsedSize = size.DoubleAttribute("val");
            if (size.Exists && (!parsedSize.HasValue || double.IsNaN(parsedSize.Value))) {
                reason = $"{context} font sizes that are not numbers";
                return false;
            }

            double fontSize = parsedSize ?? inherited?.SizeTwips / 20D ?? DefaultFontSize;
            if (fontSize <= 0 || fontSize * 20d > ushort.MaxValue) {
                reason = richText ? "rich-text comment font sizes outside BIFF8 limits" : "cell font sizes outside BIFF8 limits";
                return false;
            }

            if (!TryGetColorIndex(ExcelStylesheet.StyleCollection(font, "color"), richText ? "rich-text comment" : "cell", "font colors", out ushort colorIndex, out reason)) {
                return false;
            }

            if (!TryGetFontByteProperty(font, context, "family", "font family", ownName == null ? inherited?.Family ?? 0 : (byte)0, out byte family, out reason)
                || !TryGetFontByteProperty(font, context, "charset", "font character set", ownName == null ? inherited?.CharacterSet ?? 1 : (byte)1, out byte characterSet, out reason)
                || !TryGetUnderlineStyle(ExcelStylesheet.StyleCollection(font, "u"), context, out byte underlineStyle, out reason)
                || !TryGetFontEscapement(ExcelStylesheet.StyleCollection(font, "vertAlign"), context, out LegacyXlsFontEscapement escapement, out reason)) {
                return false;
            }

            var key = new FontKey(
                fontName.Trim(),
                ToTwips(fontSize),
                colorIndex,
                IsFontFlagEnabled(ExcelStylesheet.StyleCollection(font, "b")),
                IsFontFlagEnabled(ExcelStylesheet.StyleCollection(font, "i")),
                underlineStyle,
                IsFontFlagEnabled(ExcelStylesheet.StyleCollection(font, "strike")),
                IsFontFlagEnabled(ExcelStylesheet.StyleCollection(font, "outline")),
                IsFontFlagEnabled(ExcelStylesheet.StyleCollection(font, "shadow")),
                IsFontFlagEnabled(ExcelStylesheet.StyleCollection(font, "condense")),
                IsFontFlagEnabled(ExcelStylesheet.StyleCollection(font, "extend")),
                escapement,
                family,
                characterSet);

            fontIndex = richText ? GetOrAddRichTextFont(key) : GetOrAddFont(key);
            return true;
        }

        private ushort GetOrAddFont(FontKey key) {
            return _indexes.TryGetValue(key, out ushort existingIndex)
                ? existingIndex
                : AddFont(key);
        }

        private ushort GetOrAddRichTextFont(FontKey key) {
            if (_richTextIndexes.TryGetValue(key, out ushort existingIndex)) {
                return existingIndex;
            }

            ushort index = AddFont(key, registerForCellFormatting: false);
            _richTextIndexes.Add(key, index);
            return index;
        }

        // The first font measures the columns, so it's the workbook's default font when the table has one already. The next
        // three are its bold and italic styles.
        private void AddRequiredDefaultFonts() {
            if (_entries.Count == 0) AddFont(CreateDefaultFontKey(DefaultFontName, ToTwips(DefaultFontSize), bold: false, italic: false));
            FontKey font = _entries[0];
            for (int style = 1; style < 4; style++) {
                FontKey key = CreateDefaultFontKey(font.Name, font.SizeTwips, bold: (style & 1) != 0, italic: (style & 2) != 0);
                AddFont(key, registerForCellFormatting: !_indexes.ContainsKey(key));
            }
        }

        private static FontKey CreateDefaultFontKey(string name, int sizeTwips, bool bold, bool italic) {
            return new FontKey(
                name,
                sizeTwips,
                AutomaticColorIndex,
                bold,
                italic,
                underlineStyle: 0,
                strikeout: false,
                outline: false,
                shadow: false,
                condense: false,
                extend: false,
                LegacyXlsFontEscapement.None,
                family: 0,
                characterSet: 1);
        }

        private ushort AddFont(FontKey key, bool registerForCellFormatting = true) {
            int recordIndex = _entries.Count;
            ushort externalIndex = checked((ushort)(recordIndex < 4 ? recordIndex : recordIndex + 1));
            _entries.Add(key);
            if (registerForCellFormatting) {
                _indexes.Add(key, externalIndex);
            }

            return externalIndex;
        }

        internal bool TryGetColorIndex(OfficeXmlNode color, string context, string subject, out ushort colorIndex, out string? reason) {
            colorIndex = AutomaticColorIndex;
            reason = null;
            if (color.IsNone || color.ReadBooleanAttribute("auto") == true) {
                return true;
            }

            if (color.Attribute("indexed") is string indexed) {
                if (OfficeXmlViewValues.ParseUInt32(indexed) is not uint indexedColor) {
                    reason = $"{context} indexed {subject} that is not an unsigned integer";
                    return false;
                }

                if (indexedColor > ushort.MaxValue) {
                    reason = $"{context} indexed {subject} outside BIFF8 limits";
                    return false;
                }

                colorIndex = checked((ushort)indexedColor);
                return !_ownsPalette || TryMapIndexedColor(ref colorIndex, out reason);
            }

            string? rgb = color.Attribute("rgb");
            if (rgb != null && !string.IsNullOrWhiteSpace(rgb)) {
                string? argb = NormalizeArgb(rgb);
                if (argb != null && color.ReadDoubleAttribute("tint") is double tint) {
                    argb = Utilities.ExcelThemeColorResolver.ApplySpreadsheetTint(argb, tint);
                }

                return TryMapArgbColor(argb, out colorIndex, out reason);
            }

            if (color.ReadUInt32Attribute("theme") is uint themeIndex) {
                if (_themeColors == null || !_themeColors.TryResolve(themeIndex, color.ReadDoubleAttribute("tint"), out string? argb)) {
                    reason = $"unknown theme {context} {subject}";
                    return false;
                }

                return TryMapArgbColor(argb, out colorIndex, out reason);
            }

            if (color.Attribute("tint") != null) {
                reason = $"tint-only {context} {subject}";
                return false;
            }

            return true;
        }

        /// <summary>The palette index of a chart color, or of the closest color when the palette has no room for another one.</summary>
        internal ushort GetNearestColorIndex(OfficeColor color, out bool isExact) {
            string? argb = NormalizeArgb(color.ToRgbHex());
            // Excel paints charts black for the fixed colors in front of the palette, so white takes a palette entry as well.
            isExact = TryMapArgbColor(argb, out ushort index, out _, paletteOnly: true);
            return isExact ? index : NearestPaletteIndex(color);
        }

        private ushort NearestPaletteIndex(OfficeColor color) {
            int Distance(string argb) => OfficeColor.TryParse("#" + argb.Substring(2), out OfficeColor other)
                ? (other.R - color.R) * (other.R - color.R) + (other.G - color.G) * (other.G - color.G) + (other.B - color.B) * (other.B - color.B) : int.MaxValue;
            return checked((ushort)(8 + Enumerable.Range(0, _paletteColors!.Count).OrderBy(slot => Distance(_paletteColors[slot])).First()));
        }

        /// <summary>The index of a font that only charts and shapes use. The scheme is "major" or "minor" for a theme font.</summary>
        internal ushort GetChartFontIndex(string name, string? scheme, double size, ushort colorIndex, bool bold, bool italic, byte underlineStyle, bool strikeout,
            LegacyXlsFontEscapement escapement = LegacyXlsFontEscapement.None) {
            name = _themeColors?.ResolveFontName(name, scheme) ?? name;
            if (name.Length > byte.MaxValue) name = DefaultFontName;
            return GetOrAddRichTextFont(new FontKey(name, ToTwips(size), colorIndex, bold, italic, underlineStyle, strikeout, outline: false,
                shadow: false, condense: false, extend: false, escapement, family: 0, characterSet: 1));
        }

        internal readonly record struct PaletteState(string[]? Colors, int[] ReservedSlots);

        internal PaletteState SavePalette() => new(_paletteColors?.ToArray(), _reservedPaletteSlots.ToArray());

        /// <summary>Gives back the palette slots taken since the state was saved, for content that is left out after all.</summary>
        internal void RestorePalette(PaletteState state) {
            _reservedPaletteSlots.Clear();
            _reservedPaletteSlots.UnionWith(state.ReservedSlots);
            _paletteColors = state.Colors?.ToList();
            IndexPaletteColors();
        }

        /// <summary>
        /// Keeps the color an index stands for: the workbook can redefine the indexed colors, and the palette slot of the
        /// index can already hold another color.
        /// </summary>
        private bool TryMapIndexedColor(ref ushort colorIndex, out string? reason) {
            reason = null;
            if (colorIndex < _indexedColors.Length && _indexedColors[colorIndex] is string redefined) {
                return TryMapArgbColor(redefined, out colorIndex, out reason);
            }

            int slot = colorIndex - 8;
            if (slot < 0 || slot >= BiffColorPalette.DefaultPaletteColors.Count) return true;
            string argb = BiffColorPalette.DefaultPaletteColors[slot];
            if (_paletteColors != null && !string.Equals(_paletteColors[slot], argb, StringComparison.OrdinalIgnoreCase)) {
                return TryMapArgbColor(argb, out colorIndex, out reason);
            }

            _reservedPaletteSlots.Add(slot);
            return true;
        }

        private bool TryMapArgbColor(string? argb, out ushort colorIndex, out string? reason, bool paletteOnly = false) {
            colorIndex = AutomaticColorIndex;
            reason = null;
            if (argb == null) {
                reason = "invalid rich-text comment font colors";
                return false;
            }

            if (!paletteOnly && BiffColorPalette.TryGetBuiltInColorIndex(argb, out colorIndex)) {
                return true;
            }

            if (BiffColorPalette.TryGetDefaultPaletteColorIndex(argb, out colorIndex)) {
                int paletteSlot = colorIndex - 8;
                if (_paletteColors == null
                    || !_reservedPaletteSlots.Contains(paletteSlot)
                    || string.Equals(_paletteColors[paletteSlot], argb, StringComparison.OrdinalIgnoreCase)) {
                    _reservedPaletteSlots.Add(paletteSlot);
                    if (_paletteColors != null) {
                        ReplacePaletteColor(paletteSlot, argb);
                    }

                    return true;
                }

                return TryAssignPaletteColor(argb, out colorIndex, out reason);
            }

            return TryAssignPaletteColor(argb, out colorIndex, out reason);
        }

        private bool TryAssignPaletteColor(string argb, out ushort colorIndex, out string? reason) {
            reason = null;
            if (_customColorIndexes.TryGetValue(argb, out colorIndex)) {
                _reservedPaletteSlots.Add(colorIndex - 8);
                return true;
            }

            _paletteColors ??= BiffColorPalette.DefaultPaletteColors.ToList();
            for (int slot = 0; slot < _paletteColors.Count; slot++) {
                if (_reservedPaletteSlots.Contains(slot)) {
                    continue;
                }

                _reservedPaletteSlots.Add(slot);
                ReplacePaletteColor(slot, argb);
                colorIndex = checked((ushort)(8 + slot));
                return true;
            }

            reason = "no safely reusable slot in the 56-color BIFF8 palette (retained native features may reserve palette entries)";
            colorIndex = AutomaticColorIndex;
            if (ExtendedColors == null || !OfficeColor.TryParse("#" + argb.Substring(2), out OfficeColor color) || !ExtendedColors.TryAdd(argb)) return false;
            reason = null;
            colorIndex = NearestPaletteIndex(color);
            return true;
        }

        private void ReplacePaletteColor(int slot, string argb) {
            _paletteColors![slot] = argb;
            IndexPaletteColors();
        }

        private void IndexPaletteColors() {
            _customColorIndexes.Clear();
            if (_paletteColors == null) return;
            for (int index = 0; index < _paletteColors.Count; index++)
                if (!_customColorIndexes.ContainsKey(_paletteColors[index]))
                    _customColorIndexes.Add(_paletteColors[index], checked((ushort)(index + 8)));
        }

        private static string? NormalizeArgb(string value) {
            string hex = value.Trim().TrimStart('#');
            if (hex.Length == 6) {
                hex = "FF" + hex;
            }

            if (hex.Length != 8 || hex.Any(ch => !Uri.IsHexDigit(ch))) {
                return null;
            }

            return hex.ToUpperInvariant();
        }

        private static int ToTwips(double points) {
            return checked((int)Math.Round(points * 20d, MidpointRounding.AwayFromZero));
        }

        private static bool SupportsFontPropertyMetadata(OfficeXmlNode font, bool richText, string context, out string? reason) {
            if (ExcelBinaryMarkup.HasUnsupportedFormattingCollectionContent(font)) {
                reason = $"{context} font properties with unsupported metadata";
                return false;
            }

            reason = null;
            if (font.HasAttributes) {
                reason = $"{context} font properties with unsupported metadata";
                return false;
            }

            var names = new HashSet<string>(StringComparer.Ordinal);
            string? duplicate = null;
            bool hasName = !string.IsNullOrWhiteSpace(ExcelStylesheet.StyleCollection(font, richText ? "rFont" : "name").Attribute("val"));
            foreach (OfficeXmlNode child in ExcelStylesheet.EffectiveStyleChildren(font)) {
                string name = child.LocalName;
                string? description = name switch {
                    "name" when !richText => "font name", "rFont" when richText => "font name", "sz" => "font size", "color" => "font color",
                    "b" => "bold", "i" => "italic", "u" => "underline", "strike" => "strike",
                    "outline" => "outline", "shadow" => "shadow", "condense" => "condense", "extend" => "extend",
                    "vertAlign" => "vertical text alignment", "family" => "font family", "charset" => "font character set",
                    // BIFF8 gets the typeface the theme resolves to, without the link to the theme.
                    "scheme" when child.Attribute("val") is "major" or "minor" or "none" && hasName => "font scheme",
                    _ => null
                };
                if (description == null || !child.Is(FontNamespace, name)) {
                    reason = $"{context} font properties with unsupported metadata";
                    return false;
                }

                if (!names.Add(name)) duplicate ??= description;
            }
            if (duplicate == null) return true;
            reason = $"{context} font properties with duplicate {duplicate} elements";
            return false;
        }

        private static bool IsFontFlagEnabled(OfficeXmlNode flag) =>
            flag.Exists && flag.ReadBooleanAttribute("val") != false;

        private static bool TryGetFontByteProperty(OfficeXmlNode font, string context, string elementName, string subject,
            byte defaultValue, out byte value, out string? reason) {
            string? text = ExcelStylesheet.StyleCollection(font, elementName).Attribute("val");
            value = defaultValue;
            reason = null;
            if (string.IsNullOrWhiteSpace(text)) return true;
            if (!byte.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out value)) {
                reason = $"{context} {subject} outside BIFF8 limits";
                return false;
            }
            return true;
        }

        private static bool TryGetUnderlineStyle(OfficeXmlNode underline, string context, out byte style, out string? reason) {
            string? value = underline.Exists ? underline.Attribute("val") ?? "single" : null;
            style = value switch {
                "single" => 0x01, "double" => 0x02, "singleAccounting" => 0x21, "doubleAccounting" => 0x22, _ => 0
            };
            reason = style == 0 && value != null && value != "none" ? $"{context} underline styles outside BIFF8 limits" : null;
            return reason == null;
        }

        private static bool TryGetFontEscapement(OfficeXmlNode alignment, string context, out LegacyXlsFontEscapement escapement, out string? reason) {
            string? value = alignment.Attribute("val");
            escapement = value switch {
                "superscript" => LegacyXlsFontEscapement.Superscript,
                "subscript" => LegacyXlsFontEscapement.Subscript,
                _ => LegacyXlsFontEscapement.None
            };
            reason = escapement == LegacyXlsFontEscapement.None && value != null && value != "baseline"
                ? $"{context} font vertical text alignment outside BIFF8 limits" : null;
            return reason == null;
        }

        private static byte[] BuildFontPayload(FontKey key) {
            byte[] nameBytes = Encoding.Unicode.GetBytes(key.Name);
            using var stream = new MemoryStream();
            WriteUInt16(stream, checked((ushort)key.SizeTwips));
            WriteUInt16(stream, BuildOptions(key));
            WriteUInt16(stream, key.ColorIndex);
            WriteUInt16(stream, key.Bold ? (ushort)700 : (ushort)400);
            WriteUInt16(stream, ToBiffEscapement(key.Escapement));
            stream.WriteByte(key.UnderlineStyle);
            stream.WriteByte(key.Family);
            stream.WriteByte(key.CharacterSet);
            stream.WriteByte(0);
            stream.WriteByte(checked((byte)key.Name.Length));
            stream.WriteByte(1);
            stream.Write(nameBytes, 0, nameBytes.Length);
            return stream.ToArray();
        }

        private static ushort BuildOptions(FontKey key) {
            ushort options = 0;
            if (key.Italic) {
                options |= 0x0002;
            }

            if (key.Strikeout) {
                options |= 0x0008;
            }

            if (key.Outline) {
                options |= 0x0010;
            }

            if (key.Shadow) {
                options |= 0x0020;
            }

            if (key.Condense) {
                options |= 0x0040;
            }

            if (key.Extend) {
                options |= 0x0080;
            }

            return options;
        }

        private static ushort ToBiffEscapement(LegacyXlsFontEscapement escapement) {
            return escapement == LegacyXlsFontEscapement.Superscript
                ? (ushort)1
                : escapement == LegacyXlsFontEscapement.Subscript
                    ? (ushort)2
                    : (ushort)0;
        }

        private static byte[] BuildPalettePayload(IReadOnlyList<string> paletteColors) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, checked((ushort)paletteColors.Count));
            foreach (string argb in paletteColors) {
                stream.WriteByte(byte.Parse(argb.Substring(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture));
                stream.WriteByte(byte.Parse(argb.Substring(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture));
                stream.WriteByte(byte.Parse(argb.Substring(6, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture));
                stream.WriteByte(0);
            }

            return stream.ToArray();
        }

        private static void WriteUInt16(Stream stream, ushort value) {
            stream.WriteByte((byte)(value & 0xff));
            stream.WriteByte((byte)((value >> 8) & 0xff));
        }

        private readonly struct FontKey : IEquatable<FontKey> {
            internal FontKey(string name, int sizeTwips, ushort colorIndex, bool bold, bool italic, byte underlineStyle, bool strikeout, bool outline, bool shadow, bool condense, bool extend, LegacyXlsFontEscapement escapement, byte family, byte characterSet) {
                Name = name;
                SizeTwips = sizeTwips;
                ColorIndex = colorIndex;
                Bold = bold;
                Italic = italic;
                UnderlineStyle = underlineStyle;
                Strikeout = strikeout;
                Outline = outline;
                Shadow = shadow;
                Condense = condense;
                Extend = extend;
                Escapement = escapement;
                Family = family;
                CharacterSet = characterSet;
            }

            internal string Name { get; }
            internal int SizeTwips { get; }
            internal ushort ColorIndex { get; }
            internal bool Bold { get; }
            internal bool Italic { get; }
            internal byte UnderlineStyle { get; }
            internal bool Strikeout { get; }
            internal bool Outline { get; }
            internal bool Shadow { get; }
            internal bool Condense { get; }
            internal bool Extend { get; }
            internal LegacyXlsFontEscapement Escapement { get; }
            internal byte Family { get; }
            internal byte CharacterSet { get; }

            public bool Equals(FontKey other) {
                return string.Equals(Name, other.Name, StringComparison.OrdinalIgnoreCase)
                    && SizeTwips == other.SizeTwips
                    && ColorIndex == other.ColorIndex
                    && Bold == other.Bold
                    && Italic == other.Italic
                    && UnderlineStyle == other.UnderlineStyle
                    && Strikeout == other.Strikeout
                    && Outline == other.Outline
                    && Shadow == other.Shadow
                    && Condense == other.Condense
                    && Extend == other.Extend
                    && Escapement == other.Escapement
                    && Family == other.Family
                    && CharacterSet == other.CharacterSet;
            }

            public override bool Equals(object? obj) {
                return obj is FontKey other && Equals(other);
            }

            public override int GetHashCode() {
                unchecked {
                    int hash = StringComparer.OrdinalIgnoreCase.GetHashCode(Name);
                    hash = (hash * 397) ^ SizeTwips;
                    hash = (hash * 397) ^ ColorIndex.GetHashCode();
                    hash = (hash * 397) ^ Bold.GetHashCode();
                    hash = (hash * 397) ^ Italic.GetHashCode();
                    hash = (hash * 397) ^ UnderlineStyle.GetHashCode();
                    hash = (hash * 397) ^ Strikeout.GetHashCode();
                    hash = (hash * 397) ^ Outline.GetHashCode();
                    hash = (hash * 397) ^ Shadow.GetHashCode();
                    hash = (hash * 397) ^ Condense.GetHashCode();
                    hash = (hash * 397) ^ Extend.GetHashCode();
                    hash = (hash * 397) ^ Escapement.GetHashCode();
                    hash = (hash * 397) ^ Family.GetHashCode();
                    hash = (hash * 397) ^ CharacterSet.GetHashCode();
                    return hash;
                }
            }
        }
    }
}
