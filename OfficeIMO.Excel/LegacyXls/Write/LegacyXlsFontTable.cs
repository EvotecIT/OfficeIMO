using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using System.Text;
using static OfficeIMO.Excel.ExcelStylesheet;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal sealed partial class LegacyXlsFontTable {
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

        private LegacyXlsFontTable() => AddRequiredDefaultFonts();

        private LegacyXlsFontTable(LegacyXlsThemeColorResolver themeColors, bool addDefaults = true) {
            _themeColors = themeColors ?? throw new ArgumentNullException(nameof(themeColors));
            if (addDefaults) AddRequiredDefaultFonts();
        }

        internal IReadOnlyList<byte[]> FontRecords => _entries.Select(BuildFontPayload).ToArray();

        internal byte[]? PaletteRecord => _paletteColors == null ? null : BuildPalettePayload(_paletteColors);

        internal static LegacyXlsFontTable Create(ExcelDocument document) {
            return new LegacyXlsFontTable(LegacyXlsThemeColorResolver.Create(document));
        }

        internal bool TryGetFontIndex(OfficeXmlNode font, out ushort fontIndex, out string? reason) {
            reason = null;
            fontIndex = 0;
            if (font.IsNone) {
                return true;
            }

            if (!font.FirstChild.Exists && !font.HasAttributes) {
                return true;
            }

            bool richText = font.Is(OfficeXmlNamespaces.SpreadsheetML, "rPr");
            string context = richText ? "rich-text" : "cell";
            string subject = richText ? "rich-text comment" : "cell";
            string nameProperty = richText ? "rFont" : "name";
            if (!SupportsFontPropertyMetadata(font, context, nameProperty, out reason)
                || !SupportsSingleFontProperty(font, context, nameProperty, "font name", out reason)
                || !SupportsSingleFontProperty(font, context, "sz", "font size", out reason)
                || !SupportsSingleFontProperty(font, context, "color", "font color", out reason)
                || !SupportsSingleFontProperty(font, context, "b", "bold", out reason)
                || !SupportsSingleFontProperty(font, context, "i", "italic", out reason)
                || !SupportsSingleFontProperty(font, context, "u", "underline", out reason)
                || !SupportsSingleFontProperty(font, context, "strike", "strike", out reason)
                || !SupportsSingleFontProperty(font, context, "outline", "outline", out reason)
                || !SupportsSingleFontProperty(font, context, "shadow", "shadow", out reason)
                || !SupportsSingleFontProperty(font, context, "condense", "condense", out reason)
                || !SupportsSingleFontProperty(font, context, "extend", "extend", out reason)
                || !SupportsSingleFontProperty(font, context, "vertAlign", "vertical text alignment", out reason)
                || !SupportsSingleFontProperty(font, context, "family", "font family", out reason)
                || !SupportsSingleFontProperty(font, context, "charset", "font character set", out reason)) {
                return false;
            }

            string fontName = StyleCollection(font, nameProperty).Attribute("val") ?? DefaultFontName;
            if (string.IsNullOrWhiteSpace(fontName)) {
                fontName = DefaultFontName;
            }

            if (fontName.Length > byte.MaxValue) {
                reason = $"{subject} font names longer than 255 characters";
                return false;
            }

            double fontSize = StyleCollection(font, "sz").ReadDoubleAttribute("val") ?? DefaultFontSize;
            if (fontSize <= 0 || fontSize * 20d > ushort.MaxValue) {
                reason = $"{subject} font sizes outside BIFF8 limits";
                return false;
            }

            if (!TryGetColorIndex(StyleCollection(font, "color"), subject, "font colors", out ushort colorIndex, out reason)) {
                return false;
            }

            if (!TryParseFontByteProperty(StyleCollection(font, "family").Attribute("val"), context, "font family", 0, out byte family, out reason)
                || !TryParseFontByteProperty(StyleCollection(font, "charset").Attribute("val"), context, "font character set", 1, out byte characterSet, out reason)
                || !TryGetUnderlineStyle(StyleCollection(font, "u"), context, out byte underlineStyle, out reason)
                || !TryGetFontEscapement(StyleCollection(font, "vertAlign").Attribute("val"), context, out LegacyXlsFontEscapement escapement, out reason)) {
                return false;
            }

            var key = new FontKey(
                fontName.Trim(),
                ToTwips(fontSize),
                colorIndex,
                IsEnabled(StyleCollection(font, "b")),
                IsEnabled(StyleCollection(font, "i")),
                underlineStyle,
                IsEnabled(StyleCollection(font, "strike")),
                IsEnabled(StyleCollection(font, "outline")),
                IsEnabled(StyleCollection(font, "shadow")),
                IsEnabled(StyleCollection(font, "condense")),
                IsEnabled(StyleCollection(font, "extend")),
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

        private void AddRequiredDefaultFonts() {
            AddFont(CreateDefaultFontKey(bold: false, italic: false));
            AddFont(CreateDefaultFontKey(bold: true, italic: false));
            AddFont(CreateDefaultFontKey(bold: false, italic: true));
            AddFont(CreateDefaultFontKey(bold: true, italic: true));
        }

        private static FontKey CreateDefaultFontKey(bool bold, bool italic) {
            return new FontKey(
                DefaultFontName,
                ToTwips(DefaultFontSize),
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

            if (color.ReadUInt32Attribute("indexed") is uint indexedColor) {
                if (indexedColor > ushort.MaxValue) {
                    reason = $"{context} indexed {subject} outside BIFF8 limits";
                    return false;
                }

                colorIndex = checked((ushort)indexedColor);
                return true;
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

        private bool TryMapArgbColor(string? argb, out ushort colorIndex, out string? reason) {
            colorIndex = AutomaticColorIndex;
            reason = null;
            if (argb == null) {
                reason = "invalid rich-text comment font colors";
                return false;
            }

            if (BiffColorPalette.TryGetBuiltInColorIndex(argb, out colorIndex)) {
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
            return false;
        }

        private void ReplacePaletteColor(int slot, string argb) {
            _paletteColors![slot] = argb;
            _customColorIndexes.Clear();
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

        private static bool IsEnabled(OfficeXmlNode property) =>
            property.Exists && property.ReadBooleanAttribute("val") != false;

        private static bool SupportsFontPropertyMetadata(OfficeXmlNode font, string context, string nameProperty, out string? reason) {
            reason = $"{context} font properties with unsupported metadata";
            if (font.HasAttributes) {
                return false;
            }

            foreach (OfficeXmlNode child in font.Children()) {
                if (child.NamespaceId != OfficeXmlNamespaces.SpreadsheetML
                    || child.LocalName != nameProperty && child.LocalName is not ("sz" or "color" or "b" or "i" or "u" or "strike" or "outline"
                        or "shadow" or "condense" or "extend" or "vertAlign" or "family" or "charset")) {
                    return false;
                }
            }

            reason = null;
            return true;
        }

        private static bool SupportsSingleFontProperty(OfficeXmlNode font, string context, string name, string description, out string? reason) {
            reason = null;
            if (StyleChildren(font, name).Take(2).Count() <= 1) {
                return true;
            }

            reason = $"{context} font properties with duplicate {description} elements";
            return false;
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

        private static bool TryParseFontByteProperty(
            string? text,
            string context,
            string subject,
            byte defaultValue,
            out byte value,
            out string? reason) {
            value = defaultValue;
            reason = null;
            if (string.IsNullOrWhiteSpace(text)) {
                return true;
            }

            if (!uint.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out uint parsed) || parsed > byte.MaxValue) {
                reason = $"{context} {subject} outside BIFF8 limits";
                return false;
            }

            value = checked((byte)parsed);
            return true;
        }

        private static bool TryGetUnderlineStyle(
            OfficeXmlNode underline,
            string context,
            out byte underlineStyle,
            out string? reason) {
            underlineStyle = 0;
            reason = null;
            if (underline.IsNone) {
                return true;
            }

            string token = underline.Attribute("val") ?? "single";
            if (ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out ExcelUnderlineStyle value)) {
                underlineStyle = value switch {
                    ExcelUnderlineStyle.Single => 0x01,
                    ExcelUnderlineStyle.Double => 0x02,
                    ExcelUnderlineStyle.SingleAccounting => 0x21,
                    ExcelUnderlineStyle.DoubleAccounting => 0x22,
                    _ => 0
                };
                return true;
            }

            reason = $"{context} underline styles outside BIFF8 limits";
            return false;
        }

        private static bool TryGetFontEscapement(
            string? token,
            string context,
            out LegacyXlsFontEscapement escapement,
            out string? reason) {
            escapement = LegacyXlsFontEscapement.None;
            reason = null;
            if (token == null) {
                return true;
            }

            if (ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out ExcelVerticalTextAlignment value)) {
                escapement = value switch {
                    ExcelVerticalTextAlignment.Superscript => LegacyXlsFontEscapement.Superscript,
                    ExcelVerticalTextAlignment.Subscript => LegacyXlsFontEscapement.Subscript,
                    _ => LegacyXlsFontEscapement.None
                };
                return true;
            }

            reason = $"{context} font vertical text alignment outside BIFF8 limits";
            return false;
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
