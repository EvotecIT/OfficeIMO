using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.LegacyXls.Write {
    /// <summary>
    /// Encodes the format of a classic conditional formatting rule. A rule always has the six bytes of flags, which say what
    /// the rule leaves unchanged; the font, border and pattern blocks follow only when the rule changes them.
    /// </summary>
    internal static class LegacyXlsDifferentialFormatWriter {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const ulong NothingChanges = 0x8002803FFFFFUL;

        internal static bool TryCreatePayload(OfficeXmlNode format, LegacyXlsFontTable fontTable, out byte[] payload, out string? reason) {
            payload = Array.Empty<byte>();
            reason = null;
            ulong flags = NothingChanges;
            byte[] font = Array.Empty<byte>(), border = Array.Empty<byte>(), pattern = Array.Empty<byte>();
            foreach (OfficeXmlNode part in format.Children()) {
                bool supported = part.NamespaceId == Spreadsheet && part.LocalName switch {
                    "font" => TryCreateFont(part, fontTable, ref flags, out font, out reason),
                    "border" => TryCreateBorder(part, fontTable, ref flags, out border, out reason),
                    "fill" => TryCreatePattern(part, fontTable, ref flags, out pattern, out reason),
                    _ => false
                };
                if (supported) continue;
                reason ??= $"conditional formatting '{part.LocalName}' formats";
                return false;
            }

            using var stream = new MemoryStream();
            for (int index = 0; index < 6; index++) stream.WriteByte((byte)(flags >> (8 * index)));
            stream.Write(font, 0, font.Length);
            stream.Write(border, 0, border.Length);
            stream.Write(pattern, 0, pattern.Length);
            payload = stream.ToArray();
            return true;
        }

        private static bool TryCreateFont(OfficeXmlNode font, LegacyXlsFontTable fontTable, ref ulong flags, out byte[] payload, out string? reason) {
            reason = null;
            if (font.FirstChild.IsNone) {
                payload = Array.Empty<byte>();
                return true;
            }

            // The first 64 bytes hold a font name, which a rule can't change.
            const int text = 64;
            payload = new byte[118];
            WriteUInt32(payload, text, uint.MaxValue);
            WriteUInt16(payload, text + 8, ushort.MaxValue);
            WriteUInt16(payload, text + 10, ushort.MaxValue);
            payload[text + 12] = byte.MaxValue;
            WriteUInt32(payload, text + 16, uint.MaxValue);
            uint style = 0, unchangedStyle = uint.MaxValue;
            bool changesWeight = false, changesUnderline = false;
            foreach (OfficeXmlNode property in font.Children()) {
                switch (property.LocalName) {
                    case "b":
                        changesWeight = true;
                        WriteUInt16(payload, text + 8, property.BooleanAttribute("val") != false ? (ushort)700 : (ushort)400);
                        break;
                    case "i":
                    case "strike":
                        uint bit = property.LocalName == "i" ? 0x02U : 0x80U;
                        unchangedStyle &= ~bit;
                        if (property.BooleanAttribute("val") != false) style |= bit;
                        break;
                    case "u":
                        changesUnderline = true;
                        payload[text + 12] = property.Attribute("val") switch {
                            "none" => 0,
                            "double" => 2,
                            "singleAccounting" => 0x21,
                            "doubleAccounting" => 0x22,
                            _ => 1
                        };
                        break;
                    case "color":
                        if (!fontTable.TryGetColorIndex(property, "conditional formatting font", "colors", out ushort color, out reason)) return false;
                        WriteUInt32(payload, text + 16, color);
                        break;
                    default:
                        reason = $"conditional formatting font '{property.LocalName}' settings";
                        return false;
                }
            }

            WriteUInt32(payload, text + 4, style);
            WriteUInt32(payload, text + 24, unchangedStyle);
            WriteUInt32(payload, text + 28, 1); // superscript and subscript
            WriteUInt32(payload, text + 32, changesUnderline ? 0U : 1U);
            WriteUInt32(payload, text + 36, changesWeight ? 0U : 1U);
            WriteUInt32(payload, text + 40, 1);
            WriteUInt16(payload, text + 52, 1);
            flags |= 1UL << 26;
            return true;
        }

        private static bool TryCreateBorder(OfficeXmlNode border, LegacyXlsFontTable fontTable, ref ulong flags, out byte[] payload, out string? reason) {
            payload = new byte[8];
            reason = null;
            uint first = 0, second = 0;
            foreach (OfficeXmlNode side in border.Children()) {
                int index = side.LocalName switch { "left" => 0, "right" => 1, "top" => 2, "bottom" => 3, _ => -1 };
                OfficeXmlNode colorNode = side.Child(Spreadsheet, "color");
                string? name = side.Attribute("style");
                if (name == null && colorNode.IsNone) continue;
                if (index < 0 || !TryGetBorderStyle(name, out uint style)) {
                    reason = "conditional formatting diagonal, inner or unknown borders";
                    return false;
                }

                if (!TryGetColor(colorNode, "border", 0x0040, fontTable, out uint color, out reason)) return false;
                first |= style << (4 * index);
                switch (index) {
                    case 0: first |= color << 16; break;
                    case 1: first |= color << 23; break;
                    case 2: second |= color; break;
                    default: second |= color << 7; break;
                }
                flags &= ~(1UL << (10 + index));
            }

            if ((flags & 0x3C00UL) == 0x3C00UL) {
                payload = Array.Empty<byte>();
                return true;
            }

            WriteUInt32(payload, 0, first);
            WriteUInt32(payload, 4, second);
            flags |= 1UL << 28;
            return true;
        }

        private static bool TryCreatePattern(OfficeXmlNode fill, LegacyXlsFontTable fontTable, ref ulong flags, out byte[] payload, out string? reason) {
            payload = new byte[4];
            OfficeXmlNode pattern = fill.Child(Spreadsheet, "patternFill");
            if (pattern.IsNone) {
                reason = "conditional formatting gradient fills";
                return false;
            }

            reason = null;
            string? type = pattern.Attribute("patternType");
            OfficeXmlNode foreground = pattern.Child(Spreadsheet, "fgColor"), background = pattern.Child(Spreadsheet, "bgColor");
            uint value = 0;
            if (type is null or "solid") {
                // A rule fills the cell with the background color, unlike a cell style: Excel writes a solid fill as the
                // system color in fgColor and the color it shows in bgColor.
                if (background.IsNone) background = foreground;
                foreground = default;
                if (background.IsNone) {
                    payload = Array.Empty<byte>();
                    return true;
                }
            } else {
                byte code = LegacyXlsStyleTable.FillPatternCode(type);
                if (code == 0 && type != "none") {
                    reason = $"conditional formatting fill pattern '{type}'";
                    return false;
                }
                value |= (uint)code << 10;
                flags &= ~(1UL << 16);
            }

            if (foreground.Exists) {
                if (!TryGetColor(foreground, "fill", 0x0040, fontTable, out uint color, out reason)) return false;
                value |= color << 16;
                flags &= ~(1UL << 17);
            }
            if (background.Exists) {
                if (!TryGetColor(background, "fill", 0x0041, fontTable, out uint color, out reason)) return false;
                value |= color << 23;
                flags &= ~(1UL << 18);
            }

            WriteUInt32(payload, 0, value);
            flags |= 1UL << 29;
            return true;
        }

        private static bool TryGetColor(OfficeXmlNode node, string subject, uint automatic, LegacyXlsFontTable fontTable, out uint color, out string? reason) {
            color = automatic;
            if (!fontTable.TryGetColorIndex(node, "conditional formatting " + subject, "colors", out ushort index, out reason)) return false;
            if (index <= 0x007f) color = index;
            return true;
        }

        private static bool TryGetBorderStyle(string? name, out uint style) {
            byte? code = LegacyXlsStyleTable.BorderStyleCode(name);
            style = code ?? 0U;
            return code.HasValue;
        }

        private static void WriteUInt16(byte[] buffer, int offset, ushort value) {
            buffer[offset] = (byte)value;
            buffer[offset + 1] = (byte)(value >> 8);
        }

        private static void WriteUInt32(byte[] buffer, int offset, uint value) {
            WriteUInt16(buffer, offset, (ushort)value);
            WriteUInt16(buffer, offset + 2, (ushort)(value >> 16));
        }
    }
}
