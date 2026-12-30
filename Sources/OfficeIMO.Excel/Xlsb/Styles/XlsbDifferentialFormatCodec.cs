using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Styles {
    /// <summary>
    /// Encodes and decodes differential formatting (MS-XLSB 2.2.6.2) as a BrtDXF record (2.4.359) whose XFProps
    /// (2.5.164) carry one XFProp (2.5.159) per font, number format, fill, alignment, protection and border property.
    /// </summary>
    internal static class XlsbDifferentialFormatCodec {
        internal const int BrtBeginDXFs = 505, BrtEndDXFs = 506, BrtDXF = 507;
        private const int MaximumFontNameLength = 32;
        private const ushort NewBorder = 0x8000;

        // xfPropType values (MS-XLSB 2.5.159).
        private const ushort FillPattern = 0x00;
        private const ushort ForegroundColor = 0x01;
        private const ushort BackgroundColor = 0x02;
        private const ushort GradientFill = 0x03;
        private const ushort GradientStop = 0x04;
        private const ushort TextColor = 0x05;
        private const ushort TopBorder = 0x06;
        private const ushort VerticalBorder = 0x0B;
        private const ushort HorizontalBorder = 0x0C;
        private const ushort DiagonalUp = 0x0D;
        private const ushort DiagonalDown = 0x0E;
        private const ushort HorizontalAlignment = 0x0F;
        private const ushort VerticalAlignment = 0x10;
        private const ushort TextRotation = 0x11;
        private const ushort AbsoluteIndent = 0x12;
        private const ushort ReadingOrder = 0x13;
        private const ushort WrapText = 0x14;
        private const ushort JustifyDistributed = 0x15;
        private const ushort ShrinkToFit = 0x16;
        private const ushort FontName = 0x18;
        private const ushort FontBold = 0x19;
        private const ushort FontUnderline = 0x1A;
        private const ushort FontScript = 0x1B;
        private const ushort FontItalic = 0x1C;
        private const ushort FontStrike = 0x1D;
        private const ushort FontOutline = 0x1E;
        private const ushort FontShadow = 0x1F;
        private const ushort FontCondense = 0x20;
        private const ushort FontExtend = 0x21;
        private const ushort FontCharSet = 0x22;
        private const ushort FontFamily = 0x23;
        private const ushort FontSize = 0x24;
        private const ushort FontScheme = 0x25;
        private const ushort NumberFormatCode = 0x26;
        private const ushort NumberFormatId = 0x29;
        private const ushort RelativeIndent = 0x2A;
        private const ushort Locked = 0x2B;
        private const ushort Hidden = 0x2C;

        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;

        /// <summary>Encodes <paramref name="format"/> as a BrtDXF record or throws when it holds content XFProps cannot carry.</summary>
        internal static XlsbGeneratedRecord CreateRecord(OfficeXmlNode format) {
            Require(XlsbWorkbookMarkup.UnsupportedAttribute(format, Array.Empty<string>()) == null, "extension or unknown content");
            var properties = new List<(ushort Type, byte[] Data)>();
            foreach (OfficeXmlNode child in ContentChildren(format)) {
                Require(child.NamespaceId == Spreadsheet, "extension or unknown content");
                switch (child.LocalName) {
                    case "font": AddFont(properties, child); break;
                    case "numFmt": AddNumberFormat(properties, child); break;
                    case "fill": AddFill(properties, child); break;
                    case "alignment": AddAlignment(properties, child); break;
                    case "protection": AddProtection(properties, child); break;
                    case "border": AddBorder(properties, child); break;
                    default: Require(false, "extension or unknown content"); break;
                }
            }
            if (properties.Count > ushort.MaxValue) Require(false, "more properties than XFProps can count");
            // Excel writes the properties by type, with the font behind its color and the number format code after its id.
            properties = properties
                .Select((property, index) => (property, index))
                .OrderBy(item => item.property.Type switch {
                    >= FontName and <= FontScheme => TextColor + item.property.Type / 100D,
                    NumberFormatCode => NumberFormatId + 0.5,
                    _ => item.property.Type
                })
                .ThenBy(item => item.index)
                .Select(item => item.property)
                .ToList();

            using var payload = new MemoryStream();
            // The first two bytes hold 15 unused bits and fNewBorder in the most significant bit; fNewBorder allows the
            // internal (vertical and horizontal) borders. A border with outline="0" states its four sides for every cell instead.
            XlsbPayloadWriter.WriteUInt16(payload, IsCellBorder(format) ? (ushort)0 : NewBorder);
            XlsbPayloadWriter.WriteUInt16(payload, 0);
            XlsbPayloadWriter.WriteUInt16(payload, (ushort)properties.Count);
            foreach ((ushort type, byte[] data) in properties) {
                if (data.Length > ushort.MaxValue - 4) Require(false, "a property longer than an XFProp can hold");
                XlsbPayloadWriter.WriteUInt16(payload, type);
                XlsbPayloadWriter.WriteUInt16(payload, (ushort)(data.Length + 4));
                payload.Write(data, 0, data.Length);
            }
            return new XlsbGeneratedRecord(BrtDXF, payload.ToArray());
        }

        private static bool IsCellBorder(OfficeXmlNode format) {
            OfficeXmlNode border = ContentChildren(format).FirstOrDefault(static child => child.Is(Spreadsheet, "border"));
            return border.Exists && XlsbWorkbookMarkup.ReadBoolean(border, "outline") == false;
        }

        private static void AddFont(List<(ushort, byte[])> properties, OfficeXmlNode font) {
            Require(XlsbWorkbookMarkup.UnsupportedAttribute(font, Array.Empty<string>()) == null, "font attributes");
            foreach (OfficeXmlNode child in ContentChildren(font)) {
                Require(child.NamespaceId == Spreadsheet, $"font element '{child.LocalName}'");
                if (child.LocalName != "color") RequireLeaf(child, "val");
                string? value = child.Attribute("val");
                switch (child.LocalName) {
                    case "b":
                        properties.Add((FontBold, UInt16(Enabled(child) ? (ushort)0x02BC : (ushort)0x0190)));
                        break;
                    case "i": properties.Add((FontItalic, Flag(Enabled(child)))); break;
                    case "strike": properties.Add((FontStrike, Flag(Enabled(child)))); break;
                    case "outline": properties.Add((FontOutline, Flag(Enabled(child)))); break;
                    case "shadow": properties.Add((FontShadow, Flag(Enabled(child)))); break;
                    case "condense": properties.Add((FontCondense, Flag(Enabled(child)))); break;
                    case "extend": properties.Add((FontExtend, Flag(Enabled(child)))); break;
                    case "u": properties.Add((FontUnderline, UInt16(ToUnderline(value ?? "single")))); break;
                    case "vertAlign": properties.Add((FontScript, UInt16(ToScript(value)))); break;
                    case "sz": {
                        double points = value == null ? 0D : OfficeRoundTripText.ParseXmlDouble(value);
                        double twips = Math.Round(points * 20D, MidpointRounding.AwayFromZero);
                        Require(twips >= 20D && twips <= 8191D, $"font size {points}");
                        properties.Add((FontSize, UInt32((uint)twips)));
                        break;
                    }
                    case "color": properties.Add((TextColor, Color(child))); break;
                    case "name": {
                        string text = value ?? string.Empty;
                        Require(text.Length > 0 && text.Length <= MaximumFontNameLength, $"font name '{text}'");
                        properties.Add((FontName, EncodeCountedText(text)));
                        break;
                    }
                    case "family": {
                        int family = XlsbWorkbookMarkup.ReadInt32(child, "val") ?? 0;
                        Require(family >= 0 && family <= 5, $"font family {family}");
                        properties.Add((FontFamily, new[] { (byte)family }));
                        break;
                    }
                    case "charset": {
                        int charset = XlsbWorkbookMarkup.ReadInt32(child, "val") ?? 0;
                        Require(charset >= 0 && charset <= byte.MaxValue, $"font character set {charset}");
                        properties.Add((FontCharSet, new[] { (byte)charset }));
                        break;
                    }
                    case "scheme": properties.Add((FontScheme, new[] { ToFontScheme(value) })); break;
                    default: Require(false, $"font element '{child.LocalName}'"); break;
                }
            }
        }

        private static void AddNumberFormat(List<(ushort, byte[])> properties, OfficeXmlNode format) {
            RequireLeaf(format, "numFmtId", "formatCode");
            uint id = XlsbWorkbookMarkup.ReadUInt32(format, "numFmtId") ?? 0U;
            Require(id <= ushort.MaxValue, $"number format id {id}");
            string? code = format.Attribute("formatCode");
            properties.Add((NumberFormatId, UInt16((ushort)id)));
            if (!string.IsNullOrEmpty(code)) {
                Require(code!.Length <= 255, "a number format longer than 255 characters");
                properties.Add((NumberFormatCode, EncodeCountedText(code)));
            }
        }

        private static void AddFill(List<(ushort, byte[])> properties, OfficeXmlNode fill) {
            OfficeXmlNode[] fillChildren = ContentChildren(fill).ToArray();
            if (fillChildren.Length == 1 && fillChildren[0].Is(Spreadsheet, "gradientFill") && !fill.HasAttributes) {
                AddGradient(properties, fillChildren[0]);
                return;
            }
            Require(XlsbWorkbookMarkup.UnsupportedAttribute(fill, Array.Empty<string>()) == null
                && fillChildren.Length == 1 && fillChildren[0].Is(Spreadsheet, "patternFill"), "an extended fill");
            OfficeXmlNode pattern = fillChildren[0];
            OfficeXmlNode[] colors = ContentChildren(pattern).ToArray();
            Require(XlsbWorkbookMarkup.UnsupportedAttribute(pattern, new[] { "patternType" }) == null
                && colors.All(child => child.Is(Spreadsheet, "fgColor") || child.Is(Spreadsheet, "bgColor")),
                "pattern fill content");
            if (pattern.Attribute("patternType") is string patternType) {
                uint code = XlsbStylesheetMarkup.FillPatternCode(patternType);
                Require(patternType == XlsbStylesheetMarkup.FillPattern(code), $"fill pattern '{patternType}'");
                properties.Add((FillPattern, new[] { (byte)code }));
            }
            OfficeXmlNode foreground = colors.FirstOrDefault(child => child.Is(Spreadsheet, "fgColor"));
            if (foreground.Exists) properties.Add((ForegroundColor, Color(foreground)));
            OfficeXmlNode background = colors.FirstOrDefault(child => child.Is(Spreadsheet, "bgColor"));
            if (background.Exists) properties.Add((BackgroundColor, Color(background)));
        }

        // XFPropGradient and XFPropGradientStop (MS-XLSB 2.5.162 and 2.5.163).
        private static void AddGradient(List<(ushort, byte[])> properties, OfficeXmlNode gradient) {
            string type = gradient.Attribute("type") ?? "linear";
            OfficeXmlNode[] stops = ContentChildren(gradient).ToArray();
            Require(XlsbWorkbookMarkup.UnsupportedAttribute(gradient, XlsbStylesheetMarkup.GradientNumbers.Concat(new[] { "type" }).ToArray()) == null
                && type is "linear" or "path" && stops.All(static stop => stop.Is(Spreadsheet, "stop")), "an extended gradient fill");
            using (var data = new MemoryStream(44)) {
                XlsbPayloadWriter.WriteUInt32(data, type == "path" ? 1U : 0U);
                foreach (string name in XlsbStylesheetMarkup.GradientNumbers) XlsbPayloadWriter.WriteDouble(data, Number(gradient, name));
                properties.Add((GradientFill, data.ToArray()));
            }
            for (int index = 0; index < stops.Length; index++) {
                OfficeXmlNode color = Child(stops[index], "color");
                Require(XlsbWorkbookMarkup.UnsupportedAttribute(stops[index], new[] { "position" }) == null && color.Exists && ContentChildren(stops[index]).Count() == 1, "gradient stop content");
                using var data = new MemoryStream(18);
                XlsbPayloadWriter.WriteUInt16(data, unchecked((ushort)index));
                XlsbPayloadWriter.WriteDouble(data, Number(stops[index], "position"));
                byte[] encoded = Color(color);
                data.Write(encoded, 0, encoded.Length);
                properties.Add((GradientStop, data.ToArray()));
            }

            static double Number(OfficeXmlNode node, string name) => node.Attribute(name) is { } value ? OfficeRoundTripText.ParseXmlDouble(value) : 0D;
        }

        private static void AddAlignment(List<(ushort, byte[])> properties, OfficeXmlNode alignment) {
            RequireLeaf(alignment, "horizontal", "vertical", "textRotation", "wrapText", "indent",
                "relativeIndent", "justifyLastLine", "shrinkToFit", "readingOrder");
            string? horizontal = alignment.Attribute("horizontal");
            if (horizontal != null) {
                byte code = XlsbStylesheetMarkup.HorizontalAlignmentCode(horizontal);
                Require(horizontal == FromHorizontalAlignment(code), $"horizontal alignment '{horizontal}'");
                properties.Add((HorizontalAlignment, new[] { code }));
            }
            if (alignment.Attribute("vertical") is string vertical) {
                byte code = XlsbStylesheetMarkup.VerticalAlignmentCode(vertical);
                Require(vertical == FromVerticalAlignment(code), $"vertical alignment '{vertical}'");
                properties.Add((VerticalAlignment, new[] { code }));
            }
            if (XlsbWorkbookMarkup.ReadUInt32(alignment, "textRotation") is uint rotation) {
                Require(rotation <= 180U || rotation == 255U, $"text rotation {rotation}");
                properties.Add((TextRotation, new[] { (byte)rotation }));
            }
            if (XlsbWorkbookMarkup.ReadUInt32(alignment, "indent") is uint indent) {
                Require(indent <= 15U, $"indent {indent}");
                properties.Add((AbsoluteIndent, UInt16((ushort)indent)));
            }
            if (XlsbWorkbookMarkup.ReadInt32(alignment, "relativeIndent") is int relative) {
                Require(relative >= -15 && relative <= 15, $"relative indent {relative}");
                properties.Add((RelativeIndent, UInt16(unchecked((ushort)(short)relative))));
            }
            if (XlsbWorkbookMarkup.ReadUInt32(alignment, "readingOrder") is uint order) {
                Require(order <= 2U, $"reading order {order}");
                properties.Add((ReadingOrder, new[] { (byte)order }));
            }
            if (XlsbWorkbookMarkup.ReadBoolean(alignment, "wrapText") is bool wrap) properties.Add((WrapText, Flag(wrap)));
            if (XlsbWorkbookMarkup.ReadBoolean(alignment, "justifyLastLine") is bool justify) {
                Require(!justify || horizontal == "distributed", "justifyLastLine without distributed horizontal alignment");
                properties.Add((JustifyDistributed, Flag(justify)));
            }
            if (XlsbWorkbookMarkup.ReadBoolean(alignment, "shrinkToFit") is bool shrink) properties.Add((ShrinkToFit, Flag(shrink)));
        }

        private static void AddProtection(List<(ushort, byte[])> properties, OfficeXmlNode protection) {
            RequireLeaf(protection, "locked", "hidden");
            if (XlsbWorkbookMarkup.ReadBoolean(protection, "locked") is bool locked) properties.Add((Locked, Flag(locked)));
            if (XlsbWorkbookMarkup.ReadBoolean(protection, "hidden") is bool hidden) properties.Add((Hidden, Flag(hidden)));
        }

        private static readonly string[] BorderSides = { "top", "bottom", "left", "right", "diagonal", "vertical", "horizontal" };

        // XFProp code order differs from the child order used for the SpreadsheetML projection.
        private static readonly OfficeXmlChildOrder FontOrder = CreateChildOrder(
            "b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign", "sz", "color", "name",
            "family", "charset", "scheme");
        private static readonly OfficeXmlChildOrder PatternOrder = CreateChildOrder("fgColor", "bgColor");
        private static readonly OfficeXmlChildOrder BorderOrder = CreateChildOrder(
            "left", "right", "top", "bottom", "diagonal", "vertical", "horizontal");

        private static OfficeXmlChildOrder CreateChildOrder(params string[] names) =>
            new OfficeXmlChildOrder(Enumerable.Repeat(Spreadsheet, names.Length).ToArray(), names);

        private static IEnumerable<OfficeXmlNode> ContentChildren(OfficeXmlNode parent) =>
            ExcelStylesheet.EffectiveStyleChildren(parent, static node =>
                Require(!ExcelBinaryMarkup.HasUnsupportedFormattingCollectionContent(node), "extension or unknown content"));

        private static void AddBorder(List<(ushort, byte[])> properties, OfficeXmlNode border) {
            Require(XlsbWorkbookMarkup.UnsupportedAttribute(border, new[] { "diagonalUp", "diagonalDown", "outline" }) == null, "border attributes");
            bool cellBorder = XlsbWorkbookMarkup.ReadBoolean(border, "outline") == false;
            foreach (OfficeXmlNode side in ContentChildren(border)) {
                int index = Array.IndexOf(BorderSides, side.LocalName);
                Require(index >= 0 && side.NamespaceId == Spreadsheet, $"border element '{side.LocalName}'");
                Require(!cellBorder || TopBorder + index < VerticalBorder, "internal borders on a cell border");
                OfficeXmlNode[] colors = ContentChildren(side).ToArray();
                Require(XlsbWorkbookMarkup.UnsupportedAttribute(side, new[] { "style" }) == null
                    && colors.All(item => item.Is(Spreadsheet, "color")), "border side content");
                using var data = new MemoryStream(10);
                string? style = side.Attribute("style");
                // Excel gives a side without a line the text color of the theme.
                byte[] color = colors.Length == 0 && (style is null or "none") ? Color(TextColorOf(side)) : Color(colors.FirstOrDefault());
                data.Write(color, 0, color.Length);
                byte code = XlsbStylesheetMarkup.BorderStyleCode(style);
                Require(style is null or "none" || style == XlsbStylesheetMarkup.BorderStyle(code), $"border style '{style}'");
                XlsbPayloadWriter.WriteUInt16(data, code);
                properties.Add(((ushort)(TopBorder + index), data.ToArray()));
            }
            if (XlsbWorkbookMarkup.ReadBoolean(border, "diagonalUp") is bool up) properties.Add((DiagonalUp, Flag(up)));
            if (XlsbWorkbookMarkup.ReadBoolean(border, "diagonalDown") is bool down) properties.Add((DiagonalDown, Flag(down)));
        }

        /// <summary>Decodes the projected XFProps into a detached dxf. Reports properties retained only in the native part.</summary>
        internal static void Read(OfficeXmlNode format, byte[] payload, Action<ushort> unprojected) {
            var cursor = new XlsbBinaryCursor(payload);
            bool cellBorder = (cursor.ReadUInt16() & NewBorder) == 0;
            cursor.Skip(2);
            ushort count = cursor.ReadUInt16();
            OfficeXmlNode font = default;
            OfficeXmlNode numberFormat = default;
            OfficeXmlNode pattern = default;
            OfficeXmlNode gradient = default;
            OfficeXmlNode alignment = default;
            OfficeXmlNode protection = default;
            OfficeXmlNode border = default;
            XlsbColor?[]? borderColors = null;
            for (int index = 0; index < count; index++) {
                ushort type = cursor.ReadUInt16();
                ushort size = cursor.ReadUInt16();
                if (size < 4) throw new InvalidDataException("A BrtDXF property has an invalid size.");
                var data = new XlsbBinaryCursor(cursor.ReadBytes(size - 4));
                switch (type) {
                    case FillPattern: Ensure(format, ref pattern, "patternFill").SetAttribute("patternType", XlsbStylesheetMarkup.FillPattern(data.ReadByte())); break;
                    case ForegroundColor:
                    case BackgroundColor: {
                        XlsbColor color = XlsbStylesheetReader.ReadColor(data);
                        if (color.Type != XlsbColorNotSet) {
                            SetColor(Ensure(format, ref pattern, "patternFill"), type == ForegroundColor ? "fgColor" : "bgColor", color);
                        }
                        break;
                    }
                    case GradientFill: {
                        OfficeXmlNode fill = Ensure(format, ref gradient, "gradientFill");
                        if (data.ReadUInt32() == 1U) fill.SetAttribute("type", "path");
                        foreach (string name in XlsbStylesheetMarkup.GradientNumbers) if (data.ReadDouble() is not 0D and var number) fill.SetDoubleAttribute(name, number);
                        break;
                    }
                    case GradientStop when gradient.Exists: {
                        data.Skip(2);
                        OfficeXmlNode stop = Add(gradient, "stop");
                        stop.SetDoubleAttribute("position", data.ReadDouble());
                        XlsbStylesheetMarkup.WriteColor(Add(stop, "color"), XlsbStylesheetReader.ReadColor(data));
                        break;
                    }
                    case TextColor: {
                        XlsbColor color = XlsbStylesheetReader.ReadColor(data);
                        if (color.Type != XlsbColorNotSet) SetColor(Ensure(format, ref font, "font"), "color", color);
                        break;
                    }
                    case >= TopBorder and <= HorizontalBorder: {
                        int sideIndex = type - TopBorder;
                        OfficeXmlNode side = GetOrAdd(Ensure(format, ref border, "border"), BorderSides[sideIndex]);
                        XlsbColor sideColor = XlsbStylesheetReader.ReadColor(data);
                        string? style = XlsbStylesheetMarkup.BorderStyle((byte)data.ReadUInt16());
                        side.SetAttribute("style", style);
                        // Excel writes a color for a side without a line, which SpreadsheetML leaves out.
                        (borderColors ??= new XlsbColor?[BorderSides.Length])[sideIndex] = style is null or "none" ? null : sideColor;
                        break;
                    }
                    case DiagonalUp: Ensure(format, ref border, "border").SetBooleanAttribute("diagonalUp", data.ReadByte() != 0); break;
                    case DiagonalDown: Ensure(format, ref border, "border").SetBooleanAttribute("diagonalDown", data.ReadByte() != 0); break;
                    case HorizontalAlignment: Ensure(format, ref alignment, "alignment").SetAttribute("horizontal", FromHorizontalAlignment(data.ReadByte())); break;
                    case VerticalAlignment: Ensure(format, ref alignment, "alignment").SetAttribute("vertical", FromVerticalAlignment(data.ReadByte())); break;
                    case TextRotation: Ensure(format, ref alignment, "alignment").SetUInt32Attribute("textRotation", data.ReadByte()); break;
                    case AbsoluteIndent: Ensure(format, ref alignment, "alignment").SetUInt32Attribute("indent", data.ReadUInt16()); break;
                    case RelativeIndent: {
                        short relative = data.ReadInt16();
                        if (relative != 255) Ensure(format, ref alignment, "alignment").SetInt32Attribute("relativeIndent", relative);
                        break;
                    }
                    case ReadingOrder: Ensure(format, ref alignment, "alignment").SetUInt32Attribute("readingOrder", data.ReadByte()); break;
                    case WrapText: Ensure(format, ref alignment, "alignment").SetBooleanAttribute("wrapText", data.ReadByte() != 0); break;
                    case JustifyDistributed: Ensure(format, ref alignment, "alignment").SetBooleanAttribute("justifyLastLine", data.ReadByte() != 0); break;
                    case ShrinkToFit: Ensure(format, ref alignment, "alignment").SetBooleanAttribute("shrinkToFit", data.ReadByte() != 0); break;
                    case FontName: GetOrAdd(Ensure(format, ref font, "font"), "name").SetAttribute("val", ReadCountedText(data)); break;
                    case FontBold: SetFlag(Ensure(format, ref font, "font"), "b", data.ReadUInt16() >= 0x02BC); break;
                    case FontUnderline: GetOrAdd(Ensure(format, ref font, "font"), "u").SetAttribute("val", FromUnderline(data.ReadUInt16())); break;
                    case FontScript: GetOrAdd(Ensure(format, ref font, "font"), "vertAlign").SetAttribute("val", FromScript(data.ReadUInt16())); break;
                    case FontItalic: SetFlag(Ensure(format, ref font, "font"), "i", data.ReadByte() != 0); break;
                    case FontStrike: SetFlag(Ensure(format, ref font, "font"), "strike", data.ReadByte() != 0); break;
                    case FontOutline: SetFlag(Ensure(format, ref font, "font"), "outline", data.ReadByte() != 0); break;
                    case FontShadow: SetFlag(Ensure(format, ref font, "font"), "shadow", data.ReadByte() != 0); break;
                    case FontCondense: SetFlag(Ensure(format, ref font, "font"), "condense", data.ReadByte() != 0); break;
                    case FontExtend: SetFlag(Ensure(format, ref font, "font"), "extend", data.ReadByte() != 0); break;
                    case FontCharSet: GetOrAdd(Ensure(format, ref font, "font"), "charset").SetUInt32Attribute("val", data.ReadByte()); break;
                    case FontFamily: GetOrAdd(Ensure(format, ref font, "font"), "family").SetUInt32Attribute("val", data.ReadByte()); break;
                    case FontSize: GetOrAdd(Ensure(format, ref font, "font"), "sz").SetDoubleAttribute("val", data.ReadUInt32() / 20D); break;
                    case FontScheme: GetOrAdd(Ensure(format, ref font, "font"), "scheme").SetAttribute("val", FromFontScheme(data.ReadByte())); break;
                    case NumberFormatId: Ensure(format, ref numberFormat, "numFmt").SetUInt32Attribute("numFmtId", data.ReadUInt16()); break;
                    case NumberFormatCode: Ensure(format, ref numberFormat, "numFmt").SetAttribute("formatCode", ReadCountedText(data)); break;
                    case Locked: Ensure(format, ref protection, "protection").SetBooleanAttribute("locked", data.ReadByte() != 0); break;
                    case Hidden: Ensure(format, ref protection, "protection").SetBooleanAttribute("hidden", data.ReadByte() != 0); break;
                    default: unprojected(type); break;
                }
            }
            if (cursor.Remaining != 0) throw new InvalidDataException("A BrtDXF record has unexpected trailing data.");

            // CT_Dxf order: font, numFmt, fill, alignment, protection, border.
            if (font.Exists) format.Append(font);
            if (numberFormat.Exists) {
                if (!numberFormat.HasAttribute("numFmtId")) numberFormat.SetUInt32Attribute("numFmtId", 0U);
                if (!numberFormat.HasAttribute("formatCode")) numberFormat.SetAttribute("formatCode", string.Empty);
                format.Append(numberFormat);
            }
            // Excel also writes the automatic pattern colors next to a gradient.
            if (gradient.Exists) Add(format, "fill").Append(gradient);
            else if (pattern.Exists) Add(format, "fill").Append(pattern);
            if (alignment.Exists) format.Append(alignment);
            if (protection.Exists) format.Append(protection);
            if (border.Exists) {
                if (cellBorder) border.SetBooleanAttribute("outline", false);
                // Automatic and unset colors leave the side empty. Set the final color once even if the record repeats a side.
                if (borderColors != null) {
                    for (int index = 0; index < borderColors.Length; index++) {
                        if (borderColors[index] is { Type: not 0 and not XlsbColorNotSet } color) {
                            SetColor(Child(border, BorderSides[index]), "color", color);
                        }
                    }
                }
                format.Append(border);
            }
        }

        private static OfficeXmlNode Ensure(OfficeXmlNode parent, ref OfficeXmlNode node, string name) =>
            node.Exists ? node : node = parent.CreateElement(Spreadsheet, name);

        private static OfficeXmlNode Child(OfficeXmlNode parent, string name) => parent.Child(Spreadsheet, name);

        private static OfficeXmlNode Add(OfficeXmlNode parent, string name) => parent.Append(parent.CreateElement(Spreadsheet, name));

        private static OfficeXmlNode GetOrAdd(OfficeXmlNode parent, string name) {
            OfficeXmlNode child = Child(parent, name);
            if (child.Exists) return child;
            OfficeXmlChildOrder? order = parent.LocalName switch {
                "font" => FontOrder, "patternFill" => PatternOrder, "border" => BorderOrder, _ => null
            };
            return order == null ? Add(parent, name) : parent.AddOrdered(Spreadsheet, name, order);
        }

        private static readonly string[] ColorAttributes = { "auto", "indexed", "rgb", "theme", "tint" };

        private static void SetColor(OfficeXmlNode parent, string name, XlsbColor color) {
            OfficeXmlNode target = GetOrAdd(parent, name);
            if (target.HasAttributes) {
                foreach (string attribute in ColorAttributes) target.SetAttribute(attribute, null);
            }
            XlsbStylesheetMarkup.WriteColor(target, color);
        }

        private static OfficeXmlNode TextColorOf(OfficeXmlNode side) {
            OfficeXmlNode color = side.CreateElement(Spreadsheet, "color");
            color.SetUInt32Attribute("theme", 1);
            return color;
        }

        // XFPropColor xclrType 4 (MS-XLSB 2.5.161): the color is not set.
        private const byte XlsbColorNotSet = 4;

        private static byte[] Color(OfficeXmlNode color) {
            if (color.IsNone) return new byte[] { 0x01, 0x40, 0, 0, 0, 0, 0, 0 };
            RequireLeaf(color, ColorAttributes);
            using var data = new MemoryStream(8);
            XlsbStylesheetPartWriter.WriteColor(data, color, allowFullShade: false);
            return data.ToArray();
        }

        private static void RequireLeaf(OfficeXmlNode element, params string[] attributes) =>
            Require(XlsbWorkbookMarkup.UnsupportedAttribute(element, attributes) == null && !ContentChildren(element).Any(),
                $"{element.LocalName} content");

        private static bool Enabled(OfficeXmlNode flag) => XlsbWorkbookMarkup.ReadBoolean(flag, "val") != false;

        private static void SetFlag(OfficeXmlNode font, string name, bool enabled) =>
            GetOrAdd(font, name).SetBooleanAttribute("val", enabled ? null : false);

        // Excel stores font names and format codes as a 2-byte character count followed by UTF-16 characters.
        private static byte[] EncodeCountedText(string code) {
            using var data = new MemoryStream(2 + code.Length * 2);
            XlsbPayloadWriter.WriteUInt16(data, (ushort)code.Length);
            foreach (char character in code) XlsbPayloadWriter.WriteUInt16(data, character);
            return data.ToArray();
        }

        private static string ReadCountedText(XlsbBinaryCursor data) {
            ushort length = data.ReadUInt16();
            return System.Text.Encoding.Unicode.GetString(data.ReadBytes(length * 2));
        }

        private static byte[] Flag(bool value) => new[] { value ? (byte)1 : (byte)0 };

        private static byte[] UInt16(ushort value) => new[] { (byte)value, (byte)(value >> 8) };

        private static byte[] UInt32(uint value) => new[] { (byte)value, (byte)(value >> 8), (byte)(value >> 16), (byte)(value >> 24) };

        private static ushort ToUnderline(string value) => value switch {
            "single" => 1, "double" => 2, "singleAccounting" => 0x21, "doubleAccounting" => 0x22, "none" => 0,
            _ => throw new FormatException($"Invalid differential-format underline '{value}'.")
        };

        private static ushort ToScript(string? value) => value switch {
            "superscript" => 1, "subscript" => 2, null or "baseline" => 0,
            _ => throw new FormatException($"Invalid differential-format script '{value}'.")
        };

        private static byte ToFontScheme(string? value) => value switch {
            "major" => 1, "minor" => 2, null or "none" => 0,
            _ => throw new FormatException($"Invalid differential-format font scheme '{value}'.")
        };

        private static string FromHorizontalAlignment(byte value) => XlsbStylesheetMarkup.HorizontalAlignment(value) ?? "general";

        private static string FromVerticalAlignment(byte value) => XlsbStylesheetMarkup.VerticalAlignment(value) ?? "bottom";

        private static string FromUnderline(ushort value) => value switch {
            1 => "single", 2 => "double", 0x21 => "singleAccounting", 0x22 => "doubleAccounting", _ => "none"
        };

        private static string FromScript(ushort value) => value switch { 1 => "superscript", 2 => "subscript", _ => "baseline" };

        private static string FromFontScheme(byte value) => value switch { 1 => "major", 2 => "minor", _ => "none" };

        private static void Require(bool condition, string description) {
            if (!condition) {
                throw new NotSupportedException($"Native XLSB generation cannot encode a differential format with {description}.");
            }
        }
    }
}
