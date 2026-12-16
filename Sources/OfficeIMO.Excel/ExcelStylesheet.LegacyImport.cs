using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel;

internal sealed partial class ExcelStylesheet {
    private static readonly OfficeXmlChildOrder PatternColorOrder = StyleOrder("fgColor", "bgColor");

    // The composite projection may append primitives before malformed extension data or a custom number format fails.
    // Use the live append-only path for the formats whose inputs can be checked before editing.
    internal static bool CanAppendLegacyCellFormat(LegacyXlsWorkbook workbook, LegacyXlsCellFormat source) {
        if (workbook.CellStyleExtensions.Count != 0
            || (source.NumberFormatCode != null && source.NumberFormatId != 0 && !source.IsBuiltInNumberFormat)) {
            return false;
        }

        string? fontName = workbook.GetFont(source.FontIndex)?.Name;
        return string.IsNullOrWhiteSpace(fontName) || !ExcelTextValidation.FindUnpairedSurrogate(fontName!).HasValue;
    }

    internal uint GetOrCreateLegacyCellFormat(LegacyXlsWorkbook workbook, LegacyXlsCellFormat source) =>
        DeriveCellFormat(0U, format => ApplyLegacyCellFormat(format, workbook, source));

    internal uint GetOrCreateLegacyCellStyleFormat(LegacyXlsWorkbook workbook, LegacyXlsCellFormat source) {
        EnsureStylePrimitives();
        OfficeXmlNode format = CloneCellFormat(0U);
        ApplyLegacyCellFormat(format, workbook, source);
        OrderStyleAttributes(format, FormatAttributes);
        return FindOrAppend(GetOrAddCollection("cellStyleXfs"), "xf", format);
    }

    internal OfficeXmlNode GetOrCreateImportedNamedStyle(string name, uint formatId) {
        EnsureStylePrimitives();
        OfficeXmlNode styles = GetOrAddCollection("cellStyles");
        OfficeXmlNode style = FindNamedStyle(styles, name);
        if (style.IsNone) {
            style = styles.InsertBefore(styles.CreateElement(Spreadsheet, "cellStyle"), TerminalExtension(styles));
            SetEntryCount(styles, "cellStyle");
        }
        style.SetAttribute("name", name);
        style.SetUInt32Attribute("xfId", formatId);
        return style;
    }

    internal bool SetLegacyDefaultFont(LegacyXlsWorkbook workbook) {
        EnsureStylePrimitives();
        OfficeXmlNode fonts = GetOrAddCollection("fonts");
        OfficeXmlNode previous = IndexedEntry(fonts, "font", 0U);

        // The imported font is based on the library defaults, independently of the current font zero.
        OfficeXmlNode font = fonts.CreateElement(Spreadsheet, "font");
        OfficeTheme theme = OfficeTheme.Default;
        AddStyleElement(font, "sz").SetDoubleAttribute("val", theme.TypeScale.Body.ToPoints());
        AddStyleElement(font, "name").SetAttribute("val", theme.Fonts.Body.Family);
        LegacyXlsFont source = workbook.Fonts[0];
        string? color = ResolveLegacyColor(workbook, source.ColorIndex);
        if (HasLegacyFontFacets(source, color)) {
            SetLegacyFontFacets(font, source, color);
        }

        previous.Parent.InsertBefore(font, previous);
        previous.Remove();
        _styleEntries.Remove((fonts, "font"));
        _cellStyleOperations.Clear();
        return true;
    }

    private void ApplyLegacyCellFormat(OfficeXmlNode format, LegacyXlsWorkbook workbook, LegacyXlsCellFormat source) {
        if (source.NumberFormatCode != null && source.NumberFormatId != 0) {
            uint id = source.IsBuiltInNumberFormat ? source.NumberFormatId : CustomNumberFormatId(source.NumberFormatCode);
            format.SetUInt32Attribute("numFmtId", id);
            format.SetBooleanAttribute("applyNumberFormat", true);
        }

        ApplyLegacyFont(format, workbook, source);
        ApplyLegacyFill(format, workbook, source);
        if (source.ApplyAlignment) {
            OfficeXmlNode alignment = GetOrAddImportedAlignment(format);
            SetImportedAlignmentFacets(alignment, ToLegacyHorizontalAlignment(source.HorizontalAlignment),
                ToLegacyVerticalAlignment(source.VerticalAlignment), source.WrapText,
                ToLegacyTextRotation(source.TextRotation), source.Indent, source.ShrinkToFit, ToLegacyReadingOrder(source.ReadingOrder));
        }
        ApplyLegacyBorder(format, workbook, source.Border);
        if (source.ApplyProtection) SetImportedProtection(format, source.Locked, source.FormulaHidden);
        if (source.QuotePrefix) format.SetBooleanAttribute("quotePrefix", true);
        ApplyLegacyCellStyleExtensions(format, workbook, source);
        OfficeXmlNode finalAlignment = StyleCollection(format, "alignment");
        if (finalAlignment.Exists) OrderStyleAttributes(finalAlignment, AlignmentAttributes);
    }

    private void ApplyLegacyFont(OfficeXmlNode format, LegacyXlsWorkbook workbook, LegacyXlsCellFormat source) {
        LegacyXlsFont? font = workbook.GetFont(source.FontIndex);
        if (font == null) return;
        string? color = ResolveLegacyColor(workbook, font.ColorIndex);
        if (!HasLegacyFontFacets(font, color)) return;

        uint id = DerivePrimitive(format, "fonts", "font", "fontId", candidate => SetLegacyFontFacets(candidate, font, color));
        format.SetUInt32Attribute("fontId", id);
        format.SetBooleanAttribute("applyFont", true);
    }

    private static bool HasLegacyFontFacets(LegacyXlsFont font, string? color) =>
        font.Name != null || font.Size.HasValue || color != null || font.Bold || font.Italic || font.Underline || font.Strikeout
        || GetLegacyVerticalTextAlignment(font.Escapement) != null || font.Family != 0 || font.CharacterSet != 1
        || font.Outline || font.Shadow || font.Condense || font.Extend;

    private static void SetLegacyFontFacets(OfficeXmlNode font, LegacyXlsFont source, string? color) =>
        SetImportedFontFacets(font, source.Name, source.Size, color, source.Bold, source.Italic, false, source.Strikeout,
            GetLegacyUnderlineStyle(source.UnderlineStyle)?.ToOpenXmlToken(), GetLegacyVerticalTextAlignment(source.Escapement)?.ToOpenXmlToken(),
            source.Family, source.CharacterSet, source.Outline, source.Shadow, source.Condense, source.Extend);

    internal static void SetImportedFontFacets(
        OfficeXmlNode font, string? fontName, double? fontSize, string? argb, bool? bold, bool? italic,
        bool? underline, bool? strike, string? underlineStyle, string? verticalTextAlignment, byte? family, byte? characterSet,
        bool? outline, bool? shadow, bool? condense, bool? extend) {
        if (!string.IsNullOrWhiteSpace(fontName)) {
            ExcelTextValidation.ThrowIfUnpairedSurrogate(fontName!, nameof(fontName), "Font name");
            SetFontProperty(font, "scheme", false);
            SetFontProperty(font, "name", true, fontName!.Trim());
        }
        if (fontSize is double size && size > 0) SetFontProperty(font, "sz", true, XmlConvert.ToString(size));
        if (!string.IsNullOrWhiteSpace(argb)) {
            OfficeXmlNode color = font.CreateElement(Spreadsheet, "color");
            color.SetAttribute("rgb", argb);
            ReplaceStyleChild(font, "color", color, FontOrder);
        }

        if (bold.HasValue) SetFontProperty(font, "b", bold.Value);
        if (italic.HasValue) SetFontProperty(font, "i", italic.Value);
        if (underlineStyle != null) SetFontProperty(font, "u", underlineStyle != "none", underlineStyle);
        else if (underline.HasValue) SetFontProperty(font, "u", underline.Value);
        if (strike.HasValue) SetFontProperty(font, "strike", strike.Value);
        if (outline.HasValue) SetFontProperty(font, "outline", outline.Value);
        if (shadow.HasValue) SetFontProperty(font, "shadow", shadow.Value);
        if (condense.HasValue) SetFontProperty(font, "condense", condense.Value);
        if (extend.HasValue) SetFontProperty(font, "extend", extend.Value);
        SetFontProperty(font, "vertAlign", verticalTextAlignment != null, verticalTextAlignment);
        if (family is byte familyId) SetFontProperty(font, "family", familyId != 0, familyId.ToString(CultureInfo.InvariantCulture));
        if (characterSet is byte charsetId) SetFontProperty(font, "charset", charsetId != 1, charsetId.ToString(CultureInfo.InvariantCulture));
    }

    private void ApplyLegacyFill(OfficeXmlNode format, LegacyXlsWorkbook workbook, LegacyXlsCellFormat source) {
        string? pattern = ToLegacyFillPattern(source.FillPattern);
        if (pattern == null) return;
        string? foreground = ResolveLegacyColor(workbook, source.FillForegroundColorIndex);
        string? background = ResolveLegacyColor(workbook, source.FillBackgroundColorIndex);
        if (foreground == null && background == null) return;

        OfficeXmlNode fill = CreateImportedFill(pattern, foreground, source.FillPattern == 1 && foreground != null ? foreground : background);
        format.SetUInt32Attribute("fillId", FindOrAppend(GetOrAddCollection("fills"), "fill", fill));
        format.SetBooleanAttribute("applyFill", true);
    }

    private OfficeXmlNode CreateImportedFill(string pattern, string? foreground, string? background) {
        OfficeXmlNode fill = Root.CreateElement(Spreadsheet, "fill");
        OfficeXmlNode patternFill = AddStyleElement(fill, "patternFill");
        patternFill.SetAttribute("patternType", pattern);
        if (!string.IsNullOrWhiteSpace(foreground)) AddStyleElement(patternFill, "fgColor").SetAttribute("rgb", foreground);
        if (!string.IsNullOrWhiteSpace(background)) AddStyleElement(patternFill, "bgColor").SetAttribute("rgb", background);
        return fill;
    }

    private static OfficeXmlNode GetOrAddImportedAlignment(OfficeXmlNode format) {
        format.SetBooleanAttribute("applyAlignment", true);
        OfficeXmlNode alignment = StyleCollection(format, "alignment");
        return alignment.Exists ? alignment : format.AddOrdered(Spreadsheet, "alignment", FormatOrder);
    }

    internal static void SetImportedAlignmentFacets(
        OfficeXmlNode alignment, string? horizontal, string? vertical, bool? wrapText,
        uint? textRotation, uint? indent, bool? shrinkToFit, uint? readingOrder) {
        if (horizontal != null) alignment.SetAttribute("horizontal", horizontal);
        if (vertical != null) alignment.SetAttribute("vertical", vertical);
        if (wrapText.HasValue) alignment.SetBooleanAttribute("wrapText", wrapText.Value);
        if (textRotation.HasValue) alignment.SetUInt32Attribute("textRotation", textRotation.Value);
        if (indent.HasValue) alignment.SetUInt32Attribute("indent", indent.Value);
        if (shrinkToFit.HasValue) alignment.SetBooleanAttribute("shrinkToFit", shrinkToFit.Value);
        if (readingOrder.HasValue) alignment.SetUInt32Attribute("readingOrder", readingOrder.Value);
    }

    private void ApplyLegacyBorder(OfficeXmlNode format, LegacyXlsWorkbook workbook, LegacyXlsBorder? source) {
        if (source == null) return;
        uint id = DerivePrimitive(format, "borders", "border", "borderId", border => {
            SetLegacyBorderSide(border, "left", workbook, source.LeftStyle, source.LeftColorIndex);
            SetLegacyBorderSide(border, "right", workbook, source.RightStyle, source.RightColorIndex);
            SetLegacyBorderSide(border, "top", workbook, source.TopStyle, source.TopColorIndex);
            SetLegacyBorderSide(border, "bottom", workbook, source.BottomStyle, source.BottomColorIndex);
            if ((source.DiagonalUp || source.DiagonalDown)
                && SetLegacyBorderSide(border, "diagonal", workbook, source.DiagonalStyle, source.DiagonalColorIndex)) {
                SetImportedBorderDiagonals(border, source.DiagonalUp, source.DiagonalDown);
            }
        });
        format.SetUInt32Attribute("borderId", id);
        format.SetBooleanAttribute("applyBorder", true);
    }

    private static bool SetLegacyBorderSide(OfficeXmlNode border, string side, LegacyXlsWorkbook workbook, byte style, ushort colorIndex) {
        string? token = ToLegacyBorderStyle(style);
        if (token == null) return false;
        string? color = ResolveLegacyColor(workbook, colorIndex);
        SetBorderSide(border, side, token, color == null ? null : new ExcelStyleColor("rgb", color));
        return true;
    }

    private static void SetImportedBorderDiagonals(OfficeXmlNode border, bool diagonalUp, bool diagonalDown) {
        border.SetBooleanAttribute("diagonalUp", diagonalUp);
        border.SetBooleanAttribute("diagonalDown", diagonalDown);
    }

    private static void SetImportedProtection(OfficeXmlNode format, bool locked, bool hidden) {
        OfficeXmlNode protection = format.CreateElement(Spreadsheet, "protection");
        protection.SetBooleanAttribute("locked", locked);
        protection.SetBooleanAttribute("hidden", hidden);
        ReplaceStyleChild(format, "protection", protection, FormatOrder);
        format.SetBooleanAttribute("applyProtection", true);
    }

    private void ApplyLegacyCellStyleExtensions(OfficeXmlNode candidate, LegacyXlsWorkbook workbook, LegacyXlsCellFormat format) {
        LegacyXlsCellFormat? directFormat = workbook.GetCellFormat(format.StyleIndex);
        foreach (LegacyXlsCellStyleExtension extension in workbook.CellStyleExtensions.Where(extension => extension.HasProjectableFormatting)) {
            bool appliesToDirectFormat = extension.AppliesToFormatIndex(format.StyleIndex);
            bool appliesToParentFormat = !appliesToDirectFormat
                && !format.IsStyle
                && format.ParentStyleIndex != format.StyleIndex
                && extension.AppliesToFormatIndex(format.ParentStyleIndex);
            if (!appliesToDirectFormat && !appliesToParentFormat) continue;

            foreach (LegacyXlsCellStyleExtensionProperty property in extension.Properties) {
                if (appliesToParentFormat && !ShouldApplyInheritedLegacyCellStyleExtensionProperty(property, directFormat ?? format)) continue;
                ApplyLegacyCellStyleExtensionProperty(candidate, workbook, property);
            }
        }
    }

    private static bool ShouldApplyInheritedLegacyCellStyleExtensionProperty(
        LegacyXlsCellStyleExtensionProperty property,
        LegacyXlsCellFormat directFormat) {
        return GetLegacyCellStyleExtensionFacet(property) switch {
            LegacyCellStyleExtensionFacet.Font => !directFormat.ApplyFont,
            LegacyCellStyleExtensionFacet.Fill => !directFormat.ApplyFill,
            LegacyCellStyleExtensionFacet.Border => !directFormat.ApplyBorder,
            LegacyCellStyleExtensionFacet.Alignment => !directFormat.ApplyAlignment,
            _ => true
        };
    }

    private static LegacyCellStyleExtensionFacet GetLegacyCellStyleExtensionFacet(LegacyXlsCellStyleExtensionProperty property) {
        if (property.UsesStyleXfPropMapping) {
            return property.PropertyType switch {
                0x0000 or 0x0001 or 0x0002 => LegacyCellStyleExtensionFacet.Fill,
                0x0005 or 0x0025 => LegacyCellStyleExtensionFacet.Font,
                0x0006 or 0x0007 or 0x0008 or 0x0009 or 0x000A => LegacyCellStyleExtensionFacet.Border,
                0x0012 => LegacyCellStyleExtensionFacet.Alignment,
                _ => LegacyCellStyleExtensionFacet.Other
            };
        }

        return property.PropertyType switch {
            0x0004 or 0x0005 => LegacyCellStyleExtensionFacet.Fill,
            0x0007 or 0x0008 or 0x0009 or 0x000A or 0x000B => LegacyCellStyleExtensionFacet.Border,
            0x000D or 0x000E => LegacyCellStyleExtensionFacet.Font,
            0x000F => LegacyCellStyleExtensionFacet.Alignment,
            _ => LegacyCellStyleExtensionFacet.Other
        };
    }

    private enum LegacyCellStyleExtensionFacet {
        Other,
        Font,
        Fill,
        Border,
        Alignment
    }

    private void ApplyLegacyCellStyleExtensionProperty(
        OfficeXmlNode candidate,
        LegacyXlsWorkbook workbook,
        LegacyXlsCellStyleExtensionProperty property) {
        if (property.UsesStyleXfPropMapping) {
            ApplyLegacyStyleXfProperty(candidate, workbook, property);
            return;
        }

        switch (property.PropertyType) {
            case 0x0004:
                ApplyLegacyFillExtensionColor(candidate, workbook, property, foreground: true);
                break;
            case 0x0005:
                ApplyLegacyFillExtensionColor(candidate, workbook, property, foreground: false);
                break;
            case 0x0007:
                ApplyLegacyBorderExtensionColor(candidate, workbook, property, "top");
                break;
            case 0x0008:
                ApplyLegacyBorderExtensionColor(candidate, workbook, property, "bottom");
                break;
            case 0x0009:
                ApplyLegacyBorderExtensionColor(candidate, workbook, property, "left");
                break;
            case 0x000A:
                ApplyLegacyBorderExtensionColor(candidate, workbook, property, "right");
                break;
            case 0x000B:
                ApplyLegacyBorderExtensionColor(candidate, workbook, property, "diagonal");
                break;
            case 0x000D:
                ApplyLegacyFontExtensionColor(candidate, workbook, property);
                break;
            case 0x000E:
                ApplyLegacyFontScheme(candidate, property);
                break;
            case 0x000F:
                ApplyLegacyExtensionIndent(candidate, property);
                break;
        }
    }

    private void ApplyLegacyStyleXfProperty(
        OfficeXmlNode candidate,
        LegacyXlsWorkbook workbook,
        LegacyXlsCellStyleExtensionProperty property) {
        switch (property.PropertyType) {
            case 0x0000:
                ApplyLegacyFillExtensionPattern(candidate, property);
                break;
            case 0x0001:
                ApplyLegacyFillExtensionColor(candidate, workbook, property, foreground: true);
                break;
            case 0x0002:
                ApplyLegacyFillExtensionColor(candidate, workbook, property, foreground: false);
                break;
            case 0x0005:
                ApplyLegacyFontExtensionColor(candidate, workbook, property);
                break;
            case 0x0006:
                ApplyLegacyBorderExtension(candidate, workbook, property, "top");
                break;
            case 0x0007:
                ApplyLegacyBorderExtension(candidate, workbook, property, "bottom");
                break;
            case 0x0008:
                ApplyLegacyBorderExtension(candidate, workbook, property, "left");
                break;
            case 0x0009:
                ApplyLegacyBorderExtension(candidate, workbook, property, "right");
                break;
            case 0x000A:
                ApplyLegacyBorderExtension(candidate, workbook, property, "diagonal");
                break;
            case 0x0012:
                ApplyLegacyExtensionIndent(candidate, property);
                break;
            case 0x0025:
                ApplyLegacyFontScheme(candidate, property);
                break;
        }
    }

    private void ApplyLegacyFontExtensionColor(OfficeXmlNode candidate, LegacyXlsWorkbook workbook, LegacyXlsCellStyleExtensionProperty property) {
        OfficeXmlNode color = CreateLegacyExtensionColor(candidate, "color", workbook, property);
        if (color.IsNone) return;
        uint id = DerivePrimitive(candidate, "fonts", "font", "fontId", font => ReplaceStyleChild(font, "color", color, FontOrder));
        candidate.SetUInt32Attribute("fontId", id);
        candidate.SetBooleanAttribute("applyFont", true);
    }

    private void ApplyLegacyFontScheme(OfficeXmlNode candidate, LegacyXlsCellStyleExtensionProperty property) {
        string? scheme = property.NumericValue switch {
            0x0001 => "major",
            0x0002 => "minor",
            _ => null
        };
        uint id = DerivePrimitive(candidate, "fonts", "font", "fontId", font => SetFontProperty(font, "scheme", scheme != null, scheme));
        candidate.SetUInt32Attribute("fontId", id);
        candidate.SetBooleanAttribute("applyFont", true);
    }

    private void ApplyLegacyFillExtensionPattern(OfficeXmlNode candidate, LegacyXlsCellStyleExtensionProperty property) {
        if (!property.NumericValue.HasValue) return;
        string? pattern = ToLegacyFillPattern(checked((byte)property.NumericValue.Value));
        if (pattern == null) return;

        ApplyLegacyFillVariant(candidate, fill => {
            OfficeXmlNode patternFill = StyleCollection(fill, "patternFill");
            if (patternFill.IsNone) patternFill = AddStyleElement(fill, "patternFill");
            patternFill.SetAttribute("patternType", pattern);
        });
    }

    private void ApplyLegacyFillExtensionColor(
        OfficeXmlNode candidate, LegacyXlsWorkbook workbook, LegacyXlsCellStyleExtensionProperty property, bool foreground) {
        string name = foreground ? "fgColor" : "bgColor";
        OfficeXmlNode color = CreateLegacyExtensionColor(candidate, name, workbook, property);
        if (color.IsNone) return;

        ApplyLegacyFillVariant(candidate, fill => {
            OfficeXmlNode pattern = StyleCollection(fill, "patternFill");
            if (pattern.IsNone) {
                pattern = AddStyleElement(fill, "patternFill");
                pattern.SetAttribute("patternType", "solid");
            }
            ReplaceStyleChild(pattern, name, color, PatternColorOrder);
        });
    }

    private void ApplyLegacyFillVariant(OfficeXmlNode candidate, Action<OfficeXmlNode> edit) {
        uint id = DerivePrimitive(candidate, "fills", "fill", "fillId", edit);
        candidate.SetUInt32Attribute("fillId", id);
        candidate.SetBooleanAttribute("applyFill", true);
    }

    private void ApplyLegacyBorderExtensionColor(
        OfficeXmlNode candidate, LegacyXlsWorkbook workbook, LegacyXlsCellStyleExtensionProperty property, string side) {
        OfficeXmlNode color = CreateLegacyExtensionColor(candidate, "color", workbook, property);
        if (color.Exists) ApplyLegacyBorderVariant(candidate, side, color, style: null);
    }

    private void ApplyLegacyBorderExtension(
        OfficeXmlNode candidate, LegacyXlsWorkbook workbook, LegacyXlsCellStyleExtensionProperty property, string side) {
        if (!property.BorderStyle.HasValue) return;
        OfficeXmlNode color = CreateLegacyExtensionColor(candidate, "color", workbook, property);
        if (color.IsNone) return;
        string? style = ToLegacyBorderStyle(checked((byte)property.BorderStyle.Value));
        if (style != null) ApplyLegacyBorderVariant(candidate, side, color, style);
    }

    private void ApplyLegacyBorderVariant(OfficeXmlNode candidate, string side, OfficeXmlNode color, string? style) {
        uint id = DerivePrimitive(candidate, "borders", "border", "borderId", border => {
            OfficeXmlNode borderSide = StyleCollection(border, side);
            if (style != null) {
                if (borderSide.IsNone) borderSide = border.AddOrdered(Spreadsheet, side, BorderOrder);
                borderSide.SetAttribute("style", style);
            }

            if (!borderSide.HasAttribute("style")) return;
            foreach (OfficeXmlNode existing in StyleChildren(borderSide, "color").ToArray()) existing.Remove();
            borderSide.Append(color);
        });
        candidate.SetUInt32Attribute("borderId", id);
        candidate.SetBooleanAttribute("applyBorder", true);
    }

    private static void ApplyLegacyExtensionIndent(OfficeXmlNode candidate, LegacyXlsCellStyleExtensionProperty property) {
        if (property.NumericValue is ushort indent) GetOrAddImportedAlignment(candidate).SetUInt32Attribute("indent", indent);
    }

    private static OfficeXmlNode CreateLegacyExtensionColor(
        OfficeXmlNode context, string name, LegacyXlsWorkbook workbook, LegacyXlsCellStyleExtensionProperty property) {
        if (!property.ColorType.HasValue || property.ColorValue is not uint value) return default;
        ExcelStyleColor color;
        switch (property.ColorType.Value) {
            case 0x0001:
                if (value > ushort.MaxValue) return default;
                string? indexed = ResolveLegacyColor(workbook, (ushort)value);
                if (string.IsNullOrWhiteSpace(indexed)) return default;
                color = new ExcelStyleColor("rgb", indexed!);
                break;
            case 0x0002:
                color = new ExcelStyleColor("rgb", ToLegacyExtensionArgb(value));
                break;
            case 0x0003:
                uint? theme = value switch {
                    0 => 1U,
                    1 => 0U,
                    2 => 3U,
                    3 => 2U,
                    >= 4 and <= 11 => value,
                    _ => null
                };
                if (!theme.HasValue) return default;
                color = new ExcelStyleColor("theme", theme.Value.ToString(CultureInfo.InvariantCulture));
                break;
            default:
                return default;
        }

        OfficeXmlNode element = context.CreateElement(Spreadsheet, name);
        element.SetAttribute(color.Attribute, color.Value);
        double tint = OfficeRounding.Round(property.ColorTintShade.GetValueOrDefault() / 32767D, 5, MidpointRounding.AwayFromZero);
        if (Math.Abs(tint) > double.Epsilon) element.SetDoubleAttribute("tint", tint);
        return element;
    }

    private static string ToLegacyExtensionArgb(uint longRgba) {
        byte red = (byte)(longRgba & 0xff);
        byte green = (byte)((longRgba >> 8) & 0xff);
        byte blue = (byte)((longRgba >> 16) & 0xff);
        byte alpha = (byte)((longRgba >> 24) & 0xff);
        return string.Concat(
            alpha.ToString("X2", CultureInfo.InvariantCulture),
            red.ToString("X2", CultureInfo.InvariantCulture),
            green.ToString("X2", CultureInfo.InvariantCulture),
            blue.ToString("X2", CultureInfo.InvariantCulture));
    }

    private static string? ToLegacyHorizontalAlignment(byte alignment) {
        return alignment switch {
            1 => "left",
            2 => "center",
            3 => "right",
            4 => "fill",
            5 => "justify",
            6 => "centerContinuous",
            7 => "distributed",
            _ => null
        };
    }

    private static string? ToLegacyVerticalAlignment(byte alignment) {
        return alignment switch {
            0 => "top",
            1 => "center",
            2 => "bottom",
            3 => "justify",
            4 => "distributed",
            _ => null
        };
    }

    private static uint? ToLegacyTextRotation(byte rotation) {
        return rotation <= 180 || rotation == 255 ? rotation : null;
    }

    private static uint? ToLegacyReadingOrder(byte readingOrder) {
        return readingOrder <= 2 ? readingOrder : null;
    }

    private static string? ToLegacyBorderStyle(byte style) {
        return style switch {
            1 => "thin",
            2 => "medium",
            3 => "dashed",
            4 => "dotted",
            5 => "thick",
            6 => "double",
            7 => "hair",
            8 => "mediumDashed",
            9 => "dashDot",
            10 => "mediumDashDot",
            11 => "dashDotDot",
            12 => "mediumDashDotDot",
            13 => "slantDashDot",
            _ => null
        };
    }

    internal static OfficeTextBaseline? GetLegacyVerticalTextAlignment(LegacyXlsFontEscapement escapement) {
        return escapement == LegacyXlsFontEscapement.Superscript
            ? OfficeTextBaseline.Superscript
            : escapement == LegacyXlsFontEscapement.Subscript
                ? OfficeTextBaseline.Subscript
                : null;
    }

    internal static OfficeTextDecorationStyle? GetLegacyUnderlineStyle(byte underlineStyle) {
        return underlineStyle switch {
            0x01 => OfficeTextDecorationStyle.Single,
            0x02 => OfficeTextDecorationStyle.Double,
            0x21 => OfficeTextDecorationStyle.SingleAccounting,
            0x22 => OfficeTextDecorationStyle.DoubleAccounting,
            _ => null
        };
    }

    private static string? ToLegacyFillPattern(byte pattern) {
        return pattern switch {
            1 => "solid",
            2 => "mediumGray",
            3 => "darkGray",
            4 => "lightGray",
            5 => "darkHorizontal",
            6 => "darkVertical",
            7 => "darkDown",
            8 => "darkUp",
            9 => "darkGrid",
            10 => "darkTrellis",
            11 => "lightHorizontal",
            12 => "lightVertical",
            13 => "lightDown",
            14 => "lightUp",
            15 => "lightGrid",
            16 => "lightTrellis",
            17 => "gray125",
            18 => "gray0625",
            _ => null
        };
    }

    private static string? ResolveLegacyColor(LegacyXlsWorkbook workbook, ushort colorIndex) =>
        workbook.TryResolveColor(colorIndex, out string? color) ? color : null;

    internal bool SetImportedTableStyles(
        LegacyXlsTableStyleCollection? collection, IReadOnlyList<LegacyXlsTableStyle> styles, CancellationToken cancellationToken) {
        OfficeXmlNode tableStyles = GetOrAddCollection("tableStyles");
        if (!string.IsNullOrWhiteSpace(collection?.DefaultTableStyleName)) {
            tableStyles.SetAttribute("defaultTableStyle", collection!.DefaultTableStyleName);
        }
        if (!string.IsNullOrWhiteSpace(collection?.DefaultPivotStyleName)) {
            tableStyles.SetAttribute("defaultPivotStyle", collection!.DefaultPivotStyleName);
        }

        foreach (OfficeXmlNode previous in StyleChildren(tableStyles, "tableStyle").ToArray()) previous.Remove();
        foreach (LegacyXlsTableStyle source in styles) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeXmlNode tableStyle = CreateImportedTableStyle(tableStyles, source, cancellationToken);
            if (tableStyle.Exists) tableStyles.InsertBefore(tableStyle, TerminalExtension(tableStyles));
        }
        SetEntryCount(tableStyles, "tableStyle");
        return true;
    }

    private static OfficeXmlNode CreateImportedTableStyle(
        OfficeXmlNode tableStyles, LegacyXlsTableStyle source, CancellationToken cancellationToken) {
        if (string.IsNullOrWhiteSpace(source.Name)) return default;

        OfficeXmlNode tableStyle = tableStyles.CreateElement(Spreadsheet, "tableStyle");
        tableStyle.SetAttribute("name", source.Name);
        tableStyle.SetBooleanAttribute("pivot", source.AppliesToPivotTables);
        tableStyle.SetBooleanAttribute("table", source.AppliesToTables);
        foreach (LegacyXlsTableStyleElement sourceElement in source.Elements) {
            cancellationToken.ThrowIfCancellationRequested();
            string? elementType = ToImportedTableStyleElementType(sourceElement.ElementType);
            if (elementType == null) return default;

            OfficeXmlNode element = AddStyleElement(tableStyle, "tableStyleElement");
            element.SetAttribute("type", elementType);
            if (sourceElement.StripeSize != 0) element.SetUInt32Attribute("size", sourceElement.StripeSize);
            element.SetUInt32Attribute("dxfId", sourceElement.DifferentialFormatIndex);
        }
        tableStyle.SetUInt32Attribute("count", checked((uint)source.Elements.Count));
        return tableStyle;
    }

    private static string? ToImportedTableStyleElementType(uint value) => value switch {
        0x00 => "wholeTable",
        0x01 => "headerRow",
        0x02 => "totalRow",
        0x03 => "firstColumn",
        0x04 => "lastColumn",
        0x05 => "firstRowStripe",
        0x06 => "secondRowStripe",
        0x07 => "firstColumnStripe",
        0x08 => "secondColumnStripe",
        0x09 => "firstHeaderCell",
        0x0A => "lastHeaderCell",
        0x0B => "firstTotalCell",
        0x0C => "lastTotalCell",
        0x0D => "firstSubtotalColumn",
        0x0E => "secondSubtotalColumn",
        0x0F => "thirdSubtotalColumn",
        0x10 => "firstSubtotalRow",
        0x11 => "secondSubtotalRow",
        0x12 => "thirdSubtotalRow",
        0x13 => "blankRow",
        0x14 => "firstColumnSubheading",
        0x15 => "secondColumnSubheading",
        0x16 => "thirdColumnSubheading",
        0x17 => "firstRowSubheading",
        0x18 => "secondRowSubheading",
        0x19 => "thirdRowSubheading",
        0x1A => "pageFieldLabels",
        0x1B => "pageFieldValues",
        _ => null
    };
}
