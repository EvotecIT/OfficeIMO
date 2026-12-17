using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    internal sealed partial class ExcelStylesheet {
        private static readonly string[] FontChildren = {
            "b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign", "sz", "color", "name", "family", "charset", "scheme"
        };
        private static readonly OfficeXmlChildOrder FontOrder = new(
            Enumerable.Repeat(Spreadsheet, FontChildren.Length).ToArray(), FontChildren, Enumerable.Range(0, FontChildren.Length).ToArray());
        private static readonly string[] FormatChildren = { "alignment", "protection", "extLst" };
        private static readonly OfficeXmlChildOrder FormatOrder = new(
            Enumerable.Repeat(Spreadsheet, FormatChildren.Length).ToArray(), FormatChildren, Enumerable.Range(0, FormatChildren.Length).ToArray());

        internal bool RemoveNamedStyle(string name) {
            OfficeXmlNode table = StyleCollection(Root, "cellStyles");
            OfficeXmlNode style = FindNamedStyle(table, name);
            if (style.IsNone) return false;
            if (style.HasAttribute("builtinId")) throw new InvalidOperationException($"Built-in named style '{name}' cannot be removed.");
            style.Remove();
            SetEntryCount(table, "cellStyle");
            return true;
        }

        internal ExcelNamedStyleInfo DefineNamedStyle(string name, uint cellFormatIndex, bool hidden) {
            EnsureNamedStyleContainers();
            OfficeXmlNode formats = StyleCollection(Root, "cellXfs");
            OfficeXmlNode source = EntryAt(formats, "xf", cellFormatIndex);
            if (source.IsNone) source = StyleChildren(formats, "xf").First();
            return DefineNamedStyle(name, hidden, source.Clone());
        }

        internal ExcelNamedStyleInfo DefineNamedStyle(string name, ExcelStyleDefinition definition, bool hidden, OfficeTheme? theme) {
            EnsureStylePrimitives();
            OfficeXmlNode format = CloneStyleForEdit(StyleChildren(StyleCollection(Root, "cellXfs"), "xf").First());
            OfficeXmlNode fonts = StyleCollection(Root, "fonts");
            OfficeXmlNode baseFont = EntryAt(fonts, "font", format.UInt32Attribute("fontId") ?? 0U);
            OfficeXmlNode font = baseFont.IsNone ? fonts.CreateElement(Spreadsheet, "font") : CloneStyleForEdit(baseFont);
            SetFontChild(font, "b", definition.Bold, null);
            SetFontChild(font, "i", definition.Italic, null);
            SetFontChild(font, "u", definition.UnderlineStyle is { } underline && underline != OfficeTextDecorationStyle.None,
                definition.UnderlineStyle?.ToOpenXmlToken());
            if (definition.FontFamily is string family) {
                ExcelStylesheet.StyleCollection(font, "scheme").Remove();
                SetFontChild(font, "name", true, family);
            }
            if (definition.FontSize is { } size) SetFontChild(font, "sz", true, System.Xml.XmlConvert.ToString(size.ToPoints()));
            if (definition.Color is { } color) {
                foreach (OfficeXmlNode existing in StyleChildren(font, "color").ToList()) existing.Remove();
                font.InsertOrdered(CreateStyleColor("color", ExcelStyleColor.From(color, theme)), FontOrder);
            }
            format.SetUInt32Attribute("fontId", FindOrAppend(fonts, "font", font));
            format.SetBooleanAttribute("applyFont", true);
            ApplyDefinitionFormatting(format, definition, theme);
            if (definition.NumberFormat is string code) {
                format.SetUInt32Attribute("numFmtId", CustomNumberFormatId(code));
                format.SetBooleanAttribute("applyNumberFormat", true);
            }
            return DefineNamedStyle(name, hidden, format);
        }

        /// <summary>
        /// Writes the fill, borders, alignment and protection of a style definition onto a cell or style format,
        /// sharing fill and border entries that already exist. Fonts and number formats stay with the caller, because
        /// named styles and the tabular writer derive them differently.
        /// </summary>
        internal void ApplyDefinitionFormatting(OfficeXmlNode format, ExcelStyleDefinition definition, OfficeTheme? theme) {
            if (definition.HasFill) {
                OfficeXmlNode fill;
                ExcelStyleColor? background = definition.BackgroundColor is { } color ? ExcelStyleColor.From(color, theme) : null;
                if (definition.FillPattern is { } pattern && pattern != ExcelPatternType.Solid) {
                    ExcelStyleColor? foreground = definition.PatternColor is { } patternColor ? ExcelStyleColor.From(patternColor, theme) : null;
                    fill = PatternFill(pattern.ToOpenXmlToken(), foreground, background);
                } else {
                    fill = SolidFill(background!.Value);
                }
                format.SetUInt32Attribute("fillId", FindOrAppend(GetOrAddCollection("fills"), "fill", fill));
                format.SetBooleanAttribute("applyFill", true);
            }
            if (definition.HasBorder) {
                OfficeXmlNode border = CreateStyleCandidate("border");
                if (definition.DiagonalBorder.HasValue) {
                    border.SetBooleanAttribute("diagonalUp", definition.DiagonalUp ? true : null);
                    border.SetBooleanAttribute("diagonalDown", definition.DiagonalDown ? true : null);
                }
                foreach (string side in new[] { "left", "right", "top", "bottom", "diagonal" }) AddStyleElement(border, side);
                SetDefinitionBorder(border, "left", definition.LeftBorder, theme);
                SetDefinitionBorder(border, "right", definition.RightBorder, theme);
                SetDefinitionBorder(border, "top", definition.TopBorder, theme);
                SetDefinitionBorder(border, "bottom", definition.BottomBorder, theme);
                SetDefinitionBorder(border, "diagonal", definition.DiagonalBorder, theme);
                format.SetUInt32Attribute("borderId", FindOrAppend(GetOrAddCollection("borders"), "border", border));
                format.SetBooleanAttribute("applyBorder", true);
            }
            if (definition.HasAlignment) {
                StyleCollection(format, "alignment").Remove();
                OfficeXmlNode alignment = format.CreateElement(Spreadsheet, "alignment");
                alignment.SetAttribute("horizontal", definition.HorizontalAlignment?.ToOpenXmlToken());
                alignment.SetAttribute("vertical", definition.VerticalAlignment?.ToOpenXmlToken());
                if (definition.WrapText) alignment.SetBooleanAttribute("wrapText", true);
                SetIndent(alignment, (uint)definition.Indent);
                OrderStyleAttributes(alignment, AlignmentAttributes);
                format.InsertOrdered(alignment, FormatOrder);
                format.SetBooleanAttribute("applyAlignment", true);
            }
            if (definition.HasProtection) {
                StyleCollection(format, "protection").Remove();
                OfficeXmlNode protection = format.CreateElement(Spreadsheet, "protection");
                if (!definition.Locked) protection.SetBooleanAttribute("locked", false);
                if (definition.FormulaHidden) protection.SetBooleanAttribute("hidden", true);
                format.InsertOrdered(protection, FormatOrder);
                format.SetBooleanAttribute("applyProtection", true);
            }
        }

        private static void SetDefinitionBorder(OfficeXmlNode border, string side, ExcelBorderLine? line, OfficeTheme? theme) {
            if (line is not { } value) return;
            SetBorderSide(border, side, value.Style.ToOpenXmlToken(),
                value.Color is { } color ? ExcelStyleColor.From(color, theme) : null);
        }

        private ExcelNamedStyleInfo DefineNamedStyle(string name, bool hidden, OfficeXmlNode replacement) {
            OfficeXmlNode styles = StyleCollection(Root, "cellStyles");
            OfficeXmlNode style = FindNamedStyle(styles, name);
            if (style.HasAttribute("builtinId")) throw new InvalidOperationException($"Built-in named style '{name}' cannot be replaced.");
            OfficeXmlNode table = StyleCollection(Root, "cellStyleXfs");
            replacement.RemoveAttribute("xfId");
            uint formatId;
            OfficeXmlNode previous = default;
            if (style.UInt32Attribute("xfId") is uint existingId) {
                if (StyleChildren(styles, "cellStyle").Any(other => other != style && other.UInt32Attribute("xfId") == existingId))
                    throw new InvalidOperationException($"Named style '{name}' shares its base format with another style and cannot be redefined safely.");
                previous = EntryAt(table, "xf", existingId);
            }
            if (previous.Exists) {
                formatId = style.UInt32Attribute("xfId")!.Value;
                ReplaceAppliedNamedStyleFormats(previous, replacement, formatId);
                previous.Parent.InsertBefore(replacement, previous);
                previous.Remove();
            } else {
                formatId = (uint)StyleChildren(table, "xf").Count();
                table.InsertBefore(replacement, TerminalExtension(table));
                SetEntryCount(table, "xf");
            }
            if (style.IsNone) style = styles.InsertBefore(styles.CreateElement(Spreadsheet, "cellStyle"), TerminalExtension(styles));
            style.SetAttribute("name", name);
            style.SetUInt32Attribute("xfId", formatId);
            style.SetBooleanAttribute("hidden", hidden);
            SetEntryCount(styles, "cellStyle");
            return new ExcelNamedStyleInfo(name, formatId, null, hidden);
        }

        internal uint GetNamedStyleIndex(string name) {
            OfficeXmlNode style = FindNamedStyle(StyleCollection(Root, "cellStyles"), name);
            if (style.UInt32Attribute("xfId") is uint id) {
                OfficeXmlNode format = EntryAt(StyleCollection(Root, "cellStyleXfs"), "xf", id);
                if (format.Exists) {
                    OfficeXmlNode applied = format.Clone();
                    SetAppliedStyleId(applied, id);
                    return FindOrAppend(StyleCollection(Root, "cellXfs"), "xf", applied);
                }
            }
            throw new KeyNotFoundException($"Named style '{name}' was not found.");
        }

        private void ReplaceAppliedNamedStyleFormats(OfficeXmlNode oldStyle, OfficeXmlNode replacement, uint id) {
            OfficeXmlNode previous = oldStyle.Clone();
            SetAppliedStyleId(previous, id);
            OfficeXmlNode table = StyleCollection(Root, "cellXfs");
            foreach (OfficeXmlNode applied in StyleChildren(table, "xf").ToList()) {
                if (!SameEntry(applied, previous)) continue;
                OfficeXmlNode updated = replacement.Clone();
                SetAppliedStyleId(updated, id);
                applied.Parent.InsertBefore(updated, applied);
                applied.Remove();
            }
            _styleEntries.Remove((table, "xf"));
            _cellStyleOperations.Clear();
        }

        private static void SetAppliedStyleId(OfficeXmlNode format, uint id) {
            string[] afterStyleId = { "quotePrefix", "pivotButton", "applyNumberFormat", "applyFont",
                "applyFill", "applyBorder", "applyAlignment", "applyProtection" };
            var values = afterStyleId.Select(name => (Name: name, Value: format.Attribute(name))).ToArray();
            foreach (var item in values) format.RemoveAttribute(item.Name);
            format.SetUInt32Attribute("xfId", id);
            foreach (var item in values) if (item.Value != null) format.SetAttribute(item.Name, item.Value);
        }

        private void EnsureNamedStyleContainers() {
            EnsureDefaultCollection("fonts", "font");
            EnsureDefaultCollection("borders", "border");
            EnsureDefaultCollection("cellStyleXfs", "xf");
            EnsureDefaultCollection("cellXfs", "xf");
            if (StyleCollection(Root, "fills").IsNone) {
                OfficeXmlNode fills = GetOrAddCollection("fills");
                EnsureFill(fills, "none");
                EnsureFill(fills, "gray125");
            }
            if (StyleCollection(Root, "cellStyles").IsNone) {
                OfficeXmlNode styles = GetOrAddCollection("cellStyles");
                OfficeXmlNode normal = styles.Append(styles.CreateElement(Spreadsheet, "cellStyle"));
                normal.SetAttribute("name", "Normal");
                normal.SetUInt32Attribute("xfId", 0);
                normal.SetUInt32Attribute("builtinId", 0);
            }
            SetEntryCount(StyleCollection(Root, "fonts"), "font");
            SetEntryCount(StyleCollection(Root, "fills"), "fill");
            SetEntryCount(StyleCollection(Root, "borders"), "border");
            SetEntryCount(StyleCollection(Root, "cellStyleXfs"), "xf");
            SetEntryCount(StyleCollection(Root, "cellXfs"), "xf");
            SetEntryCount(StyleCollection(Root, "cellStyles"), "cellStyle");
        }

        private static OfficeXmlNode EntryAt(OfficeXmlNode section, string name, uint index) {
            foreach (OfficeXmlNode entry in StyleChildren(section, name)) {
                if (index == 0) return entry;
                index--;
            }
            return default;
        }

        private static OfficeXmlNode FindNamedStyle(OfficeXmlNode table, string name) =>
            StyleChildren(table, "cellStyle").FirstOrDefault(style => string.Equals(style.Attribute("name"), name, StringComparison.OrdinalIgnoreCase));

        private static void SetFontChild(OfficeXmlNode font, string name, bool present, string? value) {
            StyleCollection(font, name).Remove();
            if (!present) return;
            OfficeXmlNode child = font.CreateElement(Spreadsheet, name);
            child.SetAttribute("val", value);
            font.InsertOrdered(child, FontOrder);
        }

        private OfficeXmlNode CreateStyleColor(string name, ExcelStyleColor value) {
            OfficeXmlNode color = Root.CreateElement(Spreadsheet, name);
            color.SetAttribute(value.Attribute, value.Value);
            return color;
        }
    }
}
