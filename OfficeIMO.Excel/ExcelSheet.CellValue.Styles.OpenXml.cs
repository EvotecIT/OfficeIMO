using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private WorkbookPart? _knownStylesOwner;
        private WorkbookStylesPart? _knownStylesPart;

        /// <summary>Finding a part walks the relationships of the workbook, which is too slow to repeat per cell.</summary>
        private WorkbookStylesPart? GetKnownStylesPart() {
            WorkbookPart workbookPart = _excelDocument.WorkbookPartRoot;
            // Callers holding the native package can replace the styles part behind the cache.
            if (_excelDocument.IsOpenXmlDocumentExposed) return workbookPart.WorkbookStylesPart;
            if (_knownStylesPart == null || !ReferenceEquals(_knownStylesOwner, workbookPart)) {
                _knownStylesOwner = workbookPart;
                _knownStylesPart = workbookPart.WorkbookStylesPart;
            }
            return _knownStylesPart;
        }

        // Keep the identity of the attached table until all writers and rollbacks use the owned transaction.
        private object? GetAttachedCellFormatIdentity() => FindCellFormatsElement(GetKnownStylesPart()?.Stylesheet);

        private static OpenXmlCompositeElement? FindCellFormatsElement(Stylesheet? stylesheet) =>
            ExcelStylesheet.StyleCollection(OfficeXmlNode.FromSdk(stylesheet), "cellXfs").SdkElement as OpenXmlCompositeElement;

        private static IEnumerable<CellFormat> EnumerateCellFormats(OpenXmlCompositeElement formats) {
            foreach (OfficeXmlNode entry in ExcelStylesheet.StyleChildren(OfficeXmlNode.FromSdk(formats), "xf")) {
                if (entry.SdkElement is OpenXmlElement sdk) yield return sdk as CellFormat ?? new CellFormat(sdk.OuterXml);
            }
        }

        private static void SetCellFormatCount(OpenXmlCompositeElement formats, uint count) =>
            OfficeXmlNode.FromSdk(formats).SetUInt32Attribute("count", count);

        private static CellFormat GetBaseCellFormat(Stylesheet stylesheet, uint styleIndex) =>
            FindCellFormat(stylesheet, styleIndex) is { } baseFormat
                ? (CellFormat)baseFormat.CloneNode(true)
                : new CellFormat { NumberFormatId = 0U, FontId = 0U, FillId = 0U, BorderId = 0U, FormatId = 0U };

        /// <summary>
        /// Returns the stylesheet's own cell format at <paramref name="styleIndex"/>, or null when there is none.
        /// The element is live: callers that change a format clone it first (<see cref="GetBaseCellFormat"/>).
        /// </summary>
        private static CellFormat? FindCellFormat(Stylesheet stylesheet, uint styleIndex) {
            if (BatchFor(stylesheet) is { } batch) {
                return batch.CellFormat(styleIndex);
            }

            OpenXmlCompositeElement? cellFormats = FindCellFormatsElement(stylesheet);
            if (cellFormats == null || styleIndex > int.MaxValue) {
                return null;
            }

            int remaining = (int)styleIndex;
            foreach (CellFormat format in EnumerateCellFormats(cellFormats)) {
                if (remaining-- == 0) {
                    return format;
                }
            }

            return null;
        }

        /// <summary>
        /// Gives <paramref name="cell"/> the format <paramref name="derive"/> derives from its current one and saves
        /// the stylesheet. The resulting index is remembered per starting format, <paramref name="operation"/> and
        /// <paramref name="argument"/>, so repeating a style resolves without cloning, comparing or saving anything.
        /// </summary>
        private static void ApplyDerivedCellFormat(
            WorkbookStylesPart stylesPart,
            Stylesheet stylesheet,
            Cell cell,
            string operation,
            string? argument,
            Action derive) {
            StyleBatch writer = WriterFor(stylesheet);
            uint baseIndex = cell.StyleIndex?.Value ?? 0U;
            if (writer.TryGetDerivedFormat(baseIndex, operation, argument, out uint index)) {
                cell.StyleIndex = index;
                return;
            }

            derive();
            if (cell.StyleIndex?.Value is uint derived) {
                writer.SetDerivedFormat(baseIndex, operation, argument, derived);
            }
            SaveStylesheet(stylesPart);
        }

        private static void ApplyCellFormatOverride(Stylesheet stylesheet, Cell cell, Action<CellFormat> mutate) {
            var baseFormat = GetWritableBaseCellFormat(stylesheet, cell.StyleIndex?.Value ?? 0U);
            mutate(baseFormat);
            cell.StyleIndex = AppendOrReuseCellFormat(stylesheet, baseFormat);
        }

        private static CellFormat GetWritableBaseCellFormat(Stylesheet stylesheet, uint styleIndex) =>
            WriterFor(stylesheet).CellFormat(styleIndex) is { } format
                ? (CellFormat)format.CloneNode(true)
                : new CellFormat { NumberFormatId = 0U, FontId = 0U, FillId = 0U, BorderId = 0U, FormatId = 0U };

        private static uint GetOrAddCellFormatOverride(
            Dictionary<uint, uint> styleIndexes,
            Stylesheet stylesheet,
            uint baseStyleIndex,
            Action<CellFormat> mutate) {
            if (!styleIndexes.TryGetValue(baseStyleIndex, out uint styleIndex)) {
                var format = GetWritableBaseCellFormat(stylesheet, baseStyleIndex);
                mutate(format);
                styleIndex = AppendOrReuseCellFormat(stylesheet, format);
                styleIndexes.Add(baseStyleIndex, styleIndex);
            }

            return styleIndex;
        }

        private static uint AppendOrReuseCellFormat(Stylesheet stylesheet, CellFormat candidate) =>
            WriterFor(stylesheet).CellFormatIndex(candidate);

        private static uint GetOrCreateFill(Stylesheet stylesheet, Fill candidate) =>
            WriterFor(stylesheet).FillIndex(candidate);

        private static uint GetOrCreateNumberFormatId(Stylesheet stylesheet, string numberFormat) =>
            WriterFor(stylesheet).NumberFormatId(numberFormat);

        private static uint GetOrCreateBorderVariant(Stylesheet stylesheet, uint? baseBorderId, Action<Border> mutate) {
            StyleBatch writer = WriterFor(stylesheet);
            Border? baseBorder = writer.Border(baseBorderId ?? 0U);
            var candidate = baseBorder != null ? (Border)baseBorder.CloneNode(true) : new Border();
            mutate(candidate);
            return writer.BorderIndex(candidate);
        }

        private static uint GetOrCreateFontVariant(Stylesheet stylesheet, uint? baseFontId, Action<DocumentFormat.OpenXml.Spreadsheet.Font> mutate) {
            StyleBatch writer = WriterFor(stylesheet);
            var baseFont = writer.Font(baseFontId ?? 0U);
            var candidate = baseFont != null
                ? (DocumentFormat.OpenXml.Spreadsheet.Font)baseFont.CloneNode(true)
                : new DocumentFormat.OpenXml.Spreadsheet.Font();

            mutate(candidate);
            NormalizeFontChildOrder(candidate);

            return writer.FontIndex(candidate);
        }

        private static uint? GetOptionalValue(UInt32Value? value) {
            return value != null ? value.Value : (uint?)null;
        }

        private static void SetBold(DocumentFormat.OpenXml.Spreadsheet.Font font, bool bold) {
            font.Bold = bold ? new Bold() : null;
        }

        private static void SetItalic(DocumentFormat.OpenXml.Spreadsheet.Font font, bool italic) {
            font.Italic = italic ? new Italic() : null;
        }

        private static void SetUnderline(DocumentFormat.OpenXml.Spreadsheet.Font font, bool underline) {
            font.Underline = underline ? new Underline() : null;
        }

        private static void SetUnderline(DocumentFormat.OpenXml.Spreadsheet.Font font, UnderlineValues? underlineStyle) {
            font.Underline = underlineStyle.HasValue && underlineStyle.Value != UnderlineValues.None
                ? new Underline { Val = underlineStyle.Value }
                : null;
        }

        private static void SetStrike(DocumentFormat.OpenXml.Spreadsheet.Font font, bool strike) {
            font.Strike = strike ? new Strike() : null;
        }

        private static void SetOutline(DocumentFormat.OpenXml.Spreadsheet.Font font, bool outline) {
            font.Outline = outline ? new Outline() : null;
        }

        private static void SetShadow(DocumentFormat.OpenXml.Spreadsheet.Font font, bool shadow) {
            font.Shadow = shadow ? new Shadow() : null;
        }

        private static void SetCondense(DocumentFormat.OpenXml.Spreadsheet.Font font, bool condense) {
            font.Condense = condense ? new Condense() : null;
        }

        private static void SetExtend(DocumentFormat.OpenXml.Spreadsheet.Font font, bool extend) {
            font.Extend = extend ? new Extend() : null;
        }

        private static void SetVerticalTextAlignment(DocumentFormat.OpenXml.Spreadsheet.Font font, VerticalAlignmentRunValues? verticalTextAlignment) {
            font.VerticalTextAlignment = verticalTextAlignment.HasValue
                ? new VerticalTextAlignment { Val = verticalTextAlignment.Value }
                : null;
        }

        private static void SetFontColor(DocumentFormat.OpenXml.Spreadsheet.Font font, string argb) {
            SetFontColorElement(font, new DocumentFormat.OpenXml.Spreadsheet.Color {
                Rgb = argb
            });
        }

        private static void SetFontColorElement(DocumentFormat.OpenXml.Spreadsheet.Font font, DocumentFormat.OpenXml.Spreadsheet.Color color) {
            foreach (DocumentFormat.OpenXml.Spreadsheet.Color existing in font.Elements<DocumentFormat.OpenXml.Spreadsheet.Color>().ToList()) {
                existing.Remove();
            }

            font.AddChild((DocumentFormat.OpenXml.Spreadsheet.Color)color.CloneNode(true), true);
        }

        private static void NormalizeFontChildOrder(DocumentFormat.OpenXml.Spreadsheet.Font font) {
            List<OpenXmlElement> children = font.ChildElements.ToList();
            font.RemoveAllChildren();
            foreach (OpenXmlElement child in children) {
                font.AddChild(NormalizeFontChild(child), true);
            }
        }

        private static OpenXmlElement NormalizeFontChild(OpenXmlElement child) {
            if (child is FontCharSet) {
                return child;
            }

            if (IsSpreadsheetFontElement(child, "charset")
                && byte.TryParse(child.GetAttribute("val", string.Empty).Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out byte characterSet)) {
                return new FontCharSet { Val = characterSet };
            }

            return child;
        }

        private static void SetFontSchemeElement(DocumentFormat.OpenXml.Spreadsheet.Font font, FontSchemeValues? scheme) {
            foreach (FontScheme existing in font.Elements<FontScheme>().ToList()) {
                existing.Remove();
            }

            if (scheme.HasValue) {
                font.AddChild(new FontScheme { Val = scheme.Value }, true);
            }
        }

        private static void SetFontName(DocumentFormat.OpenXml.Spreadsheet.Font font, string fontName) {
            ExcelTextValidation.ThrowIfUnpairedSurrogate(fontName, nameof(fontName), "Font name");
            font.RemoveAllChildren<FontScheme>();
            font.FontName = new FontName {
                Val = fontName.Trim()
            };
        }

        private static void SetFontSize(DocumentFormat.OpenXml.Spreadsheet.Font font, double fontSize) {
            font.FontSize = new FontSize {
                Val = fontSize
            };
        }

        private static void SetFontFamily(DocumentFormat.OpenXml.Spreadsheet.Font font, byte family) {
            font.FontFamilyNumbering = family == 0
                ? null
                : new FontFamilyNumbering { Val = family };
        }

        private static void SetFontCharacterSet(DocumentFormat.OpenXml.Spreadsheet.Font font, byte characterSet) {
            foreach (OpenXmlElement existing in font.ChildElements.Where(child => IsSpreadsheetFontElement(child, "charset")).ToList()) {
                existing.Remove();
            }

            if (characterSet == 1) {
                return;
            }

            font.AddChild(new FontCharSet { Val = characterSet }, true);
        }

        private static bool IsSpreadsheetFontElement(OpenXmlElement element, string localName) {
            return string.Equals(element.LocalName, localName, StringComparison.Ordinal)
                && string.Equals(element.NamespaceUri, "http://schemas.openxmlformats.org/spreadsheetml/2006/main", StringComparison.Ordinal);
        }

        private static string? NormalizeOptionalHexColor(string? hexColor) {
            return string.IsNullOrWhiteSpace(hexColor) ? null : NormalizeHexColor(hexColor!);
        }

        private static void SetDiagonalBorder(Border border, BorderStyleValues style, Color? color, bool diagonalUp, bool diagonalDown) {
            border.DiagonalBorder = CreateBorderSide<DiagonalBorder>(style, color);
            border.DiagonalUp = diagonalUp;
            border.DiagonalDown = diagonalDown;
        }

        private static T CreateBorderSide<T>(BorderStyleValues style, string? argb) where T : BorderPropertiesType, new() =>
            CreateBorderSide<T>(style, string.IsNullOrWhiteSpace(argb) ? null : new Color { Rgb = argb });

        private static T CreateBorderSide<T>(BorderStyleValues style, Color? color) where T : BorderPropertiesType, new() {
            var side = new T { Style = style };
            if (color != null) side.Append((Color)color.CloneNode(true));
            return side;
        }

        /// <summary>
        /// Ensures required default style primitives exist and their counts are consistent.
        /// Excel expects at least 1 Font, 2 Fills (None, Gray125), 1 Border,
        /// 1 CellStyleFormat, and 1 CellFormat present.
        /// </summary>
        private static void EnsureDefaultStylePrimitives(Stylesheet stylesheet) {
            // The primitives are ensured once per index; repeating the sweep for every styled cell
            // only re-enumerates fonts, fills and formats without changing them.
            StyleBatch writer = WriterFor(stylesheet);
            if (writer.PrimitivesEnsured) return;
            EnsureDefaultStylePrimitivesCore(stylesheet);
            writer.PrimitivesEnsured = true;
            writer.MarkModified();
        }

        internal static DocumentFormat.OpenXml.Spreadsheet.Font CreateDefaultFont() {
            OfficeTheme theme = OfficeTheme.Default;
            return new DocumentFormat.OpenXml.Spreadsheet.Font(
                new FontSize { Val = theme.TypeScale.Body.ToPoints() },
                new FontName { Val = theme.Fonts.Body.Family });
        }

        private static void EnsureDefaultStylePrimitivesCore(Stylesheet stylesheet) {
            // Fonts
            if (stylesheet.Fonts == null || !stylesheet.Fonts.Elements<DocumentFormat.OpenXml.Spreadsheet.Font>().Any()) {
                stylesheet.Fonts = new Fonts(CreateDefaultFont());
            } else {
                var defaultFont = stylesheet.Fonts.Elements<DocumentFormat.OpenXml.Spreadsheet.Font>().First();
                defaultFont.FontSize ??= new FontSize { Val = OfficeTheme.Default.TypeScale.Body.ToPoints() };
                defaultFont.FontName ??= new FontName { Val = OfficeTheme.Default.Fonts.Body.Family };
            }
            stylesheet.Fonts.Count = (uint)stylesheet.Fonts.Count();

            // Fills: ensure index 0 = None, index 1 = Gray125
            if (stylesheet.Fills == null) {
                stylesheet.Fills = new Fills();
            }
            var fills = stylesheet.Fills.Elements<Fill>().ToList();
            bool hasNone = fills.Any(f => f.PatternFill?.PatternType?.Value == PatternValues.None);
            bool hasGray = fills.Any(f => f.PatternFill?.PatternType?.Value == PatternValues.Gray125);
            if (!hasNone) {
                stylesheet.Fills.AppendChild(new Fill(new PatternFill { PatternType = PatternValues.None }));
            }
            if (!hasGray) {
                stylesheet.Fills.AppendChild(new Fill(new PatternFill { PatternType = PatternValues.Gray125 }));
            }
            stylesheet.Fills.Count = (uint)stylesheet.Fills.Count();

            // Borders
            if (stylesheet.Borders == null || !stylesheet.Borders.Elements<Border>().Any()) {
                stylesheet.Borders = new Borders(new Border());
            }
            stylesheet.Borders.Count = (uint)stylesheet.Borders.Count();

            // Cell style formats
            if (stylesheet.CellStyleFormats == null || !stylesheet.CellStyleFormats.Elements<CellFormat>().Any()) {
                stylesheet.CellStyleFormats = new CellStyleFormats(new CellFormat {
                    NumberFormatId = 0U,
                    FontId = 0U,
                    FillId = 0U,
                    BorderId = 0U
                });
            }
            stylesheet.CellStyleFormats.Count = (uint)stylesheet.CellStyleFormats.Count();

            // Cell formats
            OpenXmlCompositeElement cellFormats = FindCellFormatsElement(stylesheet) ?? (stylesheet.CellFormats = new CellFormats());
            if (!EnumerateCellFormats(cellFormats).Any()) {
                cellFormats.AppendChild(new CellFormat {
                    NumberFormatId = 0U,
                    FontId = 0U,
                    FillId = 0U,
                    BorderId = 0U,
                    FormatId = 0U
                });
            }
            SetCellFormatCount(cellFormats, (uint)EnumerateCellFormats(cellFormats).Count());

            if (stylesheet.CellStyles == null || !stylesheet.CellStyles.Elements<CellStyle>().Any()) {
                stylesheet.CellStyles = new CellStyles(new CellStyle {
                    Name = "Normal",
                    FormatId = 0U,
                    BuiltinId = 0U
                });
            }
            stylesheet.CellStyles.Count = (uint)stylesheet.CellStyles.Count();

            stylesheet.DifferentialFormats ??= new DifferentialFormats();
            stylesheet.DifferentialFormats.Count = (uint)stylesheet.DifferentialFormats.Count();

            stylesheet.TableStyles ??= new TableStyles {
                DefaultTableStyle = "TableStyleMedium2",
                DefaultPivotStyle = "PivotStyleLight16"
            };
            stylesheet.TableStyles.Count = (uint)stylesheet.TableStyles.Count();

            // Numbering formats count normalization
            if (stylesheet.NumberingFormats != null) {
                stylesheet.NumberingFormats.Count = (uint)stylesheet.NumberingFormats.Count();
            }
        }
    }
}
