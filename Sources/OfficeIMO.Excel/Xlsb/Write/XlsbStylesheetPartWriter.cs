using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>Writes the core BIFF12 formatting collections referenced by normal worksheet cells.</summary>
    internal static class XlsbStylesheetPartWriter {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const int MaximumStyleNameLength = 255;
        private const int MaximumFonts = 0xFFD3;
        private const int MaximumCellFormats = 0xFF96;
        private const int BrtBeginStyleSheet = 278;
        private const int BrtEndStyleSheet = 279;
        private const int BrtBeginFills = 603;
        private const int BrtEndFills = 604;
        private const int BrtBeginFonts = 611;
        private const int BrtEndFonts = 612;
        private const int BrtBeginBorders = 613;
        private const int BrtEndBorders = 614;
        private const int BrtBeginFmts = 615;
        private const int BrtEndFmts = 616;
        private const int BrtBeginCellXfs = 617;
        private const int BrtEndCellXfs = 618;
        private const int BrtBeginStyles = 619;
        private const int BrtEndStyles = 620;
        private const int BrtBeginCellStyleXfs = 626;
        private const int BrtEndCellStyleXfs = 627;
        private const int BrtBeginDxfs = 505;
        private const int BrtEndDxfs = 506;
        private const int BrtFont = 43;
        private const int BrtFmt = 44;
        private const int BrtFill = 45;
        private const int BrtBorder = 46;
        private const int BrtXf = 47;
        private const int BrtStyle = 48;

        /// <summary>Defines style zero even when a new workbook has no explicit formatting.</summary>
        internal static byte[] CreateForNewWorkbook(OfficeXmlNode stylesheet, out int cellFormatCount, long maximumBytes = int.MaxValue,
            IEnumerable<OfficeXmlNode>? additionalFonts = null) =>
            Create(stylesheet.IsNone ? ExcelStylesheet.Parse(Encoding.UTF8.GetBytes(ExcelDocument.CreatedStylesXml(null))).Root : stylesheet,
                out cellFormatCount, maximumBytes, additionalFonts);

        /// <summary>Encodes a generated SpreadsheetML stylesheet without loading the model.</summary>
        internal static byte[] CreateFromMarkup(string stylesheetXml, string? themeXml = null) {
            byte[] bytes = Encoding.UTF8.GetBytes(stylesheetXml);
            OfficeXmlTree tree = OfficeXmlTree.Parse(bytes, bytes.Length, new OfficeXmlNamespaces.Table());
            return ExcelBinaryWriteLoss.WithTheme(themeXml, () => Create(new OfficeXmlNode(tree, tree.Root), out _));
        }

        internal static byte[] Create(OfficeXmlNode stylesheet, out int cellFormatCount, long maximumBytes = int.MaxValue,
            IEnumerable<OfficeXmlNode>? additionalFonts = null) {
            if (stylesheet.IsNone) throw new ArgumentException("The XLSB stylesheet is missing.", nameof(stylesheet));
            ValidateUnsupportedCollections(stylesheet);

            // An empty code under a built-in id says nothing: the built-in format applies.
            List<OfficeXmlNode> numberFormats = Children(Child(stylesheet, "numFmts"), "numFmt")
                .Where(format => !string.IsNullOrEmpty(format.Attribute("formatCode")) || !(XlsbWorkbookMarkup.ReadUInt32(format, "numFmtId") < FirstCustomNumberFormat))
                .Where(HasNativeNumberFormatId).ToList();
            List<OfficeXmlNode> fonts = Children(Child(stylesheet, "fonts"), "font");
            if (additionalFonts != null) fonts.AddRange(additionalFonts);
            RequireItems(fonts, "fonts", MaximumFonts);
            List<OfficeXmlNode> fills = RequireItems(Children(Child(stylesheet, "fills"), "fill"), "fills");
            List<OfficeXmlNode> borders = RequireItems(Children(Child(stylesheet, "borders"), "border"), "borders");
            List<OfficeXmlNode> styleFormats = RequireItems(Children(Child(stylesheet, "cellStyleXfs"), "xf"), "cell style formats");
            List<OfficeXmlNode> cellFormats = RequireItems(Children(Child(stylesheet, "cellXfs"), "xf"), "cell formats", MaximumCellFormats);
            cellFormatCount = cellFormats.Count;

            ValidateCellFormatReferences(styleFormats, fonts.Count, fills.Count, borders.Count, isStyleFormat: true);
            ValidateCellFormatReferences(cellFormats, fonts.Count, fills.Count, borders.Count, isStyleFormat: false, styleFormats.Count);

            using var output = new ExcelMemoryLimitStream(maximumBytes);
            XlsbRecordWriter.Write(output, BrtBeginStyleSheet);
            if (numberFormats.Count > 0) {
                WriteCollection(output, BrtBeginFmts, BrtEndFmts, numberFormats, WriteNumberFormatOrGeneral);
            }
            WriteCollection(output, BrtBeginFonts, BrtEndFonts, fonts, WriteFont);
            WriteCollection(output, BrtBeginFills, BrtEndFills, fills, WriteFill);
            WriteCollection(output, BrtBeginBorders, BrtEndBorders, borders, WriteBorder);
            WriteCollection(output, BrtBeginCellStyleXfs, BrtEndCellStyleXfs, styleFormats,
                (stream, format) => WriteCellFormat(stream, format, isStyleFormat: true));
            WriteCollection(output, BrtBeginCellXfs, BrtEndCellXfs, cellFormats,
                (stream, format) => WriteCellFormat(stream, format, isStyleFormat: false, ParentFormat(format, styleFormats)));
            WriteCellStyles(output, Child(stylesheet, "cellStyles"), styleFormats.Count);
            List<OfficeXmlNode> differentialFormats = DifferentialFormats(stylesheet).ToList();
            WriteCollection(output, BrtBeginDxfs, BrtEndDxfs, differentialFormats, (stream, format) => {
                XlsbGeneratedRecord record = Styles.XlsbDifferentialFormatCodec.CreateRecord(format);
                XlsbRecordWriter.Write(stream, record.Type, record.Payload);
            });
            WriteOptional(output, target => Styles.XlsbStyleExtrasCodec.WriteTableStyles(target, Child(stylesheet, "tableStyles"), differentialFormats.Count),
                target => Styles.XlsbStyleExtrasCodec.WriteTableStyles(target, OfficeXmlNode.None, 0));
            WriteOptional(output, target => Styles.XlsbStyleExtrasCodec.WriteColors(target, Child(stylesheet, "colors")), null);
            WriteOptional(output, target => Styles.XlsbFilterStyleCodec.Write(target, stylesheet), null);
            XlsbRecordWriter.Write(output, BrtEndStyleSheet);
            return output.ToArray();
        }

        private static OfficeXmlNode Child(OfficeXmlNode parent, string name) => ExcelStylesheet.StyleCollection(parent, name);

        private static List<OfficeXmlNode> Children(OfficeXmlNode parent, string name) => ExcelStylesheet.StyleChildren(parent, name).ToList();

        /// <summary>The selected differential-format indexes shared by style encoding and worksheet rule validation.</summary>
        internal static IEnumerable<OfficeXmlNode> DifferentialFormats(OfficeXmlNode stylesheet) =>
            ExcelStylesheet.StyleChildren(Child(stylesheet, "dxfs"), "dxf");

        private static void ValidateUnsupportedCollections(OfficeXmlNode stylesheet) {
            OfficeXmlNode differentialFormats = Child(stylesheet, "dxfs");
            if (!differentialFormats.IsNone
                && (XlsbWorkbookMarkup.UnsupportedAttribute(differentialFormats, new[] { "count" }) != null
                    || ExcelStylesheet.EffectiveStyleChildren(differentialFormats, ValidateDifferentialFormatContainer)
                        .Any(child => !child.Is(Spreadsheet, "dxf")))) {
                throw new NotSupportedException("Native XLSB generation does not encode extensions on the differential formatting collection.");
            }
            foreach (OfficeXmlNode child in ExcelStylesheet.EffectiveStyleChildren(stylesheet)) {
                if (child.LocalName != "extLst") continue;
                foreach (OfficeXmlNode extension in child.Children()) {
                    if (XlsbEditorMarkup.IsIgnorableStyleExtension(extension) || Styles.XlsbFilterStyleCodec.IsStyles(extension)) continue;
                    XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.StyleExtension, null,
                        "Native XLSB generation supports only slicer and timeline styles among the style extensions.");
                }
            }
        }

        /// <summary>
        /// Writes style content that no cell format depends on. When it can't be encoded, a collecting save reports it and
        /// keeps the rest of the formatting.
        /// </summary>
        private static void WriteOptional(Stream output, Action<Stream> write, Action<Stream>? fallback) {
            using var buffer = new MemoryStream();
            if (!XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.StyleExtension, null, () => write(buffer))) {
                buffer.SetLength(0);
                fallback?.Invoke(buffer);
            }
            byte[] bytes = buffer.ToArray();
            output.Write(bytes, 0, bytes.Length);
        }

        private static void ValidateDifferentialFormatContainer(OfficeXmlNode container) {
            if (ExcelBinaryMarkup.HasUnsupportedFormattingCollectionContent(container)) {
                throw new NotSupportedException("Native XLSB generation cannot encode opaque differential format collection content.");
            }
        }

        private static List<OfficeXmlNode> RequireItems(List<OfficeXmlNode> values, string collectionName, int maximumItems = 65_536) {
            if (values.Count == 0) {
                throw new NotSupportedException($"Native XLSB generation requires a non-empty {collectionName} collection.");
            }
            if (values.Count > maximumItems) {
                throw new NotSupportedException($"Native XLSB generation supports at most {maximumItems:N0} {collectionName}.");
            }
            return values;
        }

        private static void ValidateCellFormatReferences(
            IEnumerable<OfficeXmlNode> formats,
            int fontCount,
            int fillCount,
            int borderCount,
            bool isStyleFormat,
            int styleFormatCount = 0) {
            foreach (OfficeXmlNode format in formats) {
                uint fontId = XlsbWorkbookMarkup.ReadUInt32(format, "fontId") ?? 0U;
                uint fillId = XlsbWorkbookMarkup.ReadUInt32(format, "fillId") ?? 0U;
                uint borderId = XlsbWorkbookMarkup.ReadUInt32(format, "borderId") ?? 0U;
                uint parentId = XlsbWorkbookMarkup.ReadUInt32(format, "xfId") ?? 0U;
                if (fontId >= fontCount || fillId >= fillCount || borderId >= borderCount) {
                    throw new NotSupportedException("Native XLSB generation found a cell format with an out-of-range font, fill, or border reference.");
                }
                if (!isStyleFormat && parentId >= styleFormatCount) {
                    throw new NotSupportedException("Native XLSB generation found a cell format with an out-of-range parent style reference.");
                }
            }
        }

        private static void WriteCollection<T>(
            Stream output,
            int beginRecord,
            int endRecord,
            IReadOnlyList<T> items,
            Action<Stream, T> writeItem) {
            WriteUInt32Record(output, beginRecord, checked((uint)items.Count));
            foreach (T item in items) writeItem(output, item);
            XlsbRecordWriter.Write(output, endRecord);
        }

        internal static XlsbGeneratedRecord CreateNumberFormatRecord(OfficeXmlNode value) {
            using var output = new MemoryStream();
            WriteNumberFormat(output, value);
            output.Position = 0;
            var record = XlsbRecordReader.ReadAll(output).Single();
            return new XlsbGeneratedRecord(record.Type, record.Data);
        }

        private const uint FirstCustomNumberFormat = 164U;

        /// <summary>A format that can't be encoded shows its cells as General and is reported; the other formats stay.</summary>
        private static void WriteNumberFormatOrGeneral(Stream output, OfficeXmlNode format) {
            if (XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.NumberFormat, null, () => WriteNumberFormat(output, format))) return;
            WriteNumberFormat(output, XlsbWorkbookMarkup.ReadUInt32(format, "numFmtId")!.Value, "General");
        }

        private static bool HasNativeNumberFormatId(OfficeXmlNode format) {
            if (XlsbWorkbookMarkup.ReadUInt32(format, "numFmtId") <= ushort.MaxValue) return true;
            XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.NumberFormat, null, "Native XLSB generation found an invalid custom number format.");
            return false;
        }

        private static void WriteNumberFormat(Stream output, OfficeXmlNode format) {
            uint id = XlsbWorkbookMarkup.ReadUInt32(format, "numFmtId")
                ?? throw new NotSupportedException("Native XLSB generation requires every custom number format to have an id.");
            string code = format.Attribute("formatCode") ?? string.Empty;
            if (id > ushort.MaxValue || string.IsNullOrEmpty(code) || code.Length > 255) {
                throw new NotSupportedException("Native XLSB generation found an invalid custom number format.");
            }

            WriteNumberFormat(output, id, code);
        }

        private static void WriteNumberFormat(Stream output, uint id, string code) {
            using var payload = new MemoryStream(8 + code.Length * 2);
            WriteUInt16(payload, (ushort)id);
            WriteWideString(payload, code);
            XlsbRecordWriter.Write(output, BrtFmt, payload.ToArray());
        }

        private static void WriteFont(Stream output, OfficeXmlNode font) {
            XlsbGeneratedRecord record = CreateFontRecord(font);
            XlsbRecordWriter.Write(output, record.Type, record.Payload);
        }

        internal static XlsbGeneratedRecord CreateFontRecord(OfficeXmlNode font) =>
            CreateFontRecord(font, forComparison: false);

        internal static XlsbGeneratedRecord CreateFontRecord(OfficeXmlNode font, bool forComparison) {
            string name = Child(font, "name").Attribute("val") ?? "Calibri";
            double size = ReadDouble(Child(font, "sz"), "val") ?? 11D;
            bool fitsNativeRecord = name.Length <= 31 && size >= 0D && size <= ushort.MaxValue / 20D;
            if (!fitsNativeRecord || !forComparison && (string.IsNullOrWhiteSpace(name) || size <= 0D || size > 409.55D)) {
                throw new NotSupportedException("Native XLSB generation found a font with an unsupported name or size.");
            }

            bool bold = FontFlag(font, "b");
            ushort flags = 0;
            if (bold) flags |= 0x0001;
            if (FontFlag(font, "i")) flags |= 0x0002;
            if (FontFlag(font, "strike")) flags |= 0x0008;
            if (FontFlag(font, "outline")) flags |= 0x0010;
            if (FontFlag(font, "shadow")) flags |= 0x0020;
            if (FontFlag(font, "condense")) flags |= 0x0040;
            if (FontFlag(font, "extend")) flags |= 0x0080;

            using var payload = new MemoryStream(32 + name.Length * 2);
            WriteUInt16(payload, checked((ushort)Math.Round(size * 20D, MidpointRounding.AwayFromZero)));
            WriteUInt16(payload, flags);
            WriteUInt16(payload, bold ? (ushort)700 : (ushort)400);
            WriteUInt16(payload, Child(font, "vertAlign").Attribute("val") switch { "superscript" => (ushort)1, "subscript" => (ushort)2, _ => (ushort)0 });
            OfficeXmlNode underline = Child(font, "u");
            byte underlineCode = (underline.IsNone ? null : underline.Attribute("val") ?? "single") switch {
                "single" => 1, "double" => 2, "singleAccounting" => 0x21, "doubleAccounting" => 0x22, _ => 0
            };
            payload.WriteByte(underlineCode);
            payload.WriteByte(checked((byte)(XlsbWorkbookMarkup.ReadInt32(Child(font, "family"), "val") ?? 0)));
            payload.WriteByte(checked((byte)(XlsbWorkbookMarkup.ReadInt32(Child(font, "charset"), "val") ?? 1)));
            payload.WriteByte(0);
            WriteColor(payload, Child(font, "color"));
            payload.WriteByte(Child(font, "scheme").Attribute("val") switch { "major" => 1, "minor" => 2, _ => 0 });
            WriteWideString(payload, name);
            return new XlsbGeneratedRecord(BrtFont, payload.ToArray());
        }

        internal static XlsbGeneratedRecord CreateFillRecord(OfficeXmlNode value) {
            using var output = new MemoryStream();
            WriteFill(output, value);
            output.Position = 0;
            var record = XlsbRecordReader.ReadAll(output).Single();
            return new XlsbGeneratedRecord(record.Type, record.Data);
        }

        private static void WriteFill(Stream output, OfficeXmlNode fill) {
            if (Child(fill, "gradientFill") is { Exists: true } gradient) {
                WriteGradientFill(output, gradient);
                return;
            }

            OfficeXmlNode pattern = Child(fill, "patternFill");
            using var payload = new MemoryStream(68);
            WriteUInt32(payload, XlsbStylesheetMarkup.FillPatternCode(pattern.Attribute("patternType")));
            WriteColor(payload, Child(pattern, "fgColor"));
            WriteColor(payload, Child(pattern, "bgColor"));
            WriteUInt32(payload, 0);
            for (int index = 0; index < 5; index++) WriteDouble(payload, 0D);
            WriteUInt32(payload, 0);
            XlsbRecordWriter.Write(output, BrtFill, payload.ToArray());
        }

        // BrtFill with a gradient: fls 0x28, two unused colors, iGradientType, degree, the four fill-to edges, then the stops.
        private static void WriteGradientFill(Stream output, OfficeXmlNode gradient) {
            string type = gradient.Attribute("type") ?? "linear";
            List<OfficeXmlNode> stops = Children(gradient, "stop");
            if (type is not ("linear" or "path") || stops.Count > 256) {
                throw new NotSupportedException("Native XLSB generation found a gradient fill it cannot encode.");
            }
            using var payload = new MemoryStream(68 + stops.Count * 16);
            WriteUInt32(payload, XlsbStylesheetMarkup.GradientFillCode);
            WriteColor(payload, OfficeXmlNode.None);
            WriteColor(payload, OfficeXmlNode.None);
            WriteUInt32(payload, type == "path" ? 1U : 0U);
            foreach (string name in XlsbStylesheetMarkup.GradientNumbers) WriteDouble(payload, ReadDouble(gradient, name) ?? 0D);
            WriteUInt32(payload, (uint)stops.Count);
            foreach (OfficeXmlNode stop in stops) {
                WriteColor(payload, Child(stop, "color"));
                WriteDouble(payload, ReadDouble(stop, "position") ?? 0D);
            }
            XlsbRecordWriter.Write(output, BrtFill, payload.ToArray());
        }

        internal static XlsbGeneratedRecord CreateBorderRecord(OfficeXmlNode value) {
            using var output = new MemoryStream();
            WriteBorder(output, value);
            output.Position = 0;
            var record = XlsbRecordReader.ReadAll(output).Single();
            return new XlsbGeneratedRecord(record.Type, record.Data);
        }

        private static void WriteBorder(Stream output, OfficeXmlNode border) {
            if (HasBorderContent(Child(border, "vertical"))
                || HasBorderContent(Child(border, "horizontal"))
                || HasBorderContent(Child(border, "start"))
                || HasBorderContent(Child(border, "end"))) {
                throw new NotSupportedException("Native XLSB generation does not yet encode start, end, vertical, or horizontal border definitions.");
            }

            using var payload = new MemoryStream(51);
            byte flags = 0;
            if (XlsbWorkbookMarkup.ReadBoolean(border, "diagonalDown") == true) flags |= 0x01;
            if (XlsbWorkbookMarkup.ReadBoolean(border, "diagonalUp") == true) flags |= 0x02;
            payload.WriteByte(flags);
            WriteBorderSide(payload, Child(border, "top"));
            WriteBorderSide(payload, Child(border, "bottom"));
            WriteBorderSide(payload, Child(border, "left"));
            WriteBorderSide(payload, Child(border, "right"));
            WriteBorderSide(payload, Child(border, "diagonal"));
            XlsbRecordWriter.Write(output, BrtBorder, payload.ToArray());
        }

        private static bool HasBorderContent(OfficeXmlNode border) =>
            border.HasAttribute("style") || Child(border, "color").Exists;

        private static void WriteBorderSide(Stream output, OfficeXmlNode side) {
            output.WriteByte(XlsbStylesheetMarkup.BorderStyleCode(side.Attribute("style")));
            output.WriteByte(0);
            WriteColor(output, Child(side, "color"));
        }

        internal static OfficeXmlNode ParentFormat(OfficeXmlNode format, IReadOnlyList<OfficeXmlNode> styleFormats) =>
            (XlsbWorkbookMarkup.ReadUInt32(format, "xfId") ?? 0U) is uint id && id < styleFormats.Count ? styleFormats[(int)id] : default;

        private static void WriteCellFormat(Stream output, OfficeXmlNode format, bool isStyleFormat, OfficeXmlNode parent = default) {
            XlsbGeneratedRecord record = CreateCellFormatRecord(format, isStyleFormat, parent);
            XlsbRecordWriter.Write(output, record.Type, record.Payload);
        }

        internal static XlsbGeneratedRecord CreateCellFormatRecord(OfficeXmlNode format, bool isStyleFormat = false, OfficeXmlNode parent = default) {
            using var payload = new MemoryStream(16);
            WriteUInt16(payload, isStyleFormat ? ushort.MaxValue : ToUInt16(XlsbWorkbookMarkup.ReadUInt32(format, "xfId") ?? 0U, "parent style"));
            ushort numberFormatId = ToUInt16(XlsbWorkbookMarkup.ReadUInt32(format, "numFmtId") ?? 0U, "number format");
            ushort fontId = ToUInt16(XlsbWorkbookMarkup.ReadUInt32(format, "fontId") ?? 0U, "font");
            ushort fillId = ToUInt16(XlsbWorkbookMarkup.ReadUInt32(format, "fillId") ?? 0U, "fill");
            ushort borderId = ToUInt16(XlsbWorkbookMarkup.ReadUInt32(format, "borderId") ?? 0U, "border");
            WriteUInt16(payload, numberFormatId);
            WriteUInt16(payload, fontId);
            WriteUInt16(payload, fillId);
            WriteUInt16(payload, borderId);

            OfficeXmlNode alignment = Child(format, "alignment");
            OfficeXmlNode protection = Child(format, "protection");
            payload.WriteByte(checked((byte)(XlsbWorkbookMarkup.ReadUInt32(alignment, "textRotation") ?? 0U)));
            payload.WriteByte(checked((byte)(XlsbWorkbookMarkup.ReadUInt32(alignment, "indent") ?? 0U)));
            byte alignmentFlags = (byte)(XlsbStylesheetMarkup.HorizontalAlignmentCode(alignment.Attribute("horizontal"))
                | (XlsbStylesheetMarkup.VerticalAlignmentCode(alignment.Attribute("vertical")) << 3));
            if (XlsbWorkbookMarkup.ReadBoolean(alignment, "wrapText") == true) alignmentFlags |= 0x40;
            if (XlsbWorkbookMarkup.ReadBoolean(alignment, "justifyLastLine") == true) alignmentFlags |= 0x80;
            payload.WriteByte(alignmentFlags);

            byte protectionFlags = 0;
            if (XlsbWorkbookMarkup.ReadBoolean(alignment, "shrinkToFit") == true) protectionFlags |= 0x01;
            if (string.Equals(alignment.Attribute("mergeCell"), "1", StringComparison.Ordinal)
                || string.Equals(alignment.Attribute("mergeCell"), "true", StringComparison.OrdinalIgnoreCase)) protectionFlags |= 0x02;
            protectionFlags |= (byte)((XlsbWorkbookMarkup.ReadUInt32(alignment, "readingOrder") ?? 0U) << 2);
            if (XlsbWorkbookMarkup.ReadBoolean(protection, "locked") ?? true) protectionFlags |= 0x10;
            if (XlsbWorkbookMarkup.ReadBoolean(protection, "hidden") == true) protectionFlags |= 0x20;
            if (XlsbWorkbookMarkup.ReadBoolean(format, "pivotButton") == true) protectionFlags |= 0x40;
            if (XlsbWorkbookMarkup.ReadBoolean(format, "quotePrefix") == true) protectionFlags |= 0x80;
            payload.WriteByte(protectionFlags);

            // In a cell format a set bit means the format has its own property; in a style format it means the style leaves that property out.
            // A cell format that doesn't say so has its own property when it differs from its style.
            ushort applyFlags = 0;
            SetApplyFlag(0, "applyNumberFormat", Differs("numFmtId", numberFormatId));
            SetApplyFlag(1, "applyFont", Differs("fontId", fontId));
            SetApplyFlag(2, "applyAlignment", PartDiffers("alignment", alignment));
            SetApplyFlag(3, "applyBorder", Differs("borderId", borderId));
            SetApplyFlag(4, "applyFill", Differs("fillId", fillId));
            SetApplyFlag(5, "applyProtection", PartDiffers("protection", protection));
            WriteUInt16(payload, applyFlags);
            return new XlsbGeneratedRecord(BrtXf, payload.ToArray());

            bool Differs(string attribute, ushort value) => value != (XlsbWorkbookMarkup.ReadUInt32(parent, attribute) ?? 0U);

            bool PartDiffers(string name, OfficeXmlNode part) {
                OfficeXmlNode inherited = Child(parent, name);
                return part.Exists && !(inherited.Exists && Projection.XlsbProjectionXmlComparer.SameContent(part, inherited));
            }

            void SetApplyFlag(int bit, string attribute, bool cellDefault) {
                bool? applies = XlsbWorkbookMarkup.ReadBoolean(format, attribute);
                if (isStyleFormat ? applies == false : applies ?? cellDefault) applyFlags |= (ushort)(1 << bit);
            }
        }

        private static double? ReadDouble(OfficeXmlNode node, string attribute) =>
            node.Attribute(attribute) is string value ? XmlConvert.ToDouble(value) : null;

        private static bool FontFlag(OfficeXmlNode font, string localName) {
            OfficeXmlNode child = Child(font, localName);
            return child.Exists && (XlsbWorkbookMarkup.ReadBoolean(child, "val") ?? true);
        }

        // BrtStyle (MS-XLSB 2.4.811): ixf, StyleFlags (fBuiltIn, fHidden, fCustom), iStyBuiltIn, iLevel, stName.
        private static void WriteCellStyles(Stream output, OfficeXmlNode styles, int styleFormatCount) {
            List<OfficeXmlNode> items = Children(styles, "cellStyle");
            if (items.Count == 0) items.Add(default); // Built-in Normal when no cell styles were declared.
            IReadOnlyList<XlsbGeneratedRecord> records = CreateCellStyleRecords(items, styleFormatCount);
            WriteUInt32Record(output, BrtBeginStyles, checked((uint)records.Count));
            foreach (XlsbGeneratedRecord record in records) XlsbRecordWriter.Write(output, record.Type, record.Payload);
            XlsbRecordWriter.Write(output, BrtEndStyles);
        }

        /// <summary>Encodes a complete collection of cell styles, one record for each.</summary>
        internal static IReadOnlyList<XlsbGeneratedRecord> CreateCellStyleRecords(IReadOnlyList<OfficeXmlNode> items, int styleFormatCount) {
            var formatIds = new HashSet<uint>();
            var records = new List<XlsbGeneratedRecord>(items.Count);
            foreach (OfficeXmlNode style in items) {
                if (style.FirstChild.Exists) {
                    throw new NotSupportedException($"Native XLSB generation does not yet encode extensions on cell style '{style.Attribute("name")}'.");
                }
                uint formatId = XlsbWorkbookMarkup.ReadUInt32(style, "xfId") ?? 0U;
                if (formatId >= styleFormatCount) {
                    throw new NotSupportedException("Native XLSB generation found an out-of-range cell style format reference.");
                }
                if (!formatIds.Add(formatId)) {
                    throw new NotSupportedException($"Native XLSB generation requires each cell style to use its own style format; format {formatId} is shared.");
                }
                uint? builtInId = style.IsNone ? 0U : XlsbWorkbookMarkup.ReadUInt32(style, "builtinId");
                if (builtInId > byte.MaxValue) {
                    throw new NotSupportedException($"Native XLSB generation cannot encode built-in cell style id {builtInId}.");
                }
                bool customBuiltIn = XlsbWorkbookMarkup.ReadBoolean(style, "customBuiltin") == true;
                if (customBuiltIn && !builtInId.HasValue) {
                    throw new NotSupportedException("Native XLSB generation requires a built-in id for a customized built-in cell style.");
                }
                uint level = XlsbWorkbookMarkup.ReadUInt32(style, "iLevel") ?? 0U;
                if (builtInId is 1U or 2U && level > 6U) {
                    throw new NotSupportedException($"Native XLSB generation supports outline cell-style levels from 0 through 6, not {level}.");
                }
                string name = style.Attribute("name") ?? (builtInId == 0U ? "Normal" : string.Empty);
                if (name.Length == 0) throw new NotSupportedException("Native XLSB generation requires a name for every cell style.");
                ValidateStyleName(name, "cell style");

                ushort flags = (ushort)((builtInId.HasValue ? 0x0001 : 0)
                    | (XlsbWorkbookMarkup.ReadBoolean(style, "hidden") == true ? 0x0002 : 0)
                    | (customBuiltIn ? 0x0004 : 0));
                using var payload = new MemoryStream(16 + name.Length * 2);
                WriteUInt32(payload, formatId);
                WriteUInt16(payload, flags);
                payload.WriteByte((byte)(builtInId ?? 0U));
                payload.WriteByte(builtInId is 1U or 2U ? (byte)level : (byte)0);
                WriteWideString(payload, name);
                records.Add(new XlsbGeneratedRecord(BrtStyle, payload.ToArray()));
            }
            return records;
        }

        private static void ValidateStyleName(string value, string description) {
            if (value.Length > MaximumStyleNameLength) {
                throw new NotSupportedException(
                    $"Native XLSB generation found a {description} name longer than {MaximumStyleNameLength} characters.");
            }
        }

        /// <summary>
        /// Writes a BrtColor-layout color (MS-XLSB 2.4.337), which XFPropColor (2.5.161) shares; XFPropColor forbids the
        /// full-shade tint -32768, so <paramref name="allowFullShade"/> false writes -32767 for a tint of -1.
        /// </summary>
        internal static void WriteColor(Stream output, OfficeXmlNode color, bool allowFullShade = true) {
            byte type = 0;
            byte index = 0;
            byte red = 0;
            byte green = 0;
            byte blue = 0;
            byte alpha = 0;
            if (color.Attribute("rgb") is string rgb && rgb.Length > 0) {
                string normalized = rgb.Length == 6 ? "FF" + rgb : rgb;
                if (normalized.Length != 8
                    || !uint.TryParse(normalized, System.Globalization.NumberStyles.HexNumber, System.Globalization.CultureInfo.InvariantCulture, out uint argb)) {
                    throw new NotSupportedException($"Native XLSB generation cannot encode style color '{rgb}'.");
                }
                type = 2;
                index = byte.MaxValue;
                alpha = (byte)(argb >> 24);
                red = (byte)(argb >> 16);
                green = (byte)(argb >> 8);
                blue = (byte)argb;
            } else if (XlsbWorkbookMarkup.ReadUInt32(color, "theme") is uint theme) {
                type = 3;
                index = checked((byte)theme);
            } else if (XlsbWorkbookMarkup.ReadUInt32(color, "indexed") is uint indexed) {
                type = 1;
                index = checked((byte)indexed);
            } else if (XlsbWorkbookMarkup.ReadBoolean(color, "auto") == true) {
                type = 0;
                index = 0x40;
            }
            // Excel shows the RGB value beside a theme or palette color in table, slicer and timeline styles.
            if (type is 1 or 3) (red, green, blue, alpha) = ResolveRgb(color, index);

            output.WriteByte((byte)((type << 1) | 0x01));
            output.WriteByte(index);
            short tint = ToTint(ReadDouble(color, "tint") ?? 0D);
            if (!allowFullShade && tint == short.MinValue) tint = -32767;
            WriteInt16(output, tint);
            output.WriteByte(red);
            output.WriteByte(green);
            output.WriteByte(blue);
            output.WriteByte(alpha);
        }

        /// <summary>The color that a theme or palette color stands for, as the bytes that follow it in a record.</summary>
        internal static (byte Red, byte Green, byte Blue, byte Alpha) ResolveRgb(OfficeXmlNode color, uint index) {
            // The palette ends before the window text (64) and window background (65) colors.
            uint argb = ExcelBinaryWriteLoss.ResolveColor(color) is string text
                ? uint.Parse(text, System.Globalization.NumberStyles.HexNumber, System.Globalization.CultureInfo.InvariantCulture)
                : index == 65 ? 0xFFFFFFFFU : 0xFF000000U;
            return ((byte)(argb >> 16), (byte)(argb >> 8), (byte)argb, (byte)(argb >> 24));
        }

        private static short ToTint(double value) {
            if (value < -1D || value > 1D) {
                throw new NotSupportedException($"Native XLSB generation cannot encode tint value {value}.");
            }
            return checked((short)Math.Round(value * (value < 0D ? 32768D : 32767D), MidpointRounding.AwayFromZero));
        }

        private static ushort ToUInt16(uint value, string description) {
            if (value > ushort.MaxValue) {
                throw new NotSupportedException($"Native XLSB generation cannot encode {description} id {value}.");
            }
            return (ushort)value;
        }

        private static void WriteUInt32Record(Stream output, int recordType, uint value) {
            using var payload = new MemoryStream(4);
            WriteUInt32(payload, value);
            XlsbRecordWriter.Write(output, recordType, payload.ToArray());
        }

        private static void WriteWideString(Stream output, string value) {
            WriteUInt32(output, checked((uint)value.Length));
            byte[] bytes = Encoding.Unicode.GetBytes(value);
            output.Write(bytes, 0, bytes.Length);
        }

        private static void WriteDouble(Stream output, double value) {
            byte[] bytes = BitConverter.GetBytes(value);
            output.Write(bytes, 0, bytes.Length);
        }

        private static void WriteInt16(Stream output, short value) => WriteUInt16(output, unchecked((ushort)value));

        private static void WriteUInt16(Stream output, ushort value) {
            output.WriteByte((byte)value);
            output.WriteByte((byte)(value >> 8));
        }

        private static void WriteUInt32(Stream output, uint value) {
            output.WriteByte((byte)value);
            output.WriteByte((byte)(value >> 8));
            output.WriteByte((byte)(value >> 16));
            output.WriteByte((byte)(value >> 24));
        }
    }
}
