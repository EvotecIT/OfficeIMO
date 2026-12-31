using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Drawing.Binary;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.LegacyXls.Write.LegacyXlsOfficeArt;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel.LegacyXls.Write {
    // The text of a shape: one alignment and direction for all of it, and a font for each run.
    internal sealed partial class LegacyXlsShapeWriter {
        private const int MaximumRecordLength = 8224, RunLength = 8, MaximumRuns = ushort.MaxValue / RunLength - 1;
        private const double DefaultFontSize = 11D, MaximumFontSize = 409D;

        private TextRecords? CreateText(OfficeXmlNode shape, OfficeXmlNode body, bool isTextBox) {
            var text = new StringBuilder();
            var runs = new List<(int Start, ushort Font)>();
            if (body.Exists) ReadText(shape, body, text, runs);
            // A text box always has a text object, also an empty one.
            if (text.Length == 0 && !isTextBox) return null;
            if (text.Length > ushort.MaxValue) {
                Approximate("shape text longer than 65,535 characters, which ends there");
                text.Length = char.IsHighSurrogate(text[ushort.MaxValue - 1]) ? ushort.MaxValue - 1 : ushort.MaxValue;
                runs.RemoveAll(run => run.Start >= text.Length);
            }
            if (runs.Count > MaximumRuns) {
                Approximate("more than 8,190 changes of the text format in one shape");
                runs.RemoveRange(MaximumRuns, runs.Count - MaximumRuns);
            }

            OfficeXmlNode bodyProperties = body.Child(A, "bodyPr");
            string alignment = Alignment(body);
            int horizontal = alignment switch { "ctr" => 2, "r" => 3, "just" or "justLow" => 4, "dist" or "thaiDist" => 7, _ => 1 };
            int vertical = bodyProperties.Attribute("anchor") switch { "ctr" => 2, "b" => 3, "just" => 4, "dist" => 7, _ => 1 };
            string? direction = bodyProperties.Attribute("vert");
            if (direction is "eaVert" or "mongolianVert" or "wordArtVertRtl") Approximate("East Asian vertical text, which is turned instead");
            ushort rotation = direction switch { "wordArtVert" => 1, "vert270" => 2, null or "horz" => 0, _ => 3 };
            // Text stays upright when the format turns a shape, but it can have a direction of its own, which does for quarter turns.
            OfficeXmlNode transform = ExcelDrawingAnchorGeometry.TransformOf(shape);
            long turn = bodyProperties.BooleanAttribute("upright") == true ? 0L
                : (transform.Int64Attribute("rot") ?? 0L) + (transform.BooleanAttribute("flipV") == true ? 10800000L : 0L);
            bool isTurned = turn % 21600000L != 0L;
            if (isTurned && rotation != 1) {
                long angle = (turn + rotation switch { 2 => 16200000L, 3 => 5400000L, _ => 0L }) % 21600000L;
                ushort? direct = (angle < 0L ? angle + 21600000L : angle) switch { 0L => (ushort)0, 5400000L => (ushort)3, 16200000L => (ushort)2, _ => null };
                isTurned = direct == null;
                rotation = direct ?? rotation;
            }
            if (isTurned) Approximate("text that turns with its shape by other angles than a quarter to the left or right, which stays upright");
            // The format aligns turned text by the sides of the shape, and DrawingML along its lines, where 1 is the start and 3 the end.
            static int Reverse(int side) => side is 1 or 3 ? 4 - side : side;
            if (rotation == 2) (horizontal, vertical) = (vertical, Reverse(horizontal));
            else if (rotation == 3) (horizontal, vertical) = (Reverse(vertical), horizontal);
            bool isLocked = shape.BooleanAttribute("fLocksText") ?? true;
            return new TextRecords((ushort)(horizontal << 1 | vertical << 4 | (isLocked ? 0x0200 : 0)), rotation, text.ToString(), runs);
        }

        private void ReadText(OfficeXmlNode shape, OfficeXmlNode body, StringBuilder text, List<(int Start, ushort Font)> runs) {
            OfficeXmlNode reference = shape.Child(Xdr, "style").Child(A, "fontRef");
            OfficeColor baseColor = ExcelDrawingShapeReader.ResolveColor(ExcelDrawingShapeReader.GetStyleColor(shape.Child(Xdr, "spPr"), "fontRef"), _workbookPart) ?? OfficeColor.Black;
            string baseFont = ExcelDrawingShapeReader.ResolveThemeFontFamily(reference.Attribute("idx") == "major" ? "+mj-lt" : "+mn-lt", _workbookPart) ?? "Calibri";
            double scale = (OfficeDrawingColorTransforms.ParsePercentage(body.Child(A, "bodyPr").Child(A, "normAutofit").Attribute("fontScale")) ?? 100000) / 100000D;
            string first = Alignment(body);
            int number = 0;
            bool isFirst = true;
            foreach (OfficeXmlNode paragraph in body.Children(A, "p")) {
                if (!isFirst) text.Append('\n');
                isFirst = false;
                var properties = new ParagraphProperties(paragraph);
                List<OfficeXmlNode> content = paragraph.Children().ToList();
                bool hasText = content.Any(static child => (child.Is(A, "r") || child.Is(A, "fld")) && !string.IsNullOrEmpty(child.ChildText(A, "t")));
                if (hasText && (properties.Attribute("algn") ?? "l") != first) Approximate("different alignments of the paragraphs in one shape, which all get the first one");
                ReportLostParagraph(properties);
                string label = ReadLabel(properties, hasText, ref number);
                foreach (OfficeXmlNode child in content) {
                    if (child.Is(A, "br")) {
                        text.Append('\n');
                    } else if ((child.Is(A, "r") || child.Is(A, "fld")) && child.ChildText(A, "t") is { Length: > 0 } value) {
                        ushort font = GetFont(child.Child(A, "rPr"), paragraph, baseFont, baseColor, scale);
                        if (runs.Count == 0 || runs[runs.Count - 1].Font != font) runs.Add((text.Length, font));
                        text.Append(label).Append(value.Replace("\r\n", "\n").Replace('\r', '\n'));
                        label = string.Empty;
                    }
                }
            }
            if (runs.Count != 0 && runs[0].Start != 0) runs[0] = (0, runs[0].Font);
        }

        private ushort GetFont(OfficeXmlNode own, OfficeXmlNode paragraph, string baseFont, OfficeColor baseColor, double scale) {
            ExcelRichTextRun format = ExcelDrawingShapeReader.ReadInheritedRun(own, paragraph, _workbookPart);
            OfficeColor color = format.Color ?? baseColor;
            // What the text leaves out comes from its paragraph, and then from the list level.
            OfficeXmlNode[] sources = { own, paragraph.Child(A, "pPr").Child(A, "defRPr"), ExcelDrawingShapeReader.GetListLevel(paragraph).Child(A, "defRPr") };
            string? Inherited(string name) => sources.Select(source => source.Attribute(name)).FirstOrDefault(static value => value != null);
            OfficeXmlNode First(params string[] names) => FindFirst(names, sources);
            string? underline = Inherited("u");
            if (color.A != byte.MaxValue || (Inherited("cap") ?? "none") != "none" || (Inherited("spc") ?? "0") != "0"
                || First("solidFill", "gradFill", "blipFill", "pattFill", "noFill") is { Exists: true } fill && fill.LocalName != "solidFill"
                || First("ln") is { Exists: true } outline && outline.Child(A, "noFill").IsNone || First("highlight").Exists || First("effectLst").FirstChild.Exists) {
                Approximate("transparent, outlined, gradient, highlighted, spaced and capitalized text and other text effects of shapes");
            }
            if (underline is not (null or "none" or "sng" or "dbl")) Approximate("underlines of shape text other than single and double ones");
            if (own.Children().ToList().Any(static child => child.LocalName.StartsWith("hlink", StringComparison.Ordinal))) LegacyXlsPictureWriter.Omit(_sheet, "links on words of the text in shapes");
            ushort colorIndex = _fonts.GetNearestColorIndex(OfficeColor.FromRgb(color.R, color.G, color.B), out bool isExact);
            if (!isExact) Approximate("the exact colors of shape text, because the workbook already uses the 56 the format has room for");
            int baseline = OfficeDrawingColorTransforms.ParsePercentage(Inherited("baseline")) ?? 0;
            double size = Math.Max(1D, (format.FontSize?.ToPoints() ?? DefaultFontSize) * scale);
            if (size > MaximumFontSize) {
                Approximate("text of shapes larger than 409 points, which gets that size");
                size = MaximumFontSize;
            }
            return _fonts.GetChartFontIndex(format.FontFamily ?? baseFont, scheme: null, size, colorIndex, format.Bold, format.Italic,
                (byte)(!format.Underline ? 0 : underline == "dbl" ? 2 : 1), format.Strikethrough,
                baseline > 0 ? LegacyXlsFontEscapement.Superscript : baseline < 0 ? LegacyXlsFontEscapement.Subscript : LegacyXlsFontEscapement.None);
        }

        // The format has no lists, so a bullet or number becomes part of the text.
        private string ReadLabel(ParagraphProperties properties, bool hasText, ref int number) {
            OfficeXmlNode bullet = properties.FirstOf("buNone", "buAutoNum", "buChar", "buBlip");
            if (!hasText || bullet.IsNone || bullet.LocalName == "buNone") {
                if (hasText) number = 0;
                return string.Empty;
            }
            Approximate("bullets and numbers of lists in shapes, which become part of the text");
            if (bullet.LocalName == "buAutoNum") {
                number = number == 0 ? Math.Max(1, bullet.Int32Attribute("startAt") ?? 1) : number + 1;
                return number.ToString(CultureInfo.InvariantCulture) + ". ";
            }
            number = 0;
            // Symbol fonts use other characters for their bullets.
            string? font = properties.FirstOf("buFont", "buFontTx").Attribute("typeface");
            bool isSymbol = font != null && (font.StartsWith("Wingdings", StringComparison.OrdinalIgnoreCase) || font.Equals("Symbol", StringComparison.OrdinalIgnoreCase) || font.Equals("Webdings", StringComparison.OrdinalIgnoreCase));
            return (isSymbol || bullet.Attribute("char") is not { Length: > 0 } character ? "\u2022" : character) + " ";
        }

        private void ReportLostParagraph(ParagraphProperties properties) {
            bool HasSpacing(string name, string plain) {
                OfficeXmlNode spacing = properties.FirstOf(name);
                return spacing.Exists && (spacing.Child(A, "spcPts").Exists ? (spacing.Child(A, "spcPts").Int32Attribute("val") ?? 0) != 0
                    : spacing.Child(A, "spcPct").Attribute("val") is { } share && share != plain && share != plain.Replace("000", string.Empty) + "%");
            }
            if ((properties.Attribute("marL") ?? "0") != "0" || (properties.Attribute("indent") ?? "0") != "0" || HasContent(properties.FirstOf("tabLst"))
                || HasSpacing("lnSpc", "100000") || HasSpacing("spcBef", "0") || HasSpacing("spcAft", "0")) Approximate("indents, tab stops and spacing of the paragraphs in shapes");
        }

        // The alignment of the first paragraph with text, or of the first one when all are empty.
        private static string Alignment(OfficeXmlNode body) {
            List<OfficeXmlNode> paragraphs = body.Children(A, "p").ToList();
            OfficeXmlNode paragraph = paragraphs.FirstOrDefault(static item => ExcelDrawingShapeReader.GetParagraphText(item, string.Empty).Length != 0);
            if (paragraph.IsNone) paragraph = paragraphs.FirstOrDefault();
            return new ParagraphProperties(paragraph).Attribute("algn") ?? "l";
        }

        /// <summary>The properties of a paragraph, with those of its list level for what it leaves out.</summary>
        private readonly struct ParagraphProperties {
            private readonly OfficeXmlNode _own, _level;

            internal ParagraphProperties(OfficeXmlNode paragraph) {
                _own = paragraph.Child(A, "pPr");
                _level = paragraph.Exists ? ExcelDrawingShapeReader.GetListLevel(paragraph) : default;
            }

            internal string? Attribute(string name) => _own.Attribute(name) ?? _level.Attribute(name);

            /// <summary>The first element with one of the names, of which a paragraph can have only one.</summary>
            internal OfficeXmlNode FirstOf(params string[] names) => FindFirst(names, _own, _level);
        }

        private static OfficeXmlNode FindFirst(string[] names, params OfficeXmlNode[] sources) {
            foreach (OfficeXmlNode source in sources) {
                OfficeXmlNode found = source.Children().ToList().FirstOrDefault(child => child.NamespaceId == A && names.Contains(child.LocalName));
                if (found.Exists) return found;
            }
            return default;
        }

        private void AddTextFrame(OfficeArtPropertyTableWriter table, OfficeXmlNode properties, OfficeXmlNode body) {
            uint flags = 0U;
            // Lines are always a full line apart, and Excel cuts what doesn't fit. Centered text stays in its place without the space above and below.
            bool isTight = properties.Attribute("anchor") == "ctr" && (properties.Int32Attribute("tIns") ?? 45720) == (properties.Int32Attribute("bIns") ?? 45720)
                && body.Children(A, "p").ToList().Any(static paragraph => OfficeDrawingColorTransforms.ParsePercentage(
                    new ParagraphProperties(paragraph).FirstOf("lnSpc").Child(A, "spcPct").Attribute("val")) is < 100000);
            (ushort Id, string Name)[] insets = { (0x0081, "lIns"), (0x0082, "tIns"), (0x0083, "rIns"), (0x0084, "bIns") };
            foreach ((ushort id, string name) in insets) {
                int? inset = isTight && (id is 0x0082 or 0x0084) ? 0 : properties.Int32Attribute(name);
                if (inset == null) continue;
                table.Add(id, (uint)Math.Max(0, Math.Min(0x0132F540, inset.Value)));
                flags = 0x00080000U; // Has insets of its own.
            }
            if (properties.Attribute("wrap") == "none") table.Add(0x0085, 2U);
            if (new ParagraphProperties(body.Child(A, "p")).Attribute("rtl") is "1" or "true") table.Add(0x008b, 1U);
            if (properties.Child(A, "spAutoFit").Exists) flags |= 0x00020002U; // The shape grows with its text.
            if (flags != 0U) table.Add(0x00bf, flags);
            if ((properties.Int32Attribute("rot") ?? 0) != 0 || (properties.Int32Attribute("numCol") ?? 1) > 1 || properties.BooleanAttribute("anchorCtr") == true
                || (properties.Child(A, "prstTxWarp").Attribute("prst") ?? "textNoShape") != "textNoShape" || properties.Child(A, "sp3d").Exists) {
                Approximate("columns, turned or centered text areas, WordArt outlines and 3-D effects of shape text");
            }
            if (properties.Child(A, "normAutofit").Exists) Approximate("text that shrinks to fit its shape, which keeps the size it has now");
        }

        /// <summary>The text of a shape as the records that follow its object.</summary>
        internal sealed class TextRecords {
            /// <summary>The length of the text box record that the container of the shape counts.</summary>
            internal const int TextBoxLength = 8;
            private readonly string _text;
            private readonly IReadOnlyList<(int Start, ushort Font)> _runs;
            private readonly ushort _options, _rotation;

            internal TextRecords(ushort options, ushort rotation, string text, IReadOnlyList<(int Start, ushort Font)> runs) {
                _options = options;
                _rotation = rotation;
                _text = text;
                _runs = runs;
            }

            /// <summary>The records in their order, each with its type.</summary>
            internal IEnumerable<(ushort Type, byte[] Payload)> Create() {
                yield return (0x00ec, BuildOfficeArtRecord(0xf00d, instance: 0, version: 0x00, Array.Empty<byte>()));
                using (var header = new MemoryStream()) {
                    WriteUInt16(header, _options);
                    WriteUInt16(header, _rotation);
                    WriteUInt16(header, 0);
                    WriteUInt32(header, 0);
                    WriteUInt16(header, checked((ushort)_text.Length));
                    WriteUInt16(header, checked((ushort)(_text.Length == 0 ? 0 : (_runs.Count + 1) * RunLength)));
                    WriteUInt32(header, 0);
                    yield return (0x01b6, header.ToArray());
                }
                if (_text.Length == 0) yield break;

                // Each record says how it stores its characters.
                bool isWide = _text.Any(static character => character > 0x7f);
                int limit = isWide ? (MaximumRecordLength - 1) / 2 : MaximumRecordLength - 1;
                for (int offset = 0, length; offset < _text.Length; offset += length) {
                    length = Math.Min(limit, _text.Length - offset);
                    // The two halves of a character stay together.
                    if (offset + length < _text.Length && char.IsHighSurrogate(_text[offset + length - 1]) && char.IsLowSurrogate(_text[offset + length])) length--;
                    string part = _text.Substring(offset, length);
                    yield return (0x003c, Combine(new[] { (byte)(isWide ? 1 : 0) }, isWide ? Encoding.Unicode.GetBytes(part) : Encoding.ASCII.GetBytes(part)));
                }

                using var runs = new MemoryStream();
                foreach ((int start, ushort font) in _runs) WriteRun(runs, start, font);
                WriteRun(runs, _text.Length, 0);
                byte[] formatting = runs.ToArray();
                for (int offset = 0; offset < formatting.Length; offset += MaximumRecordLength) {
                    yield return (0x003c, formatting.AsSpan(offset, Math.Min(MaximumRecordLength, formatting.Length - offset)).ToArray());
                }
            }

            private static void WriteRun(Stream stream, int start, ushort font) {
                WriteUInt16(stream, checked((ushort)start));
                WriteUInt16(stream, font);
                WriteUInt32(stream, 0);
            }
        }
    }
}
