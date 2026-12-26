using System.Text;

namespace OfficeIMO.Word.LegacyDoc.Model {
    internal sealed partial class LegacyDocStyleSheet {
        private readonly IReadOnlyDictionary<ushort, LegacyDocParagraphStyle> _paragraphStyles;
        private readonly IReadOnlyDictionary<ushort, LegacyDocTableStyle> _tableStyles;

        private LegacyDocStyleSheet(IReadOnlyDictionary<ushort, LegacyDocParagraphStyle> paragraphStyles,
            IReadOnlyDictionary<ushort, LegacyDocTableStyle>? tableStyles = null) {
            _paragraphStyles = paragraphStyles;
            _tableStyles = tableStyles ?? new Dictionary<ushort, LegacyDocTableStyle>();
        }

        internal static LegacyDocStyleSheet Empty { get; } = new LegacyDocStyleSheet(new Dictionary<ushort, LegacyDocParagraphStyle>());

        internal IEnumerable<LegacyDocParagraphStyle> ParagraphStyles => _paragraphStyles.Values;

        internal bool TryGetParagraphStyle(ushort styleIndex, out LegacyDocParagraphStyle style) {
            return _paragraphStyles.TryGetValue(styleIndex, out style!);
        }

        internal static LegacyDocStyleSheet Read(byte[] tableStream, LegacyDocFib fib, IReadOnlyList<string> fontFamilies, out string? warning) {
            warning = null;
            if (fib.LcbStshf == 0) {
                return Empty;
            }

            if (fib.LcbStshf < 4
                || fib.FcStshf < 0
                || (long)fib.FcStshf + fib.LcbStshf > tableStream.Length) {
                warning = "The FIB points outside the selected table stream for the stylesheet.";
                return Empty;
            }

            int offset = fib.FcStshf;
            int end = offset + fib.LcbStshf;
            int cbStshi = LegacyDocFib.ReadUInt16(tableStream, offset);
            int stshifOffset = offset + 2;
            if (cbStshi < 4 || stshifOffset + cbStshi > end) {
                warning = "The DOC stylesheet header points outside the stylesheet.";
                return Empty;
            }

            int cstd = LegacyDocFib.ReadUInt16(tableStream, stshifOffset);
            int cbStdBaseInFile = LegacyDocFib.ReadUInt16(tableStream, stshifOffset + 2);
            LegacyDocFontSet? defaultFonts = null;
            if (cbStshi >= 18) {
                string? ReadDefaultFont(int position) {
                    int fontIndex = LegacyDocFib.ReadUInt16(tableStream, stshifOffset + position);
                    return fontIndex < fontFamilies.Count ? fontFamilies[fontIndex] : null;
                }
                string? ascii = ReadDefaultFont(12);
                // The complex-script default follows the fixed fields and can be left out.
                defaultFonts = LegacyDocFontSet.Create(ascii, ReadDefaultFont(16), ReadDefaultFont(14),
                    cbStshi >= 20 ? ReadDefaultFont(18) : ascii);
            }
            if (cstd < 0 || cbStdBaseInFile < 8) {
                warning = "The DOC stylesheet header contains an unsupported standard style base size.";
                return Empty;
            }

            offset = stshifOffset + cbStshi;
            var styles = new Dictionary<ushort, LegacyDocParagraphStyle>();
            var tableStyles = new Dictionary<ushort, LegacyDocTableStyle>();
            var usedStyleIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (ushort styleIndex = 0; styleIndex < cstd && offset + 2 <= end; styleIndex++) {
                int cbStd = LegacyDocFib.ReadUInt16(tableStream, offset);
                offset += 2;
                if (cbStd == 0) {
                    continue;
                }

                if (offset + cbStd > end) {
                    warning = "A DOC stylesheet style record points outside the stylesheet.";
                    break;
                }

                if (TryReadParagraphStyle(tableStream, offset, cbStd, cbStdBaseInFile, styleIndex, usedStyleIds, fontFamilies, defaultFonts, out LegacyDocParagraphStyle? style)) {
                    styles[styleIndex] = style!;
                    // MS-DOC UpxChpx excludes properties preserved when sprmCIstd is applied.
                    if (style!.CharacterFormat.IsSpecified(LegacyDocCharacterFormatProperties.Highlight)) {
                        warning ??= $"The DOC stylesheet contains prohibited highlight formatting in paragraph style '{style.Name}'. Other supported style formatting was retained.";
                    }
                } else if (TryReadTableStyle(tableStream, offset, cbStd, cbStdBaseInFile, out LegacyDocTableStyle? tableStyle)) {
                    tableStyles[styleIndex] = tableStyle!;
                }

                offset += cbStd;
                if ((offset & 1) != 0) {
                    offset++;
                }
            }

            return styles.Count == 0 && tableStyles.Count == 0 ? Empty : new LegacyDocStyleSheet(styles, tableStyles);
        }

        private static bool TryReadParagraphStyle(
            byte[] bytes,
            int offset,
            int count,
            int cbStdBaseInFile,
            ushort styleIndex,
            HashSet<string> usedStyleIds,
            IReadOnlyList<string> fontFamilies,
            LegacyDocFontSet? defaultFonts,
            out LegacyDocParagraphStyle? style) {
            style = null;
            if (count < cbStdBaseInFile) {
                return false;
            }

            ushort first = LegacyDocFib.ReadUInt16(bytes, offset);
            ushort second = LegacyDocFib.ReadUInt16(bytes, offset + 2);
            ushort third = count >= 6 ? LegacyDocFib.ReadUInt16(bytes, offset + 4) : (ushort)0;
            ushort sti = (ushort)(first & 0x0FFF);
            ushort stk = (ushort)(second & 0x000F);
            if (stk != 1) {
                return false;
            }

            ushort baseStyleIndex = (ushort)(second >> 4);
            ushort? basedOnStyleIndex = baseStyleIndex == 0x0FFF ? null : baseStyleIndex;
            int upxCount = third & 0x000F;
            ushort nextStyleIndex = (ushort)(third >> 4);
            ushort? nextParagraphStyleIndex = nextStyleIndex == 0 ? null : nextStyleIndex;
            int nameOffset = offset + cbStdBaseInFile;
            int end = offset + count;
            string? name = ReadXstz(bytes, nameOffset, end, out int upxOffset);
            if (string.IsNullOrWhiteSpace(name)) {
                return false;
            }

            ReadParagraphStyleFormatting(
                bytes,
                upxOffset,
                end,
                upxCount,
                fontFamilies,
                out LegacyDocParagraphFormat paragraphFormat,
                out LegacyDocCharacterFormat characterFormat);
            if (styleIndex == 0) characterFormat = characterFormat.WithDefaultFonts(defaultFonts);

            if (TryMapBuiltInParagraphStyle(sti, name!, out WordParagraphStyle builtInStyle)) {
                style = LegacyDocParagraphStyle.ForBuiltIn(styleIndex, name!, builtInStyle, basedOnStyleIndex, nextParagraphStyleIndex, paragraphFormat, characterFormat);
                return true;
            }

            string styleId = CreateCustomStyleId(name!, styleIndex, usedStyleIds);
            style = LegacyDocParagraphStyle.ForCustom(styleIndex, name!, styleId, basedOnStyleIndex, nextParagraphStyleIndex, paragraphFormat, characterFormat);
            return true;
        }

        private static string? ReadXstz(byte[] bytes, int offset, int end, out int nextOffset) {
            nextOffset = offset;
            if (offset + 2 <= end) {
                int charCount = LegacyDocFib.ReadUInt16(bytes, offset);
                int byteCount = charCount * 2;
                int textOffset = offset + 2;
                int terminatorOffset = textOffset + byteCount;
                if (charCount > 0
                    && terminatorOffset + 2 <= end
                    && bytes[terminatorOffset] == 0
                    && bytes[terminatorOffset + 1] == 0) {
                    nextOffset = terminatorOffset + 2;
                    return Encoding.Unicode.GetString(bytes, textOffset, byteCount);
                }
            }

            if (offset + 1 <= end) {
                int charCount = bytes[offset];
                int byteCount = charCount * 2;
                int textOffset = offset + 1;
                int terminatorOffset = textOffset + byteCount;
                if (charCount > 0
                    && terminatorOffset + 2 <= end
                    && bytes[terminatorOffset] == 0
                    && bytes[terminatorOffset + 1] == 0) {
                    nextOffset = terminatorOffset + 2;
                    return Encoding.Unicode.GetString(bytes, textOffset, byteCount);
                }
            }

            return null;
        }

        private static void ReadParagraphStyleFormatting(
            byte[] bytes,
            int offset,
            int end,
            int upxCount,
            IReadOnlyList<string> fontFamilies,
            out LegacyDocParagraphFormat paragraphFormat,
            out LegacyDocCharacterFormat characterFormat) {
            paragraphFormat = LegacyDocParagraphFormat.Default;
            characterFormat = LegacyDocCharacterFormat.Default;

            for (int upxIndex = 0; upxIndex < upxCount && offset + 2 <= end; upxIndex++) {
                int count = LegacyDocFib.ReadUInt16(bytes, offset);
                offset += 2;
                if (offset + count > end) {
                    break;
                }

                if (count == 0) {
                    offset += count;
                    continue;
                }

                if (upxIndex == 0) {
                    paragraphFormat = ReadStyleParagraphFormat(bytes, offset, count);
                } else if (upxIndex == 1) {
                    characterFormat = LegacyDocCharacterFormattingReader.ReadGrpprl(bytes, offset, count, fontFamilies);
                }

                offset += count;
                if ((offset & 1) != 0) {
                    offset++;
                }
            }
        }

        private static LegacyDocParagraphFormat ReadStyleParagraphFormat(byte[] bytes, int offset, int count) {
            if (count <= 0) {
                return LegacyDocParagraphFormat.Default;
            }

            int grpprlOffset = offset;
            int grpprlLength = count;
            if (count >= 2 && bytes[offset] == 0 && bytes[offset + 1] > 0) {
                int encodedLength = bytes[offset + 1] * 2;
                if (encodedLength > 0 && encodedLength <= count - 2) {
                    grpprlOffset = offset + 2;
                    grpprlLength = encodedLength;
                    if (grpprlLength >= 2) {
                        grpprlOffset += 2;
                        grpprlLength -= 2;
                    }
                }
            } else if (count >= 2 && LegacyDocFib.ReadUInt16(bytes, offset) < 0x1000) {
                grpprlOffset += 2;
                grpprlLength -= 2;
            }

            return LegacyDocParagraphFormattingReader.ReadGrpprl(bytes, grpprlOffset, grpprlLength);
        }

        private static bool TryMapBuiltInParagraphStyle(ushort sti, string name, out WordParagraphStyle style) {
            if (TryMapBuiltInParagraphStyleIndex(sti, out style)) {
                return true;
            }

            string normalized = NormalizeStyleName(name);
            switch (normalized) {
                case "normal":
                    style = WordParagraphStyle.Normal;
                    return true;
                case "heading1":
                    style = WordParagraphStyle.Heading1;
                    return true;
                case "heading2":
                    style = WordParagraphStyle.Heading2;
                    return true;
                case "heading3":
                    style = WordParagraphStyle.Heading3;
                    return true;
                case "heading4":
                    style = WordParagraphStyle.Heading4;
                    return true;
                case "heading5":
                    style = WordParagraphStyle.Heading5;
                    return true;
                case "heading6":
                    style = WordParagraphStyle.Heading6;
                    return true;
                case "heading7":
                    style = WordParagraphStyle.Heading7;
                    return true;
                case "heading8":
                    style = WordParagraphStyle.Heading8;
                    return true;
                case "heading9":
                    style = WordParagraphStyle.Heading9;
                    return true;
                default:
                    style = default;
                    return false;
            }
        }

        private static bool TryMapBuiltInParagraphStyleIndex(ushort sti, out WordParagraphStyle style) {
            switch (sti) {
                case 0:
                    style = WordParagraphStyle.Normal;
                    return true;
                case 1:
                    style = WordParagraphStyle.Heading1;
                    return true;
                case 2:
                    style = WordParagraphStyle.Heading2;
                    return true;
                case 3:
                    style = WordParagraphStyle.Heading3;
                    return true;
                case 4:
                    style = WordParagraphStyle.Heading4;
                    return true;
                case 5:
                    style = WordParagraphStyle.Heading5;
                    return true;
                case 6:
                    style = WordParagraphStyle.Heading6;
                    return true;
                case 7:
                    style = WordParagraphStyle.Heading7;
                    return true;
                case 8:
                    style = WordParagraphStyle.Heading8;
                    return true;
                case 9:
                    style = WordParagraphStyle.Heading9;
                    return true;
                default:
                    style = default;
                    return false;
            }
        }

        private static string CreateCustomStyleId(string name, ushort styleIndex, HashSet<string> usedStyleIds) {
            string cleaned = new string(name.Where(char.IsLetterOrDigit).ToArray());
            if (string.IsNullOrEmpty(cleaned)) {
                cleaned = "Style";
            }

            string baseId = "LegacyDoc" + cleaned;
            string styleId = baseId;
            if (usedStyleIds.Add(styleId)) {
                return styleId;
            }

            styleId = baseId + styleIndex.ToString(System.Globalization.CultureInfo.InvariantCulture);
            usedStyleIds.Add(styleId);
            return styleId;
        }

        private static string NormalizeStyleName(string name) {
            return new string(name.Where(char.IsLetterOrDigit).Select(char.ToLowerInvariant).ToArray());
        }
    }

    internal sealed class LegacyDocParagraphStyle {
        private LegacyDocParagraphStyle(
            ushort index,
            string name,
            string? styleId,
            WordParagraphStyle? builtInStyle,
            ushort? basedOnStyleIndex,
            ushort? nextStyleIndex,
            LegacyDocParagraphFormat paragraphFormat,
            LegacyDocCharacterFormat characterFormat) {
            Index = index;
            Name = name;
            StyleId = styleId;
            BuiltInStyle = builtInStyle;
            BasedOnStyleIndex = basedOnStyleIndex;
            NextStyleIndex = nextStyleIndex;
            ParagraphFormat = paragraphFormat;
            CharacterFormat = characterFormat;
        }

        internal ushort Index { get; }

        internal string Name { get; }

        internal string? StyleId { get; }

        internal WordParagraphStyle? BuiltInStyle { get; }

        internal ushort? BasedOnStyleIndex { get; }

        internal ushort? NextStyleIndex { get; }

        internal LegacyDocParagraphFormat ParagraphFormat { get; }

        internal LegacyDocCharacterFormat CharacterFormat { get; }

        internal static LegacyDocParagraphStyle ForBuiltIn(
            ushort index,
            string name,
            WordParagraphStyle style,
            ushort? basedOnStyleIndex,
            ushort? nextStyleIndex,
            LegacyDocParagraphFormat paragraphFormat,
            LegacyDocCharacterFormat characterFormat) {
            return new LegacyDocParagraphStyle(index, name, null, style, basedOnStyleIndex, nextStyleIndex, paragraphFormat, characterFormat);
        }

        internal static LegacyDocParagraphStyle ForCustom(
            ushort index,
            string name,
            string styleId,
            ushort? basedOnStyleIndex,
            ushort? nextStyleIndex,
            LegacyDocParagraphFormat paragraphFormat,
            LegacyDocCharacterFormat characterFormat) {
            return new LegacyDocParagraphStyle(index, name, styleId, null, basedOnStyleIndex, nextStyleIndex, paragraphFormat, characterFormat);
        }
    }
}
