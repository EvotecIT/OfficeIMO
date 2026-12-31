using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        private enum HeaderFooterRunKind {
            Text,
            PageNumber,
            PageCount
        }

        /// <summary>Text or a page number with one formatting. The text of a page number is its placeholder in a plain line.</summary>
        private sealed class HeaderFooterRun {
            internal HeaderFooterRun(HeaderFooterRunKind kind, string text, HeaderFooterTextStyle style) {
                Kind = kind;
                Text = text;
                Style = style;
            }

            internal HeaderFooterRunKind Kind { get; }

            internal string Text { get; }

            internal HeaderFooterTextStyle Style { get; }
        }

        /// <summary>The left, center and right sections of one header or footer.</summary>
        private sealed class HeaderFooterZones {
            internal HeaderFooterZones(IReadOnlyList<HeaderFooterRun> left, IReadOnlyList<HeaderFooterRun> center, IReadOnlyList<HeaderFooterRun> right) {
                Left = left;
                Center = center;
                Right = right;
            }

            internal IReadOnlyList<HeaderFooterRun> Left { get; }

            internal IReadOnlyList<HeaderFooterRun> Center { get; }

            internal IReadOnlyList<HeaderFooterRun> Right { get; }

            internal IEnumerable<HeaderFooterRun> Runs => Left.Concat(Center).Concat(Right);
        }

        private sealed record HeaderFooterTextStyle {
            internal double? FontSize { get; init; }

            internal global::OfficeIMO.OfficeColor? Color { get; init; }

            internal string? FontFamilyName { get; init; }

            internal bool Bold { get; init; }

            internal bool Italic { get; init; }

            internal OfficeTextDecorationStyle Underline { get; init; }

            internal bool Strikethrough { get; init; }

            internal OfficeTextBaseline Baseline { get; init; }

            /// <summary>How far the text stands above the baseline of its line, in points.</summary>
            internal double Rise { get; init; }

            /// <summary>Whether a line style, which has a font, a size and a color, says all of it.</summary>
            internal bool FitsLine => Underline == OfficeTextDecorationStyle.None && !Strikethrough && Baseline == OfficeTextBaseline.Normal && Rise == 0D;

            internal PdfCore.PdfStandardFont? Font {
                get {
                    bool known = PdfCore.PdfStandardFontMapper.TryMapFontFamily(FontFamilyName, out PdfCore.PdfStandardFont family);
                    if (!known && !Bold && !Italic) return null;
                    return PdfCore.PdfStandardFontMapper.GetStyledFont(known ? family : PdfCore.PdfStandardFont.Helvetica, Bold, Italic);
                }
            }

            internal PdfCore.PdfTextRun CreateRun(string text) => new PdfCore.PdfTextRun(text, bold: Bold, color: Color, italic: Italic, strikethrough: Strikethrough,
                fontSize: FontSize.HasValue ? OfficeLength.Points(FontSize.Value) : null,
                standardFont: PdfCore.PdfStandardFontMapper.TryMapFontFamily(FontFamilyName, out PdfCore.PdfStandardFont family) ? family : null,
                baseline: Baseline, fontFamily: FontFamilyName, underlineStyle: Underline) { BaselineShift = Rise };
        }
    }
}
