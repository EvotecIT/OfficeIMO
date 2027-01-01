using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Measures native AutoFit text using finite style metadata and a bounded text cache.</summary>
        internal sealed partial class AutoFitWidthMeasurer {
            private readonly ExcelTextMeasurer textMeasurer;
            private readonly float defaultMdw;
            private readonly AutoFitTextContext textContext;
            private readonly AutoFitStyleCatalog styles;
            private readonly Dictionary<uint, AutoFitFormat> formatCache = new();
            private readonly Dictionary<uint, ExcelTextMeasurer.Style> styleCache = new();
            private readonly Dictionary<(uint styleIndex, string text), float> textWidthCache = new();
            private readonly Dictionary<uint, Dictionary<char, float>> charWidthCache = new();

            internal AutoFitWidthMeasurer(AutoFitStyleCatalog catalog, OfficeFontInfo? defaultFont = null) {
                styles = catalog;
                textMeasurer = ExcelTextMeasurer.Create(defaultFont ?? catalog.GetFont(0U, 11F));
                defaultMdw = textMeasurer.DefaultStyle.MaximumDigitWidth;
                textContext = new AutoFitTextContext(catalog);
            }

            /// <summary>Converts canonical display text or rich runs to native column units.</summary>
            internal double Measure(string text, uint styleIndex, IReadOnlyList<AutoFitTextRun>? richTextRuns = null) {
                if (defaultMdw <= 0.0001F || string.IsNullOrWhiteSpace(text)) return 0D;
                var style = ResolveStyleInfo(styleIndex);
                float pixels = richTextRuns != null && richTextRuns.Count > 0
                    ? MeasureRichTextWidth(richTextRuns, style) : MeasureTextWidth(text, styleIndex, style);
                return ToColumnWidth(ApplyTextGeometry(text, pixels, styleIndex, style));
            }

            /// <summary>Includes table styling and the native filter-button allowance in a header measurement.</summary>
            internal double MeasureHeader(string text, uint styleIndex, bool bold, bool filterButton, bool pivot = false) {
                if (defaultMdw <= 0.0001F || string.IsNullOrWhiteSpace(text)) return 0D;
                var style = ResolveStyleInfo(styleIndex);
                if (bold && !style.FontInfo.IsBold)
                    style = textMeasurer.CreateStyle(style.FontInfo.WithStyle(style.FontInfo.Style | OfficeFontStyle.Bold));
                float pixels = 0F;
                foreach (string line in text.Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.None)) {
                    if (line.Length > 0) pixels = Math.Max(pixels, textMeasurer.MeasureWidthOrDefault(line, style, 0));
                }
                double button = filterButton ? (pivot ? AutoFitPivotButtonPixels : AutoFitFilterButtonPixels) * style.Dpi / 96D : 0D;
                return ToColumnWidth(ApplyTextGeometry(text, pixels, styleIndex, style), button, pivot ? AutoFitPivotTextWidthFactor : AutoFitTextWidthSafetyFactor);
            }

            private float ApplyTextGeometry(string text, float pixels, uint styleIndex, ExcelTextMeasurer.Style style) {
                AutoFitFormat format = GetFormat(styleIndex);
                uint rotation = format.Rotation;
                if (rotation == 0U && format.Indent == 0U) return pixels;
                double lineHeight = Math.Ceiling(textMeasurer.MeasureHeightOrDefault("Xg", style, 0) + 2D);
                int lines = rotation == 255U ? 1 : text.Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.None).Length;
                var box = ProjectAutoFitTextBox(text, pixels, lineHeight * lines, rotation, textMeasurer, style);
                return (float)(box.Width + GetAutoFitIndentPixels(format.Indent, textMeasurer, style));
            }

            private double ToColumnWidth(float pixels, double buttonPixels = 0D, double factor = AutoFitTextWidthSafetyFactor) =>
                Math.Truncate(((pixels * factor) + 5D + buttonPixels) / defaultMdw * 256D) / 256D;

            private ExcelTextMeasurer.Style ResolveStyleInfo(uint styleIndex) {
                if (styleCache.TryGetValue(styleIndex, out var cached)) {
                    return cached;
                }

                var info = textMeasurer.DefaultStyle;
                if (GetFormat(styleIndex).FontId is uint fontId && styles.GetFont(fontId, textMeasurer.DefaultFontSize) is { } font) {
                    info = textMeasurer.CreateStyle(font);
                }

                styleCache[styleIndex] = info;
                return info;
            }

            private AutoFitFormat GetFormat(uint index) {
                if (!formatCache.TryGetValue(index, out AutoFitFormat format)) {
                    format = styles.GetFormat(index);
                    formatCache.Add(index, format);
                }
                return format;
            }

            private float MeasureTextWidth(string text, uint styleIndex, ExcelTextMeasurer.Style styleInfo) {
                if (textWidthCache.TryGetValue((styleIndex, text), out float cached)) {
                    return cached;
                }

                float measured;
                if (text.Contains('\n') || text.Contains('\r')) {
                    measured = 0;
                    string[] lines = text.Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.None);
                    foreach (string line in lines) {
                        if (string.IsNullOrEmpty(line)) {
                            continue;
                        }

                        float lineWidth = textMeasurer.MeasureWidthOrDefault(line, styleInfo, 0);
                        if (lineWidth > measured) {
                            measured = lineWidth;
                        }
                    }
                } else if (TryMeasureSimpleAutoFitTextWidth(text, styleIndex, styleInfo, textMeasurer, charWidthCache, out float fastMeasured)) {
                    measured = fastMeasured;
                } else {
                    measured = textMeasurer.MeasureWidthOrDefault(text, styleInfo, 0);
                }

                if (textWidthCache.Count < 1024) textWidthCache[(styleIndex, text)] = measured;
                return measured;
            }

            private float MeasureRichTextWidth(IReadOnlyList<AutoFitTextRun> runs, ExcelTextMeasurer.Style baseStyle) {
                float maxWidth = 0;
                float currentWidth = 0;

                foreach (var run in runs) {
                    var fontInfo = run.CreateFontInfo(baseStyle.FontInfo);
                    var runStyle = textMeasurer.CreateStyle(fontInfo);
                    string[] parts = run.Text.Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.None);

                    for (int i = 0; i < parts.Length; i++) {
                        if (i > 0) {
                            if (currentWidth > maxWidth) {
                                maxWidth = currentWidth;
                            }
                            currentWidth = 0;
                        }

                        if (parts[i].Length > 0) {
                            currentWidth += textMeasurer.MeasureWidthOrDefault(parts[i], runStyle, 0);
                        }
                    }
                }

                return Math.Max(maxWidth, currentWidth);
            }

        }
    }
}
