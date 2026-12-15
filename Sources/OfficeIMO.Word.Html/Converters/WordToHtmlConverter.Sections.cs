using AngleSharp.Dom;
using System.Globalization;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        private IElement CreateSectionElement(IDocument htmlDoc, WordSection section, int index, bool isFirstSection, string? pageName) {
            var element = CreateOutputElement(htmlDoc, "section");
            SetOutputAttribute(htmlDoc, element, "class", "word-section", "SectionMetadata:class");
            SetOutputAttribute(
                htmlDoc,
                element,
                "data-word-section",
                (index + 1).ToString(CultureInfo.InvariantCulture),
                "SectionMetadata:index");
            SetOutputAttribute(
                htmlDoc,
                element,
                "data-page-orientation",
                FormatOrientation(section.PageSetup.Orientation),
                "SectionMetadata:orientation");

            var pageSize = section.PageSetup.Size.PageSize;
            if (pageSize != null) {
                SetOutputAttribute(
                    htmlDoc,
                    element,
                    "data-page-size",
                    pageSize.Value.ToString(),
                    "SectionMetadata:page-size");
            }

            var widthTwips = checked((uint?)(section.PageSetup.Size.Width?.ToTwips()));
            var heightTwips = checked((uint?)(section.PageSetup.Size.Height?.ToTwips()));
            if (widthTwips != null) {
                SetOutputAttribute(
                    htmlDoc,
                    element,
                    "data-page-width-twips",
                    widthTwips.Value.ToString(CultureInfo.InvariantCulture),
                    "SectionMetadata:page-width");
            }
            if (heightTwips != null) {
                SetOutputAttribute(
                    htmlDoc,
                    element,
                    "data-page-height-twips",
                    heightTwips.Value.ToString(CultureInfo.InvariantCulture),
                    "SectionMetadata:page-height");
            }

            var top = checked((int?)(section.PageSetup.Margins.Top?.ToTwips()));
            var right = checked((uint)(section.PageSetup.Margins.Right.GetValueOrDefault().ToTwips()));
            var bottom = checked((int?)(section.PageSetup.Margins.Bottom?.ToTwips()));
            var left = checked((uint)(section.PageSetup.Margins.Left.GetValueOrDefault().ToTwips()));
            SetTwipsAttribute(htmlDoc, element, "data-margin-top-twips", top, "SectionMetadata:margin-top");
            SetTwipsAttribute(htmlDoc, element, "data-margin-right-twips", right, "SectionMetadata:margin-right");
            SetTwipsAttribute(htmlDoc, element, "data-margin-bottom-twips", bottom, "SectionMetadata:margin-bottom");
            SetTwipsAttribute(htmlDoc, element, "data-margin-left-twips", left, "SectionMetadata:margin-left");

            // The page box: its width and height include the margins, which are its padding.
            List<string> styles = new() { "box-sizing:border-box", "margin:0 auto" };
            if (widthTwips != null) {
                styles.Add($"width:{FormatTwipsAsPixels(widthTwips.Value)}");
            }
            // A minimum, not a height: a section holding more than a page of content grows instead of
            // spilling over the next one.
            if (heightTwips != null) {
                styles.Add($"min-height:{FormatTwipsAsPixels(heightTwips.Value)}");
            }
            styles.Add($"padding:{FormatTwipsAsPixels(top ?? 0)} {FormatTwipsAsPixels(right)} {FormatTwipsAsPixels(bottom ?? 0)} {FormatTwipsAsPixels(left)}");
            if (!isFirstSection) {
                styles.Add("break-before:page");
            }
            if (pageName != null) {
                styles.Add("page:" + pageName);
            }
            IElement? pageBorders = CreatePageBorders(htmlDoc, section, top ?? 0, right, bottom ?? 0, left);
            if (pageBorders != null) {
                styles.Add("position:relative");
            }
            SetOutputAttribute(htmlDoc, element, "style", string.Join(";", styles), "SectionMetadata:style");
            if (pageBorders != null) {
                element.AppendChild(pageBorders);
            }

            return element;
        }

        // Word's gap between equal columns when the section does not give one: half an inch.
        private const int DefaultColumnGapTwips = 720;

        /// <summary>
        /// Creates the multi-column box for a section set in two or more columns, or null for one column.
        /// CSS columns share one width and one gap, so unequal Word columns keep their count and first gap
        /// and are reported as approximated. <paramref name="columnWidthTwips"/> is the width of one column
        /// as written.
        /// </summary>
        private static IElement? CreateSectionColumnsElement(IDocument htmlDoc, WordSection section, WordHtmlExportOptions options, out int columnWidthTwips) {
            columnWidthTwips = 0;
            int count;
            IReadOnlyList<WordSectionColumn> definitions;
            OfficeLength? space;
            bool separator;
            try {
                count = section.ColumnCount ?? 1;
                definitions = section.ColumnDefinitions;
                space = section.ColumnsSpace;
                separator = section.HasColumnSeparator;
            } catch (Exception exception) when (exception is FormatException or OverflowException or InvalidDataException) {
                AddExportDiagnostic(options, "word-section-columns-unreadable",
                    "A section's column settings could not be read, so its content is written in one column.",
                    OfficeConversionLossKind.Approximation);
                return null;
            }
            if (definitions.Count > 0) {
                count = definitions.Count;
            }
            if (count < 2) {
                return null;
            }

            long gapTwips = space is { } equalGap ? checked((long)equalGap.ToTwips()) : DefaultColumnGapTwips;
            if (definitions.Count > 0) {
                gapTwips = definitions[0].SpaceAfter is { } firstGap ? checked((long)firstGap.ToTwips()) : 0;
                bool uneven = false;
                for (int i = 1; i < definitions.Count; i++) {
                    // The last column's gap is never drawn.
                    bool gapDiffers = i < definitions.Count - 1 && definitions[i].SpaceAfter != definitions[0].SpaceAfter;
                    uneven |= definitions[i].Width != definitions[0].Width || gapDiffers;
                }
                if (uneven) {
                    AddExportDiagnostic(options, "word-section-columns-approximated",
                        "A section's columns have different widths or gaps; HTML columns share one width and gap, so they are written evenly.",
                        OfficeConversionLossKind.Approximation);
                }
            }

            gapTwips = Math.Max(0, gapTwips);
            columnWidthTwips = (int)Math.Max(0, (GetTextColumnWidthTwips(section) - gapTwips * (count - 1)) / count);

            var element = CreateOutputElement(htmlDoc, "div");
            SetOutputAttribute(htmlDoc, element, "class", "word-columns", "SectionColumns:class");
            var styles = new List<string> {
                "column-count:" + count.ToString(CultureInfo.InvariantCulture),
                "column-gap:" + FormatTwipsAsPixels(gapTwips),
            };
            if (separator) {
                styles.Add("column-rule:1px solid #000");
            }
            SetOutputAttribute(htmlDoc, element, "style", string.Join(";", styles), "SectionColumns:style");
            return element;
        }

        /// <summary>
        /// Fragmentation breaks apply to blocks, not to an inline line break, so a Word column break is an
        /// empty block that also ends the line.
        /// </summary>
        private static IElement CreateColumnBreakElement(IDocument htmlDoc) {
            var element = CreateOutputElement(htmlDoc, "span");
            SetOutputAttribute(htmlDoc, element, "class", "word-column-break", "RunBreak:column");
            SetOutputAttribute(htmlDoc, element, "style", "display:block;break-after:column", "RunBreak:column");
            return element;
        }

        private static void SetTwipsAttribute(IDocument owner, IElement element, string name, long? value, string source) {
            if (value != null) {
                SetOutputAttribute(owner, element, name, value.Value.ToString(CultureInfo.InvariantCulture), source);
            }
        }

        private static string FormatTwipsAsPixels(long twips) {
            return (twips / 15d).ToString("0.##", CultureInfo.InvariantCulture) + "px";
        }

        private static string FormatOrientation(OfficePageOrientation orientation) {
            return orientation == OfficePageOrientation.Landscape ? "Landscape" : "Portrait";
        }
    }
}
